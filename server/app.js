// Express app: static add-in files + JSON API. Provider-independent.
import fs from 'node:fs';
import express from 'express';
import { AppError, errorBody } from './errors.js';
import { RateLimiter } from './rateLimit.js';
import { chooseSubject } from './routing.js';
import { buildSystem } from './prompt.js';
import { renderAnswer } from './render.js';
import { activity as defaultActivity } from './activity.js';

// Large enough for a case study or passage selected together with its question(s).
export const MAX_QUESTION_CHARS = 40000;
const MAX_REQUEST_ID_CHARS = 200;
const MAX_SUBJECT_CHARS = 64;

/** Validate the request body. Returns normalized fields or throws AppError('bad_request'). */
export function validateAnswerBody(body) {
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    throw new AppError('bad_request', 'That request could not be processed.', 'body is not a JSON object');
  }
  const { requestId, question, subject } = body;
  if (typeof requestId !== 'string' || !requestId.trim() || requestId.length > MAX_REQUEST_ID_CHARS) {
    throw new AppError('bad_request', 'That request could not be processed.', 'invalid requestId');
  }
  if (typeof question !== 'string') {
    throw new AppError('bad_request', 'Please select a question first.', 'question missing or not a string');
  }
  const q = question.trim();
  if (q.length < 1) throw new AppError('bad_request', 'Please select a question first.', 'empty question');
  if (q.length > MAX_QUESTION_CHARS) {
    throw new AppError(
      'bad_request',
      'That selection is too long. Please select less text (up to 40,000 characters).',
      `question too long (${q.length})`,
    );
  }
  if (subject !== undefined && subject !== null && (typeof subject !== 'string' || subject.length > MAX_SUBJECT_CHARS)) {
    throw new AppError('bad_request', 'That request could not be processed.', 'invalid subject');
  }
  return { requestId, question: q, subject: typeof subject === 'string' && subject.trim() ? subject.trim() : null };
}

function corsMiddleware(allowedOrigins) {
  const allowed = new Set(allowedOrigins);
  return (req, res, next) => {
    const origin = req.headers.origin;
    if (origin && allowed.has(origin)) {
      res.setHeader('Access-Control-Allow-Origin', origin);
      res.setHeader('Vary', 'Origin');
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
      res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
      res.setHeader('Access-Control-Max-Age', '600');
      if (req.method === 'OPTIONS') return res.status(204).end();
    }
    next();
  };
}

/**
 * @param {object} deps
 * @param {object} deps.config     from loadConfig()
 * @param {import('./subjects.js').SubjectStore} deps.store
 * @param {{name:string, generate:Function, route?:Function}} deps.provider
 * @param {import('./activity.js').Activity} [deps.activity]
 * @param {Console} [deps.log]
 * @param {{track:Function}} [deps.cleaner]  document cleaner (absent when DOC_CLEANER=0)
 * @param {import('./sources.js').SourceStore} [deps.sources]  source documents (absent when SOURCES=0)
 */
export function createApp({ config, store, provider, activity = defaultActivity, log = console, cleaner = null, sources = null }) {
  const app = express();
  app.disable('x-powered-by');
  if (config.trustProxy) app.set('trust proxy', true);
  const limiter = new RateLimiter(config.rateLimitPerMin, 60_000);
  app.locals.limiter = limiter;

  const api = express.Router();
  if (config.allowedOrigins.length) api.use(corsMiddleware(config.allowedOrigins));
  api.use(express.json({ limit: '256kb' }));

  api.get('/health', (req, res) => {
    res.set('Cache-Control', 'no-store');
    res.json({ ok: true, mock: provider.name === 'mock', provider: provider.name, subjects: store.ids() });
  });

  api.get('/activity', (req, res) => {
    res.set('Cache-Control', 'no-store');
    res.json(activity.snapshot());
  });

  // Diagnostics from the Word add-in, which has no visible console of its own.
  // One line per message; the add-in never sends question or answer text here.
  api.post('/client-log', (req, res) => {
    const message = req.body && typeof req.body.message === 'string' ? req.body.message : '';
    if (message) {
      const line = message.replace(/[\r\n\t]+/g, ' ').replace(/[^\x20-\x7e]/g, '?').slice(0, 2000);
      log.info(`[addin] ${line}`);
    }
    res.status(204).end();
  });

  // The add-in reports the document it runs in, so the document cleaner can remove the
  // add-in's hidden reference from the file once Word has closed it.
  api.post('/doc', (req, res) => {
    const url = req.body && typeof req.body.url === 'string' ? req.body.url : '';
    if (url && cleaner) {
      try {
        cleaner.track(url);
      } catch (err) {
        log.warn(`[cleaner] could not track a document (${err?.name || 'error'})`);
      }
    }
    res.status(204).end();
  });

  // What is in the sources folder: names, sizes in tokens and status, never contents.
  api.get('/sources', (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!sources) return res.json({ enabled: false, files: [], totalFiles: 0, readyFiles: 0, totalTokens: 0, budgetTokens: 0, overBudget: false });
    const files = sources.list();
    const t = sources.totals();
    res.json({
      enabled: true,
      files,
      totalFiles: files.length,
      readyFiles: t.files,
      totalTokens: t.totalTokens,
      budgetTokens: t.budgetTokens,
      overBudget: t.overBudget,
    });
  });

  api.post('/answer', async (req, res) => {
    const started = Date.now();
    const body = req.body;
    const requestId = body && typeof body.requestId === 'string' ? body.requestId : null;
    const questionLength = body && typeof body.question === 'string' ? body.question.trim().length : 0;
    let subjectId = body && typeof body.subject === 'string' ? body.subject : null;
    let via = '-';

    activity.start({ requestId, subject: subjectId });
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort('deadline'), config.answerTimeoutMs);
    res.on('close', () => {
      if (!res.writableEnded) controller.abort('client_closed');
    });

    let usage = null;
    let picked = null;
    const sourcesText = () => {
      if (!sources) return '';
      return picked ? ` sources=${picked.files.length}/${picked.totalFiles ?? picked.files.length}` : ' sources=-';
    };
    const usageText = () => {
      if (!usage) return '';
      const n = (v) => (Number.isFinite(v) ? v : 0);
      const tokensIn = n(usage.input_tokens) + n(usage.cache_creation_input_tokens) + n(usage.cache_read_input_tokens);
      return ` tokens_in=${tokensIn} tokens_out=${n(usage.output_tokens)}`;
    };
    const logLine = (outcome, extra = '') => {
      let line =
        `[answer] requestId=${JSON.stringify(requestId)} subject=${subjectId ?? '-'} via=${via} ` +
        `qlen=${questionLength} ms=${Date.now() - started} outcome=${outcome}${sourcesText()}${extra}`;
      if (config.logQuestions && body && typeof body.question === 'string') line += ` question=${JSON.stringify(body.question)}`;
      log.info(line);
    };

    try {
      res.set('Cache-Control', 'no-store');
      if (!limiter.take(req.ip || 'unknown')) throw new AppError('rate_limited', undefined, 'per-IP limit');

      const input = validateAnswerBody(body);
      const subjects = store.getAll();
      const choice = await chooseSubject({
        requested: input.subject,
        subjects,
        provider,
        question: input.question,
        signal: controller.signal,
        log,
      });
      subjectId = choice.subject.id;
      via = choice.via;

      if (sources) {
        try {
          picked = await sources.select(input.question);
        } catch (err) {
          log.warn(`[sources] could not pick source documents for this answer (${err?.name || 'error'}); answering without them`);
          picked = null;
        }
      }

      const markdown = await provider.generate({
        system: buildSystem(choice.subject, picked),
        question: input.question,
        model: choice.subject.model,
        maxTokens: choice.subject.maxTokens,
        signal: controller.signal,
        onUsage: (u) => { usage = u && typeof u === 'object' ? u : null; },
      });
      if (controller.signal.reason === 'deadline') throw new AppError('timeout');

      const { html, text } = renderAnswer(markdown);
      if (!html || !text) throw new AppError('upstream_error', "We couldn't answer this question. Please try rephrasing it.", 'empty after sanitising');

      res.json({ requestId: input.requestId, subject: subjectId, html, text });
      activity.success({ requestId, subject: subjectId });
      logLine('ok', usageText());
    } catch (err) {
      let appErr = err;
      if (!(err instanceof AppError)) {
        appErr =
          controller.signal.reason === 'deadline'
            ? new AppError('timeout', undefined, String(err?.message || err))
            : new AppError('upstream_error', undefined, String(err?.stack || err?.message || err));
      }
      activity.failure({ requestId, subject: subjectId, code: appErr.code, message: appErr.message });
      logLine(appErr.code, appErr.detail ? ` detail=${JSON.stringify(appErr.detail)}` : '');
      if (!res.headersSent && !res.destroyed) res.status(appErr.status).json(errorBody(requestId, appErr));
    } finally {
      clearTimeout(timer);
    }
  });

  api.use((req, res) => {
    res.status(404).json(errorBody(null, new AppError('bad_request', 'Not found.')));
  });

  // Body-parser and other errors inside /api -> contract-shaped JSON.
  // eslint-disable-next-line no-unused-vars
  api.use((err, req, res, next) => {
    let appErr;
    if (err?.type === 'entity.too.large') appErr = new AppError('bad_request', 'That selection is too long. Please select just the question.', 'body too large');
    else if (err?.type === 'entity.parse.failed') appErr = new AppError('bad_request', 'That request could not be processed.', 'invalid JSON');
    else if (err?.status >= 400 && err?.status < 500) appErr = new AppError('bad_request', undefined, err.message);
    else appErr = new AppError('upstream_error', undefined, err?.message);
    log.info(`[api] ${req.method} ${req.path} -> ${appErr.code} (${appErr.detail})`);
    res.status(appErr.code === 'bad_request' && err?.type === 'entity.too.large' ? 413 : appErr.status).json(errorBody(null, appErr));
  });

  app.use('/api', api);

  // Static add-in files (folder may not exist yet; express.static then just 404s).
  if (!fs.existsSync(config.staticDir)) log.warn(`[static] ${config.staticDir} does not exist yet; static files will 404 until it does`);
  app.use(
    express.static(config.staticDir, {
      etag: true,
      setHeaders: (res) => res.setHeader('Cache-Control', 'no-cache'),
    }),
  );

  return app;
}
