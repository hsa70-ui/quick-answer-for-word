// Central configuration. Everything is read from process.env at call time so
// tests (and index.js after loading .env) get a consistent snapshot.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const ROOT_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function int(value, fallback) {
  const n = Number.parseInt(value ?? '', 10);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

function str(value, fallback) {
  const v = (value ?? '').trim();
  return v === '' ? fallback : v;
}

// The add-in's id, as written into saved documents. Read from the manifest so the
// document cleaner follows it if it ever changes.
export const DEFAULT_ADDIN_ID = '86b83b4b-4fca-470d-94d0-c8cc0b472fd5';

export function readAddinId(manifestPath = path.join(ROOT_DIR, 'addin', 'manifest.xml')) {
  try {
    const m = /<Id>\s*([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\s*<\/Id>/i.exec(fs.readFileSync(manifestPath, 'utf8'));
    if (m) return m[1].toLowerCase();
  } catch {
    /* fall back */
  }
  return DEFAULT_ADDIN_ID;
}

export function loadConfig(env = process.env) {
  const apiKey = str(env.ANTHROPIC_API_KEY, '');
  // MOCK=1 forces mock; else PROVIDER if set; else the owner's subscription.
  let provider = str(env.PROVIDER, '').toLowerCase();
  if (env.MOCK === '1' || env.MOCK === 'true') provider = 'mock';
  if (!provider) provider = 'subscription';
  return {
    port: int(env.PORT, 3000),
    provider,
    mock: provider === 'mock',
    mockFail: env.MOCK_FAIL === '1',
    // subscription provider (Claude Agent SDK). Model aliases or full ids.
    subscriptionModel: str(env.SUBSCRIPTION_MODEL, 'sonnet'),
    subscriptionRouterModel: str(env.SUBSCRIPTION_ROUTER_MODEL, 'haiku'),
    subscriptionEffort: ['low', 'medium', 'high', 'xhigh', 'max'].includes(str(env.SUBSCRIPTION_EFFORT, '')) ? env.SUBSCRIPTION_EFFORT.trim() : undefined,
    maxParallel: Math.max(1, int(env.MAX_PARALLEL, 3)),
    indicator: env.INDICATOR !== '0',
    // Only reported as a boolean; never logged.
    hasApiKey: apiKey !== '',
    answerModel: str(env.ANSWER_MODEL, 'claude-sonnet-5-5'),
    routerModel: str(env.ROUTER_MODEL, 'claude-haiku-5-5'),
    answerEffort: str(env.ANSWER_EFFORT, 'medium'),
    answerMaxTokens: int(env.ANSWER_MAX_TOKENS, 64000),
    // "default" = server-side refusal fallback (beta); "off" disables it.
    answerFallbacks: str(env.ANSWER_FALLBACKS, 'default'),
    answerTimeoutMs: int(env.ANSWER_TIMEOUT_MS, 90000),
    routerTimeoutMs: int(env.ROUTER_TIMEOUT_MS, 15000),
    mockDelayMs: int(env.MOCK_DELAY_MS, 2000),
    rateLimitPerMin: int(env.RATE_LIMIT_PER_MIN, 20),
    logQuestions: env.LOG_QUESTIONS === '1',
    // Empty = this computer only (127.0.0.1 and ::1).
    listenHost: (env.LISTEN_HOST || '').trim(),
    allowedOrigins: str(env.ALLOWED_ORIGINS, '')
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean),
    subjectsDir: path.resolve(ROOT_DIR, str(env.SUBJECTS_DIR, 'subjects')),
    staticDir: path.resolve(ROOT_DIR, str(env.STATIC_DIR, 'addin')),
    knowledgeWarnTokens: int(env.KNOWLEDGE_WARN_TOKENS, 100000),
    tlsCert: str(env.TLS_CERT, ''),
    tlsKey: str(env.TLS_KEY, ''),
    trustProxy: env.TRUST_PROXY === '1',
    // Remove the add-in's hidden reference from saved documents (on unless 0/false).
    docCleaner: !['0', 'false'].includes(str(env.DOC_CLEANER, '').toLowerCase()),
    // Source documents folder: read before every answer (on unless 0/false).
    sources: !['0', 'false'].includes(str(env.SOURCES, '').toLowerCase()),
    sourcesDir: path.resolve(ROOT_DIR, str(env.SOURCES_DIR, 'sources')),
    sourcesCacheDir: path.join(ROOT_DIR, 'data', 'sources-cache'),
    sourcesBudgetTokens: Math.max(1000, int(env.SOURCES_BUDGET_TOKENS, 60000)),
    addinId: readAddinId(),
  };
}
