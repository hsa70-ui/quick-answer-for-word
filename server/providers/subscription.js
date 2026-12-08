// Provider: the machine owner's Claude subscription, via the Claude Agent SDK
// (@anthropic-ai/claude-agent-sdk), which runs its bundled Claude Code binary
// with the machine's existing Claude Code sign-in. No API key is used: API-key
// and other credential env vars are removed from the child environment.
//
// Each generation is a fresh single-shot query(): no tools, no MCP servers,
// no settings/CLAUDE.md/hooks/skills, no saved session, one turn. Nothing
// carries over between questions.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { createRequire } from 'node:module';
import { query, BUILTIN_TOOL_NAMES, USAGE_LIMIT_ERROR_PREFIXES } from '@anthropic-ai/claude-agent-sdk';
import { ProviderError } from '../errors.js';
import { buildUserMessage, buildRouterPrompt } from '../prompt.js';
import { matchSubjectId } from '../routing.js';

export const name = 'subscription';

const CANT_ANSWER = "We couldn't answer this question. Please try rephrasing it.";
const NOT_SIGNED_IN = 'The answering service is not signed in. Please sign in on this computer and try again.';
const LIMIT_HIT = 'The usage limit has been reached. Please try again later.';

// ---------------------------------------------------------------------------
// Child environment
// ---------------------------------------------------------------------------

// Variables a parent Claude Code / Claude desktop session sets for its own
// children. A normal terminal has none of them; they must not leak into ours.
const SESSION_VARS = new Set(['CLAUDECODE', 'CLAUDE_PID', 'CLAUDE_EFFORT', 'AI_AGENT', 'CLAUDE_PREVIEW_CLASSIFIER_FLOOR']);
// CLAUDE_CODE_* variables that are legitimate user configuration and are kept.
const KEEP_CLAUDE_CODE = new Set(['CLAUDE_CODE_OAUTH_TOKEN', 'CLAUDE_CODE_GIT_BASH_PATH']);

/**
 * Build the environment for the Claude Code child process.
 * - Always removes every ANTHROPIC_* variable (API key, auth token, base URL,
 *   profile/federation selectors) so the subscription sign-in is what's used.
 * - Always removes CLAUDE_CODE_* (except OAuth token / git-bash path),
 *   CLAUDE_AGENT_SDK_*, MCP_* and other parent-session markers.
 * - When the server itself was started from inside a Claude Code session
 *   (CLAUDECODE / CLAUDE_CODE_ENTRYPOINT present), also removes
 *   CLAUDE_CONFIG_DIR and CLAUDE_CODE_OAUTH_TOKEN, which in that case belong
 *   to the parent session, not to the owner's normal terminal.
 */
export function buildChildEnv(base = process.env) {
  const insideClaudeCode = Boolean(base.CLAUDECODE || base.CLAUDE_CODE_ENTRYPOINT);
  const env = {};
  for (const [k, v] of Object.entries(base)) {
    if (v === undefined) continue;
    if (k.startsWith('ANTHROPIC_')) continue;
    if (SESSION_VARS.has(k)) continue;
    if (k.startsWith('CLAUDE_AGENT_SDK_') || k.startsWith('MCP_')) continue;
    if (k.startsWith('CLAUDE_CODE_') && !KEEP_CLAUDE_CODE.has(k)) continue;
    if (insideClaudeCode && (k === 'CLAUDE_CONFIG_DIR' || k === 'CLAUDE_CODE_OAUTH_TOKEN')) continue;
    env[k] = v;
  }
  env.CLAUDE_AGENT_SDK_CLIENT_APP = 'word-answer-addin/0.1';
  return { env, insideClaudeCode };
}

// ---------------------------------------------------------------------------
// Error classification
// ---------------------------------------------------------------------------

const AUTH_RE = /not logged in|login expired|log ?in again|please run \/login|\/login|invalid api key|authentication|oauth token|sign[- ]?in (has )?expired|reached its time limit/i;
const LIMIT_RE = /hit your (session|weekly|usage|daily|5-hour|opus|sonnet)?\s*limit|usage limit|out of usage|limit reached|rate.?limit/i;

/** Classify a human-readable failure string from Claude Code. */
export function classifyText(text) {
  const t = String(text || '');
  if ((USAGE_LIMIT_ERROR_PREFIXES || []).some((p) => t.trimStart().startsWith(p)) || LIMIT_RE.test(t)) return 'rate_limited';
  if (AUTH_RE.test(t)) return 'not_configured';
  return 'upstream_error';
}

const ASSISTANT_ERROR_CODES = {
  authentication_failed: 'not_configured',
  oauth_org_not_allowed: 'not_configured',
  account_on_hold: 'not_configured',
  verification_required: 'not_configured',
  cloud_credential_error: 'not_configured',
  rate_limit: 'rate_limited',
};

function toProviderError(code, detail) {
  if (code === 'not_configured') return new ProviderError('not_configured', NOT_SIGNED_IN, detail);
  if (code === 'rate_limited') return new ProviderError('rate_limited', LIMIT_HIT, detail);
  if (code === 'timeout') return new ProviderError('timeout', undefined, detail);
  return new ProviderError('upstream_error', undefined, detail);
}

// ---------------------------------------------------------------------------
// Concurrency limiter
// ---------------------------------------------------------------------------

export class Semaphore {
  constructor(max) {
    this.max = Math.max(1, max | 0);
    this.active = 0;
    this.queue = [];
  }

  /** Resolves with a release() function; rejects if `signal` aborts while queued. */
  acquire(signal) {
    return new Promise((resolve, reject) => {
      if (signal?.aborted) return reject(signal.reason);
      const grant = () => {
        this.active += 1;
        let released = false;
        resolve(() => {
          if (released) return;
          released = true;
          this.active -= 1;
          this.next();
        });
      };
      if (this.active < this.max) return grant();
      const entry = { grant, reject };
      this.queue.push(entry);
      signal?.addEventListener(
        'abort',
        () => {
          const i = this.queue.indexOf(entry);
          if (i >= 0) {
            this.queue.splice(i, 1);
            reject(signal.reason);
          }
        },
        { once: true },
      );
    });
  }

  next() {
    while (this.active < this.max && this.queue.length) this.queue.shift().grant();
  }
}

// ---------------------------------------------------------------------------
// Pre-flight sign-in check
// ---------------------------------------------------------------------------

/** Path of the Claude Code binary bundled with the SDK (null if not found). */
export function bundledClaudePath() {
  try {
    const require = createRequire(import.meta.url);
    const pkg = require.resolve(`@anthropic-ai/claude-agent-sdk-${process.platform}-${process.arch}/package.json`);
    const exe = path.join(path.dirname(pkg), process.platform === 'win32' ? 'claude.exe' : 'claude');
    return fs.existsSync(exe) ? exe : null;
  } catch {
    return null;
  }
}

/**
 * Ask the bundled binary for its auth status (`auth status --json`). This does
 * not read any credentials file itself and never prints email/org details.
 * @returns {Promise<{ok:boolean, level:'info'|'warn'|'error', message:string, status?:object}>}
 */
export function checkSignIn({ env, exe = bundledClaudePath(), timeoutMs = 30000 } = {}) {
  return new Promise((resolve) => {
    if (!exe) {
      resolve({ ok: false, level: 'warn', message: 'Could not locate the bundled Claude Code binary to check sign-in.' });
      return;
    }
    const loginCmd = `"${exe}" auth login`;
    execFile(exe, ['auth', 'status', '--json'], { env, timeout: timeoutMs, windowsHide: true }, (err, stdout) => {
      let status;
      try {
        status = JSON.parse(String(stdout || '').trim());
      } catch {
        resolve({ ok: false, level: 'warn', message: `Could not read sign-in status (${err ? err.message.split('\n')[0] : 'unparseable output'}).` });
        return;
      }
      const { loggedIn, authMethod, apiProvider, loginExpiresAt, subscriptionType } = status;
      if (!loggedIn || authMethod === 'none') {
        resolve({ ok: false, level: 'error', status, message: `NOT signed in. To sign in, run this in a normal terminal, then restart the server:\n    ${loginCmd}` });
        return;
      }
      if (authMethod === 'claude.ai' && (apiProvider === 'firstParty' || !apiProvider)) {
        let message = `Signed in via Claude subscription${subscriptionType ? ` (${subscriptionType})` : ''}.`;
        let level = 'info';
        if (loginExpiresAt) {
          const days = (Date.parse(loginExpiresAt) - Date.now()) / 86400000;
          message += ` Sign-in ends ${loginExpiresAt.slice(0, 10)}.`;
          if (days < 5) {
            level = 'warn';
            message += ` Renew soon with: ${loginCmd}`;
          }
        }
        resolve({ ok: true, level, status, message });
        return;
      }
      resolve({
        ok: true,
        level: 'warn',
        status,
        message: `WARNING: Claude Code is signed in with "${authMethod}" (provider ${apiProvider}), not a claude.ai subscription - usage may be billed to that account. Run ${loginCmd} to use the subscription.`,
      });
    });
  });
}

// ---------------------------------------------------------------------------
// Provider
// ---------------------------------------------------------------------------

export function create(config) {
  const { env, insideClaudeCode } = buildChildEnv(process.env);
  const workDir = path.join(os.tmpdir(), 'word-answer-subscription-cwd');
  fs.mkdirSync(workDir, { recursive: true });
  const slots = new Semaphore(config.maxParallel);
  const disallowedTools = [...BUILTIN_TOOL_NAMES];

  /** One isolated single-shot call. Returns the final result text. */
  async function runOnce({ systemPrompt, prompt, model, signal, effort }) {
    let release;
    try {
      release = await slots.acquire(signal);
    } catch (reason) {
      throw toProviderError(reason === 'deadline' ? 'timeout' : 'upstream_error', `aborted while queued (${reason})`);
    }
    const abortController = new AbortController();
    const onAbort = () => abortController.abort(signal.reason);
    signal?.addEventListener('abort', onAbort, { once: true });
    const stderr = [];
    let result = null;
    let assistantError = null;
    let lastText = '';
    try {
      const options = {
        systemPrompt,
        tools: [],
        disallowedTools,
        mcpServers: {},
        strictMcpConfig: true,
        settingSources: [],
        skills: [],
        persistSession: false,
        maxTurns: 1,
        permissionMode: 'dontAsk',
        cwd: workDir,
        env,
        abortController,
        stderr: (d) => {
          if (stderr.length < 50) stderr.push(String(d).slice(0, 500));
        },
      };
      if (model) options.model = model;
      if (effort) options.effort = effort;
      const q = query({ prompt, options });
      for await (const msg of q) {
        if (msg.type === 'assistant') {
          if (msg.error) assistantError = msg.error;
          const t = (msg.message?.content || []).filter((b) => b.type === 'text').map((b) => b.text).join('');
          if (t) lastText = t;
        } else if (msg.type === 'result') {
          result = msg;
        }
      }
    } catch (err) {
      if (signal?.aborted || abortController.signal.aborted) {
        throw toProviderError(signal?.reason === 'deadline' ? 'timeout' : 'upstream_error', `aborted (${signal?.reason})`);
      }
      const text = `${err?.message || err} ${stderr.join(' ')}`;
      throw toProviderError(classifyText(text), `query threw: ${text.slice(0, 500)}`);
    } finally {
      signal?.removeEventListener('abort', onAbort);
      release();
    }

    if (signal?.reason === 'deadline') throw toProviderError('timeout', 'deadline');
    if (!result) throw toProviderError(classifyText(stderr.join(' ')), `no result message; stderr: ${stderr.join(' ').slice(0, 300)}`);
    if (result.subtype !== 'success') throw toProviderError('upstream_error', `result subtype ${result.subtype}`);
    if (result.is_error) {
      const code = ASSISTANT_ERROR_CODES[assistantError] || classifyText(result.result);
      throw toProviderError(code, `is_error (${assistantError || 'n/a'}, status ${result.api_error_status ?? '-'}): ${String(result.result).slice(0, 300)}`);
    }
    if (assistantError) {
      throw toProviderError(ASSISTANT_ERROR_CODES[assistantError] || 'upstream_error', `assistant error ${assistantError}`);
    }
    if (result.stop_reason === 'refusal') throw new ProviderError('upstream_error', CANT_ANSWER, 'refusal');
    const text = String(result.result ?? lastText ?? '').trim();
    if (!text) throw new ProviderError('upstream_error', CANT_ANSWER, `empty result (stop_reason=${result.stop_reason})`);
    return { text, durationMs: result.duration_ms, apiMs: result.duration_api_ms, usage: result.usage || null };
  }

  async function generate({ system, question, model, signal, onUsage }) {
    const { text, usage } = await runOnce({
      systemPrompt: system.map((b) => b.text).join('\n\n'),
      prompt: buildUserMessage(question),
      model: model || config.subscriptionModel,
      effort: config.subscriptionEffort,
      signal,
    });
    // Token counts for the helper's log (the subject router's small call is not included).
    try { if (typeof onUsage === 'function' && usage) onUsage(usage); } catch { /* logging only */ }
    return text;
  }

  /** Subject router via the cheapest model alias. Only called when there is a choice. */
  async function route({ subjects, question, signal }) {
    const { system, user } = buildRouterPrompt(subjects, question);
    const { text } = await runOnce({
      systemPrompt: `${system}\n\nReply with the chosen id only, nothing else.`,
      prompt: user,
      model: config.subscriptionRouterModel,
      effort: 'low',
      // Own short timeout: a slow router just falls back to _default.
      signal: signal ? AbortSignal.any([signal, AbortSignal.timeout(config.routerTimeoutMs)]) : AbortSignal.timeout(config.routerTimeoutMs),
    });
    const found = matchSubjectId(text, subjects);
    if (found) return found;
    throw new ProviderError('upstream_error', undefined, `router reply not an id: ${text.slice(0, 80)}`);
  }

  /** Startup check; logs one line. */
  async function preflight(log = console) {
    if (insideClaudeCode) {
      log.warn('[subscription] Server was started from inside a Claude Code session; ignoring that session\'s CLAUDE_CONFIG_DIR and related variables.');
    }
    const r = await checkSignIn({ env });
    (r.level === 'error' ? log.error : r.level === 'warn' ? log.warn : log.info).call(log, `[subscription] ${r.message}`);
    return r;
  }

  return { name, generate, route, preflight, _env: env, _workDir: workDir, _runOnce: runOnce };
}
