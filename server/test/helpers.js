import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { loadConfig } from '../config.js';
import { createApp } from '../app.js';
import { SubjectStore } from '../subjects.js';
import { Activity } from '../activity.js';

export const quietLog = { info() {}, warn() {}, error() {} };

export function captureLog() {
  const lines = [];
  const push = (l) => lines.push(String(l));
  return { lines, info: push, warn: push, error: push };
}

/** Create a temp subjects dir from { id: { json, instructions, knowledge: {file: text} } }. */
export function makeSubjectsDir(spec) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subjects-test-'));
  for (const [id, s] of Object.entries(spec)) {
    const sdir = path.join(dir, id);
    fs.mkdirSync(sdir, { recursive: true });
    if (s.json !== undefined) fs.writeFileSync(path.join(sdir, 'subject.json'), typeof s.json === 'string' ? s.json : JSON.stringify(s.json));
    if (s.instructions !== undefined) fs.writeFileSync(path.join(sdir, 'instructions.md'), s.instructions);
    if (s.knowledge) {
      fs.mkdirSync(path.join(sdir, 'knowledge'));
      for (const [f, t] of Object.entries(s.knowledge)) fs.writeFileSync(path.join(sdir, 'knowledge', f), t);
    }
  }
  return dir;
}

/**
 * Start the app on an ephemeral port. Returns { url, close, activity, provider }.
 * `sources` is an optional SourceStore (or stub with select/list/totals).
 */
export async function startTestServer({ env = {}, provider, subjectsSpec, log = quietLog, cleaner, sources } = {}) {
  const subjectsDir = makeSubjectsDir(
    subjectsSpec || { _default: { json: { name: 'General', description: 'x' }, instructions: 'Be concise.' } },
  );
  const config = loadConfig({ MOCK: '1', MOCK_DELAY_MS: '0', STATIC_DIR: path.join(subjectsDir, 'no-static'), ...env });
  config.subjectsDir = subjectsDir;
  const store = new SubjectStore(subjectsDir, { log, checkIntervalMs: 0 });
  let prov = provider;
  if (!prov) {
    const { createProvider } = await import('../providers/index.js');
    prov = createProvider(config);
  }
  const activity = new Activity();
  const app = createApp({ config, store, provider: prov, activity, log, cleaner, sources });
  const server = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  const { port } = server.address();
  return {
    url: `http://127.0.0.1:${port}`,
    activity,
    provider: prov,
    subjectsDir,
    close: () =>
      new Promise((resolve) => {
        app.locals.limiter.close();
        server.closeAllConnections?.();
        server.close(() => resolve());
      }),
  };
}

export function postJson(url, body, headers = {}) {
  return fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', ...headers },
    body: typeof body === 'string' ? body : JSON.stringify(body),
  });
}
