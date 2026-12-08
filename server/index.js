// Entry point: load .env, build the app, listen on HTTPS (dev certs) or HTTP.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import https from 'node:https';
import { ROOT_DIR, loadConfig } from './config.js';

// Load .env from the project root if present (real env vars take precedence).
const envPath = path.join(ROOT_DIR, '.env');
if (fs.existsSync(envPath)) process.loadEnvFile(envPath);

const { createApp } = await import('./app.js');
const { SubjectStore } = await import('./subjects.js');
const { createProvider } = await import('./providers/index.js');
const { activity } = await import('./activity.js');
const { startIndicator } = await import('./indicator/index.js');
const { createDocCleaner } = await import('./docCleaner.js');
const { SourceStore } = await import('./sources.js');

const config = loadConfig();
const log = console;

const store = new SubjectStore(config.subjectsDir, { log, knowledgeWarnTokens: config.knowledgeWarnTokens });
let provider;
try {
  provider = createProvider(config);
} catch (err) {
  log.error(`[startup] ${err.message}`);
  process.exit(1);
}

if (provider.name === 'mock') {
  log.info(`[startup] Provider: mock - canned answers after ${config.mockDelayMs} ms${config.mockFail ? ' (MOCK_FAIL=1: every answer fails)' : ''}`);
} else if (provider.name === 'subscription') {
  log.info(`[startup] Provider: subscription (Claude Code sign-in) - model ${config.subscriptionModel}, router ${config.subscriptionRouterModel}, max ${config.maxParallel} in parallel`);
} else if (provider.name === 'api') {
  log.info(`[startup] Provider: api - answer model ${config.answerModel} (effort ${config.answerEffort}), router model ${config.routerModel}`);
} else {
  log.info(`[startup] Provider: ${provider.name}`);
}
log.info(`[startup] Subjects: ${store.ids().join(', ')}`);

function findTls() {
  const certDir = path.join(process.env.USERPROFILE || os.homedir(), '.office-addin-dev-certs');
  const certPath = config.tlsCert || path.join(certDir, 'localhost.crt');
  const keyPath = config.tlsKey || path.join(certDir, 'localhost.key');
  if (fs.existsSync(certPath) && fs.existsSync(keyPath)) {
    return { cert: fs.readFileSync(certPath), key: fs.readFileSync(keyPath), certPath };
  }
  if (config.tlsCert || config.tlsKey) log.warn(`[startup] TLS_CERT/TLS_KEY set but not found: ${certPath}, ${keyPath}`);
  return null;
}

// Optional provider pre-flight (e.g. subscription sign-in check). Never fatal.
if (typeof provider.preflight === 'function') {
  provider.preflight(log).catch((err) => log.warn(`[startup] pre-flight check failed: ${err.message}`));
}

// Removes the add-in's hidden reference from documents it was used in, after Word closes them.
let cleaner = null;
if (config.docCleaner) {
  cleaner = createDocCleaner({ addinId: config.addinId, log });
  cleaner.start();
  log.info(`[startup] Document cleaner: on - ${cleaner.pending().length} document(s) waiting to be cleaned`);
} else {
  log.info('[startup] Document cleaner: off (DOC_CLEANER=0)');
}

// Source documents: whatever is in the sources folder is read before every answer.
let sources = null;
if (config.sources) {
  sources = new SourceStore(config.sourcesDir, { cacheDir: config.sourcesCacheDir, log, budgetTokens: config.sourcesBudgetTokens });
  sources.start();
  log.info(
    `[startup] Sources: on - folder "${path.basename(config.sourcesDir)}", checked every 2 s, ` +
      `up to ~${config.sourcesBudgetTokens.toLocaleString('en-US')} tokens per answer`,
  );
} else {
  log.info('[startup] Sources: off (SOURCES=0)');
}

const app = createApp({ config, store, provider, activity, log, cleaner, sources });
const indicator = startIndicator({ activity, config, log });
const tls = findTls();
const scheme = tls ? 'https' : 'http';

// Listen on this computer only. "localhost" can mean 127.0.0.1 or ::1 depending on the
// program asking, so both are opened. LISTEN_HOST overrides this (for example 0.0.0.0 to
// accept connections from other computers, which lets them use your Claude sign-in).
const hosts = config.listenHost ? [config.listenHost] : ['127.0.0.1', '::1'];
const servers = [];
let listening = 0;
hosts.forEach((host, index) => {
  const server = tls ? https.createServer({ cert: tls.cert, key: tls.key }, app) : http.createServer(app);
  server.on('error', (err) => {
    // A PC with IPv6 switched off cannot open ::1; 127.0.0.1 alone is enough.
    if (index > 0 && listening > 0 && err.code !== 'EADDRINUSE') {
      log.warn(`[startup] not listening on ${host} (${err.code || err.message}); continuing on ${hosts[0]}`);
      return;
    }
    log.error(`[startup] could not listen on ${host} port ${config.port}: ${err.message}`);
    process.exit(1);
  });
  server.listen(config.port, host, () => {
    listening += 1;
    if (listening > 1) return;
    if (!tls) log.warn('[startup] WARNING: no dev certificates found - serving plain HTTP. Word requires HTTPS; run `npm run certs` (needs approval) or set TLS_CERT/TLS_KEY.');
    else log.info(`[startup] TLS cert: ${tls.certPath}`);
    log.info(`[startup] Listening on ${scheme}://localhost:${config.port}, this computer only${config.listenHost ? ` (LISTEN_HOST=${config.listenHost})` : ''} (static: ${config.staticDir})`);
  });
  servers.push(server);
});

function shutdown() {
  indicator?.stop();
  cleaner?.stop();
  sources?.stop();
  let open = servers.length;
  for (const server of servers) server.close(() => { open -= 1; if (open <= 0) process.exit(0); });
  setTimeout(() => process.exit(0), 3000).unref();
}
process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);
