import { test } from 'node:test';
import assert from 'node:assert/strict';
import { startTestServer, postJson, captureLog } from './helpers.js';
import { ProviderError } from '../errors.js';
import { ALLOWED_TAGS } from '../render.js';

const ERROR_CODES = ['bad_request', 'rate_limited', 'timeout', 'upstream_error', 'not_configured'];

function assertErrorShape(body, code, requestId = null) {
  assert.equal(body.requestId, requestId);
  assert.equal(body.error.code, code);
  assert.ok(ERROR_CODES.includes(body.error.code));
  assert.equal(typeof body.error.message, 'string');
  assert.ok(body.error.message.length > 0);
  assert.doesNotMatch(body.error.message, /claude|anthropic|sonnet|haiku|opus|model|\bAI\b|api key/i);
}

test('health reports mock mode, provider and subjects', async (t) => {
  const srv = await startTestServer();
  t.after(srv.close);
  const res = await fetch(`${srv.url}/api/health`);
  assert.equal(res.status, 200);
  assert.deepEqual(await res.json(), { ok: true, mock: true, provider: 'mock', subjects: ['_default'] });
});

test('mock answer has the contract shape and only allowed tags', async (t) => {
  const srv = await startTestServer();
  t.after(srv.close);
  const res = await postJson(`${srv.url}/api/answer`, { question: '  What is opportunity cost?  ', subject: null, requestId: 'r-1' });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.deepEqual(Object.keys(body).sort(), ['html', 'requestId', 'subject', 'text']);
  assert.equal(body.requestId, 'r-1');
  assert.equal(body.subject, '_default');
  assert.match(body.html, /^<p>/);
  assert.match(body.html, /<strong>Opportunity cost<\/strong>/);
  assert.match(body.html, /<ul><li>/);
  for (const [, tag] of body.html.matchAll(/<\/?([a-z0-9]+)/gi)) assert.ok(ALLOWED_TAGS.includes(tag.toLowerCase()), tag);
  assert.doesNotMatch(body.html, /<[a-z0-9]+\s+[^>]*=/i); // no attributes
  assert.match(body.text, /^Opportunity cost is the value/);
  assert.match(body.text, /\n- A student/);
  assert.doesNotMatch(body.text, /[<>*]/);
});

test('validation errors return bad_request', async (t) => {
  const srv = await startTestServer();
  t.after(srv.close);
  const url = `${srv.url}/api/answer`;
  const cases = [
    [{ requestId: 'a' }, 'a'], // missing question
    [{ requestId: 'b', question: '   ' }, 'b'], // empty after trim
    [{ requestId: 'c', question: 'x'.repeat(40001) }, 'c'], // too long
    [{ requestId: 'd', question: 42 }, 'd'], // wrong type
    [{ requestId: 'e', question: 'ok', subject: 5 }, 'e'], // bad subject
    [{ question: 'ok' }, null], // missing requestId
    [[1, 2], null], // not an object
  ];
  for (const [body, rid] of cases) {
    const res = await postJson(url, body);
    assert.equal(res.status, 400, JSON.stringify(body).slice(0, 60));
    assertErrorShape(await res.json(), 'bad_request', rid);
  }
  // 40000 chars exactly is fine
  const ok = await postJson(url, { requestId: 'f', question: 'x'.repeat(40000) });
  assert.equal(ok.status, 200);
  // malformed JSON
  const bad = await postJson(url, '{"question": ');
  assert.equal(bad.status, 400);
  assertErrorShape(await bad.json(), 'bad_request');
  // body over 256kb
  const big = await postJson(url, { requestId: 'g', question: 'x'.repeat(300 * 1024) });
  assert.equal(big.status, 413);
  assertErrorShape(await big.json(), 'bad_request');
});

test('per-IP rate limit returns rate_limited', async (t) => {
  const srv = await startTestServer({ env: { RATE_LIMIT_PER_MIN: '3' } });
  t.after(srv.close);
  const statuses = [];
  for (let i = 0; i < 5; i++) {
    const res = await postJson(`${srv.url}/api/answer`, { requestId: `r${i}`, question: 'q' });
    statuses.push(res.status);
    if (res.status === 429) assertErrorShape(await res.json(), 'rate_limited', `r${i}`);
    else await res.json();
  }
  assert.deepEqual(statuses, [200, 200, 200, 429, 429]);
});

test('overall deadline returns timeout', async (t) => {
  const srv = await startTestServer({ env: { MOCK_DELAY_MS: '5000', ANSWER_TIMEOUT_MS: '100' } });
  t.after(srv.close);
  const res = await postJson(`${srv.url}/api/answer`, { requestId: 't1', question: 'q' });
  assert.equal(res.status, 504);
  assertErrorShape(await res.json(), 'timeout', 't1');
});

test('provider errors are passed through with their contract code; unknown errors become upstream_error', async (t) => {
  let mode = 'provider';
  const provider = {
    name: 'fake',
    async generate() {
      if (mode === 'provider') throw new ProviderError('not_configured');
      throw new Error('secret internal detail sk-ant-123');
    },
  };
  const srv = await startTestServer({ provider });
  t.after(srv.close);
  const a = await postJson(`${srv.url}/api/answer`, { requestId: 'p1', question: 'q' });
  assert.equal(a.status, 503);
  assertErrorShape(await a.json(), 'not_configured', 'p1');
  mode = 'crash';
  const b = await postJson(`${srv.url}/api/answer`, { requestId: 'p2', question: 'q' });
  assert.equal(b.status, 502);
  const body = await b.json();
  assertErrorShape(body, 'upstream_error', 'p2');
  assert.doesNotMatch(JSON.stringify(body), /secret|sk-ant/);
});

test('provider receives ordered system blocks and per-subject overrides', async (t) => {
  let seen;
  const provider = {
    name: 'fake',
    async generate(args) {
      seen = args;
      return 'Answer.';
    },
  };
  const srv = await startTestServer({
    provider,
    subjectsSpec: {
      _default: { instructions: 'd' },
      econ: { json: { name: 'Econ', description: 'm', model: 'some-model', maxTokens: 999 }, instructions: 'e', knowledge: { 'k.md': 'facts' } },
    },
  });
  t.after(srv.close);
  const res = await postJson(`${srv.url}/api/answer`, { requestId: 's1', question: ' Q? ', subject: 'econ' });
  assert.equal(res.status, 200);
  assert.equal((await res.json()).subject, 'econ');
  assert.deepEqual(seen.system.map((b) => b.kind), ['rules', 'instructions', 'knowledge']);
  assert.equal(seen.question, 'Q?');
  assert.equal(seen.model, 'some-model');
  assert.equal(seen.maxTokens, 999);
  assert.ok(seen.signal instanceof AbortSignal);
});

test('activity emits start/success/failure and /api/activity reports state', async (t) => {
  let release;
  const gate = new Promise((r) => (release = r));
  let fail = false;
  const provider = {
    name: 'fake',
    async generate() {
      await gate;
      if (fail) throw new ProviderError('upstream_error');
      return 'Done.';
    },
  };
  const srv = await startTestServer({ provider });
  t.after(srv.close);
  const events = [];
  for (const e of ['start', 'success', 'failure']) srv.activity.on(e, (p) => events.push([e, p]));

  const pending = postJson(`${srv.url}/api/answer`, { requestId: 'a1', question: 'q' });
  while (srv.activity.inFlight === 0) await new Promise((r) => setTimeout(r, 5));
  assert.deepEqual(await (await fetch(`${srv.url}/api/activity`)).json(), { inFlight: 1, lastFailure: null });
  release();
  assert.equal((await pending).status, 200);

  fail = true;
  assert.equal((await postJson(`${srv.url}/api/answer`, { requestId: 'a2', question: 'q' })).status, 502);

  assert.deepEqual(events.map(([e, p]) => [e, p.requestId]), [
    ['start', 'a1'],
    ['success', 'a1'],
    ['start', 'a2'],
    ['failure', 'a2'],
  ]);
  assert.equal(events[1][1].subject, '_default');
  assert.equal(events[3][1].code, 'upstream_error');
  const snap = await (await fetch(`${srv.url}/api/activity`)).json();
  assert.equal(snap.inFlight, 0);
  assert.equal(snap.lastFailure.code, 'upstream_error');
  assert.equal(typeof snap.lastFailure.message, 'string');
  assert.ok(!Number.isNaN(Date.parse(snap.lastFailure.at)));
});

test('one log line per request; question text only with LOG_QUESTIONS=1', async (t) => {
  const log = captureLog();
  const srv = await startTestServer({ log });
  t.after(srv.close);
  await (await postJson(`${srv.url}/api/answer`, { requestId: 'l1', question: 'secret question' })).json();
  const lines = log.lines.filter((l) => l.startsWith('[answer]'));
  assert.equal(lines.length, 1);
  assert.match(lines[0], /requestId="l1" subject=_default via=only-default qlen=15 ms=\d+ outcome=ok/);
  assert.doesNotMatch(lines[0], /secret question/);

  const log2 = captureLog();
  const srv2 = await startTestServer({ log: log2, env: { LOG_QUESTIONS: '1' } });
  t.after(srv2.close);
  await (await postJson(`${srv2.url}/api/answer`, { requestId: 'l2', question: 'secret question' })).json();
  assert.match(log2.lines.find((l) => l.startsWith('[answer]')), /question="secret question"/);
});

test('CORS only for ALLOWED_ORIGINS', async (t) => {
  const srv = await startTestServer({ env: { ALLOWED_ORIGINS: 'https://allowed.example' } });
  t.after(srv.close);
  const ok = await fetch(`${srv.url}/api/answer`, { method: 'OPTIONS', headers: { Origin: 'https://allowed.example' } });
  assert.equal(ok.status, 204);
  assert.equal(ok.headers.get('access-control-allow-origin'), 'https://allowed.example');
  const no = await fetch(`${srv.url}/api/health`, { headers: { Origin: 'https://evil.example' } });
  assert.equal(no.headers.get('access-control-allow-origin'), null);
});

test('client-log accepts a diagnostic line, prints it on one line and returns 204', async () => {
  const log = captureLog();
  const srv = await startTestServer({ log });
  try {
    const res = await postJson(`${srv.url}/api/client-log`, { message: 'invoked\nsource=ribbon' });
    assert.equal(res.status, 204);
    assert.ok(log.lines.includes('[addin] invoked source=ribbon'));
  } finally {
    await srv.close();
  }
});

test('doc passes the url to the document cleaner and returns 204', async () => {
  const seen = [];
  const cleaner = { track: (url) => seen.push(url) };
  const srv = await startTestServer({ cleaner });
  try {
    const res = await postJson(`${srv.url}/api/doc`, { url: 'C:\Docs\Report.docx' });
    assert.equal(res.status, 204);
    assert.deepEqual(seen, ['C:\Docs\Report.docx']);
    // No url / not a string: nothing tracked, still 204.
    assert.equal((await postJson(`${srv.url}/api/doc`, {})).status, 204);
    assert.equal((await postJson(`${srv.url}/api/doc`, { url: 5 })).status, 204);
    assert.deepEqual(seen, ['C:\Docs\Report.docx']);
  } finally {
    await srv.close();
  }
});

test('doc returns 204 when the cleaner is off or throws', async () => {
  const srv = await startTestServer();
  const broken = await startTestServer({ cleaner: { track: () => { throw new Error('C:\secret\path'); } } });
  try {
    assert.equal((await postJson(`${srv.url}/api/doc`, { url: 'C:\Docs\Report.docx' })).status, 204);
    assert.equal((await postJson(`${broken.url}/api/doc`, { url: 'C:\Docs\Report.docx' })).status, 204);
  } finally {
    await srv.close();
    await broken.close();
  }
});

// ---------------------------------------------------------------------------
// Source documents
// ---------------------------------------------------------------------------

async function sourceStore(files) {
  const fs = await import('node:fs');
  const os = await import('node:os');
  const path = await import('node:path');
  const { SourceStore } = await import('../sources.js');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'api-sources-'));
  for (const [name, text] of Object.entries(files)) fs.writeFileSync(path.join(dir, name), text);
  return new SourceStore(dir, { cacheDir: `${dir}-cache`, log: { info() {}, warn() {}, error() {} }, settleMs: 0 });
}

test('answer sends the source documents to the provider as the last system block and logs sources=', async (t) => {
  let seen;
  const provider = {
    name: 'fake',
    async generate(args) {
      seen = args;
      return 'Answer.';
    },
  };
  const log = captureLog();
  const sources = await sourceStore({ 'Notes.txt': 'The capital of Atlantis is Poseidonia.', 'Unused.doc': 'old format' });
  const srv = await startTestServer({ provider, sources, log });
  t.after(srv.close);
  const res = await postJson(`${srv.url}/api/answer`, { requestId: 'src1', question: 'What is the capital of Atlantis?' });
  assert.equal(res.status, 200);
  assert.deepEqual(seen.system.map((b) => b.kind), ['rules', 'instructions', 'sources']);
  const block = seen.system.at(-1).text;
  assert.match(block, /^<source_material>\n/);
  assert.match(block, /<document name="Notes\.txt">\nThe capital of Atlantis is Poseidonia\.\n<\/document>\n<\/source_material>$/);
  assert.doesNotMatch(block, /Unused/);
  const line = log.lines.find((l) => l.startsWith('[answer]'));
  assert.match(line, /outcome=ok sources=1\/1/);
  assert.doesNotMatch(line, /Poseidonia/);
});

test('a failing source store is logged and the answer goes ahead without sources', async (t) => {
  let seen;
  const provider = { name: 'fake', async generate(args) { seen = args; return 'Answer.'; } };
  const log = captureLog();
  const sources = { select: async () => { throw new Error('C:\secret\path boom'); }, list: () => [], totals: () => ({ files: 0, totalTokens: 0, budgetTokens: 1, overBudget: false }) };
  const srv = await startTestServer({ provider, sources, log });
  t.after(srv.close);
  const res = await postJson(`${srv.url}/api/answer`, { requestId: 'src2', question: 'q' });
  assert.equal(res.status, 200);
  assert.deepEqual(seen.system.map((b) => b.kind), ['rules', 'instructions']);
  assert.ok(log.lines.some((l) => /^\[sources\] could not pick source documents/.test(l)));
  assert.ok(!log.lines.some((l) => l.includes('secret')));
  assert.match(log.lines.find((l) => l.startsWith("[answer]")), /outcome=ok sources=-/);
});

test('/api/sources lists files and totals without their contents', async (t) => {
  const sources = await sourceStore({ 'Notes.txt': 'Secret content of the notes file.', 'Old.ppt': 'x' });
  await sources.refresh();
  const srv = await startTestServer({ sources });
  t.after(srv.close);
  const res = await fetch(`${srv.url}/api/sources`);
  assert.equal(res.status, 200);
  const raw = await res.text();
  assert.doesNotMatch(raw, /Secret content/);
  const body = JSON.parse(raw);
  assert.equal(body.enabled, true);
  assert.deepEqual(body.files.map((f) => [f.name, f.status]), [['Notes.txt', 'ready'], ['Old.ppt', 'unsupported']]);
  assert.equal(body.files[0].tokens, 9);
  assert.equal(body.totalFiles, 2);
  assert.equal(body.readyFiles, 1);
  assert.equal(body.totalTokens, 9);
  assert.equal(body.budgetTokens, 60000);
  assert.equal(body.overBudget, false);
});

test('without a source store: answers work, no sources= in the log, /api/sources says disabled', async (t) => {
  let seen;
  const provider = { name: 'fake', async generate(args) { seen = args; return 'Answer.'; } };
  const log = captureLog();
  const srv = await startTestServer({ provider, log });
  t.after(srv.close);
  assert.equal((await postJson(`${srv.url}/api/answer`, { requestId: 'n1', question: 'q' })).status, 200);
  assert.ok(!seen.system.some((b) => b.kind === 'sources'));
  assert.doesNotMatch(log.lines.find((l) => l.startsWith('[answer]')), /sources=/);
  const body = await (await fetch(`${srv.url}/api/sources`)).json();
  assert.equal(body.enabled, false);
  assert.deepEqual(body.files, []);
});
