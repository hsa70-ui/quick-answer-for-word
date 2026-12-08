// Offline tests for the subscription provider (no Claude Code process is started).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { buildChildEnv, classifyText, Semaphore } from '../providers/subscription.js';
import { startIndicator } from '../indicator/index.js';
import { Activity } from '../activity.js';

test('indicator is not started when INDICATOR=0 (or off Windows)', () => {
  const log = { info() {}, warn() {} };
  assert.equal(startIndicator({ activity: new Activity(), config: { indicator: false }, log }), null);
});

test('child env drops API credentials and parent-session variables', () => {
  const normal = buildChildEnv({
    PATH: 'p',
    USERPROFILE: 'u',
    ANTHROPIC_API_KEY: 'sk-x',
    ANTHROPIC_AUTH_TOKEN: 't',
    ANTHROPIC_BASE_URL: 'http://proxy',
    ANTHROPIC_PROFILE: 'work',
    CLAUDE_CODE_USE_BEDROCK: '1',
    CLAUDE_CODE_OAUTH_TOKEN: 'oauth',
    CLAUDE_CODE_GIT_BASH_PATH: 'C:\\git\\bash.exe',
    CLAUDE_CONFIG_DIR: 'C:\\cfg',
  });
  assert.equal(normal.insideClaudeCode, false);
  assert.deepEqual(Object.keys(normal.env).sort(), ['CLAUDE_AGENT_SDK_CLIENT_APP', 'CLAUDE_CODE_GIT_BASH_PATH', 'CLAUDE_CODE_OAUTH_TOKEN', 'CLAUDE_CONFIG_DIR', 'PATH', 'USERPROFILE']);

  const nested = buildChildEnv({
    PATH: 'p',
    CLAUDECODE: '1',
    CLAUDE_CODE_ENTRYPOINT: 'cli',
    CLAUDE_CODE_SESSION_ID: 's',
    CLAUDE_CONFIG_DIR: 'C:\\parent-cfg',
    CLAUDE_CODE_OAUTH_TOKEN: 'parent',
    CLAUDE_AGENT_SDK_VERSION: '1',
    CLAUDE_PID: '1',
    AI_AGENT: 'x',
    MCP_CONNECTION_NONBLOCKING: '1',
    ANTHROPIC_BASE_URL: 'http://parent-proxy',
  });
  assert.equal(nested.insideClaudeCode, true);
  assert.deepEqual(Object.keys(nested.env).sort(), ['CLAUDE_AGENT_SDK_CLIENT_APP', 'PATH']);
});

test('failure text classification', () => {
  assert.equal(classifyText('Not logged in · Please run /login'), 'not_configured');
  assert.equal(classifyText('Login expired · Please run /login'), 'not_configured');
  assert.equal(classifyText("You've hit your session limit · resets 5pm"), 'rate_limited');
  assert.equal(classifyText("You've hit your weekly limit"), 'rate_limited');
  assert.equal(classifyText('API Error: 500 Internal server error'), 'upstream_error');
});

test('semaphore caps concurrency and honours abort while queued', async () => {
  const s = new Semaphore(2);
  const r1 = await s.acquire();
  const r2 = await s.acquire();
  let third = false;
  const p3 = s.acquire().then((r) => {
    third = true;
    return r;
  });
  const ac = new AbortController();
  const p4 = s.acquire(ac.signal);
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(third, false);
  ac.abort('deadline');
  await assert.rejects(p4, (e) => e === 'deadline');
  r1();
  const r3 = await p3;
  assert.equal(third, true);
  assert.equal(s.active, 2);
  r2();
  r3();
  assert.equal(s.active, 0);
});
