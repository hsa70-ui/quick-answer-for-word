import { test } from 'node:test';
import assert from 'node:assert/strict';
import Anthropic from '@anthropic-ai/sdk';
import { loadConfig } from '../config.js';
import { createProvider, resolveProviderName, PROVIDERS } from '../providers/index.js';
import { mapApiError, toSdkSystem } from '../providers/api.js';
import { ProviderError } from '../errors.js';

test('provider selection: MOCK=1, then PROVIDER, else subscription', () => {
  assert.equal(resolveProviderName(loadConfig({})), 'subscription');
  assert.equal(resolveProviderName(loadConfig({ ANTHROPIC_API_KEY: 'k' })), 'subscription');
  assert.equal(resolveProviderName(loadConfig({ PROVIDER: 'api', MOCK: '1' })), 'mock');
  assert.equal(resolveProviderName(loadConfig({ PROVIDER: 'mock' })), 'mock');
  assert.equal(resolveProviderName(loadConfig({ PROVIDER: 'api' })), 'api');
  assert.throws(() => createProvider(loadConfig({ PROVIDER: 'nope' })), /Unknown PROVIDER/);
  for (const [name, mod] of Object.entries(PROVIDERS)) {
    assert.equal(mod.name, name);
    assert.equal(typeof mod.create, 'function');
  }
});

test('api provider can be constructed without making requests', () => {
  const p = createProvider(loadConfig({ PROVIDER: 'api', ANTHROPIC_API_KEY: 'test-not-a-real-key' }));
  assert.equal(p.name, 'api');
  assert.equal(typeof p.generate, 'function');
  assert.equal(typeof p.route, 'function');
});

test('api provider puts the cache breakpoint on the last system block only', () => {
  const blocks = toSdkSystem([
    { kind: 'rules', text: 'r' },
    { kind: 'instructions', text: 'i' },
    { kind: 'knowledge', text: 'k' },
  ]);
  assert.deepEqual(blocks, [
    { type: 'text', text: 'r' },
    { type: 'text', text: 'i' },
    { type: 'text', text: 'k', cache_control: { type: 'ephemeral' } },
  ]);
});

test('SDK errors map to contract codes', () => {
  const headers = new Headers();
  const mk = (status, type) => Anthropic.APIError.generate(status, { type: 'error', error: { type, message: 'm' } }, 'm', headers);
  const cases = [
    [mk(401, 'authentication_error'), 'not_configured'],
    [mk(403, 'permission_error'), 'not_configured'],
    [mk(429, 'rate_limit_error'), 'rate_limited'],
    [mk(529, 'overloaded_error'), 'upstream_error'],
    [mk(500, 'api_error'), 'upstream_error'],
    [mk(400, 'invalid_request_error'), 'upstream_error'],
    [mk(404, 'not_found_error'), 'upstream_error'],
    [new Anthropic.APIConnectionTimeoutError(), 'timeout'],
    [new Anthropic.APIConnectionError({ message: 'net' }), 'upstream_error'],
    [new Error('weird'), 'upstream_error'],
  ];
  for (const [err, code] of cases) {
    const mapped = mapApiError(err);
    assert.ok(mapped instanceof ProviderError);
    assert.equal(mapped.code, code, `${err.constructor.name} ${err.status}`);
  }
  const ac = new AbortController();
  ac.abort('deadline');
  assert.equal(mapApiError(new Anthropic.APIUserAbortError(), ac.signal).code, 'timeout');
});

test('mock provider honours abort with deadline as timeout', async () => {
  const p = createProvider(loadConfig({ MOCK: '1', MOCK_DELAY_MS: '5000' }));
  const ac = new AbortController();
  setTimeout(() => ac.abort('deadline'), 20);
  await assert.rejects(p.generate({ system: [], question: 'q', signal: ac.signal }), (e) => e instanceof ProviderError && e.code === 'timeout');
});
