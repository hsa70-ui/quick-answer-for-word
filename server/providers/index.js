// Provider registry. To add a provider: create server/providers/<name>.js that
// exports `create(config) -> { name, generate, route? }`, then add one line here.
//
// Provider contract:
//   generate({ system, question, model, maxTokens, signal }) -> Promise<string>
//     system:   ordered blocks [{ kind: 'rules'|'instructions'|'knowledge', text }]
//     question: raw (untrusted) question text
//     model / maxTokens: per-subject overrides, may be undefined
//     signal:   AbortSignal; aborted with reason 'deadline' on timeout
//     returns:  the answer as restricted Markdown
//   route({ subjects, question, signal }) -> Promise<subjectId>   (optional)
//   preflight(log) -> Promise<any>   (optional startup check, logs one line)
// Providers throw ProviderError (server/errors.js) with a contract error code.
import * as api from './api.js';
import * as mock from './mock.js';
import * as subscription from './subscription.js';

export const PROVIDERS = {
  subscription,
  api,
  mock,
};

/** Resolve the provider name from config (MOCK=1 -> mock, else PROVIDER, else subscription). */
export function resolveProviderName(config) {
  return config.provider || 'subscription';
}

export function createProvider(config) {
  const providerName = resolveProviderName(config);
  const mod = PROVIDERS[providerName];
  if (!mod) {
    throw new Error(`Unknown PROVIDER "${providerName}". Available: ${Object.keys(PROVIDERS).join(', ')}`);
  }
  return mod.create(config);
}
