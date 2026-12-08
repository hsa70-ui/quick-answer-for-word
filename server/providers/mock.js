// Provider: canned answer after a short delay. Used when no API key is set or
// MOCK=1 / PROVIDER=mock. No subject router (routing falls back to _default).
import { ProviderError } from '../errors.js';

export const name = 'mock';

export const MOCK_MARKDOWN = `**Opportunity cost** is the value of the next best alternative that is given up when a choice is made. Because resources such as time, money and labour are **scarce**, choosing one option always means sacrificing another, so every decision carries an opportunity cost even when no money changes hands.

- A student who spends an evening working a paid shift gives up the revision time they could have used instead.
- A government that spends more on healthcare may have to spend less on education or infrastructure.
- A firm that uses a factory to make one product cannot use it to make another at the same time.

Understanding opportunity cost helps individuals, firms and governments make *rational* decisions by comparing the benefits of each option with what must be sacrificed to obtain it.`;

function wait(ms, signal) {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) return reject(signal.reason);
    const t = setTimeout(resolve, ms);
    signal?.addEventListener(
      'abort',
      () => {
        clearTimeout(t);
        reject(signal.reason);
      },
      { once: true },
    );
  });
}

export function create(config) {
  async function generate({ signal }) {
    try {
      await wait(config.mockDelayMs, signal);
    } catch (reason) {
      if (reason === 'deadline') throw new ProviderError('timeout');
      throw new ProviderError('upstream_error', 'The request was cancelled.', 'aborted');
    }
    // Test switch: MOCK_FAIL=1 makes every answer fail (exercises error paths/indicator).
    if (config.mockFail) throw new ProviderError('upstream_error', undefined, 'MOCK_FAIL=1');
    return MOCK_MARKDOWN;
  }
  // No `route`: the router step is skipped for this provider.
  return { name, generate };
}
