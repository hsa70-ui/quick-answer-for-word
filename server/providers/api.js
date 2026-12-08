// Provider: Anthropic Messages API via the official SDK.
// The API key is read by the SDK from ANTHROPIC_API_KEY and is never logged.
//
// NOTE: this live path cannot be exercised without an API key; it was written
// against the claude-api skill reference for @anthropic-ai/sdk 1.18.
import Anthropic from '@anthropic-ai/sdk';
import { ProviderError } from '../errors.js';
import { buildUserMessage, buildRouterPrompt } from '../prompt.js';

export const name = 'api';

// Models that accept the server-side refusal fallback (`fallbacks: "default"`,
// beta `server-side-fallback-2026-07-01`). Haiku 5.5 has no server-side
// fallback, so it is deliberately absent.
const FALLBACK_CAPABLE = new Set([
  'claude-sonnet-5-5',
  'claude-opus-5-5',
  'claude-opus-5',
  'claude-fable-5-1',
  'claude-fable-5-2',
]);
const FALLBACK_BETA = 'server-side-fallback-2026-07-01';
const EFFORTS = new Set(['low', 'medium', 'high', 'xhigh', 'max']);
const BUSY = 'The service is busy right now. Please wait a moment and try again.';
const CANT_ANSWER = "We couldn't answer this question. Please try rephrasing it.";

function textOf(message) {
  return (message.content || [])
    .filter((b) => b.type === 'text')
    .map((b) => b.text)
    .join('')
    .trim();
}

/** Provider-neutral blocks -> SDK system blocks, cache breakpoint on the last one. */
export function toSdkSystem(system) {
  const blocks = system.map((b) => ({ type: 'text', text: b.text }));
  if (blocks.length) blocks[blocks.length - 1].cache_control = { type: 'ephemeral' };
  return blocks;
}

/**
 * Map any SDK error to a ProviderError (most specific class first).
 * `signal.reason === 'deadline'` distinguishes our timeout from a client disconnect.
 */
export function mapApiError(err, signal) {
  if (err instanceof ProviderError) return err;
  const detail = `${err?.constructor?.name || 'Error'}${err?.status ? ` ${err.status}` : ''}${err?.type ? ` ${err.type}` : ''}: ${err?.message || ''}`.slice(0, 500);

  if (err instanceof Anthropic.APIUserAbortError || err?.name === 'AbortError') {
    if (signal?.reason === 'deadline') return new ProviderError('timeout', undefined, detail);
    return new ProviderError('upstream_error', 'The request was cancelled.', `aborted: ${detail}`);
  }
  if (err instanceof Anthropic.APIConnectionTimeoutError) return new ProviderError('timeout', undefined, detail);
  if (err instanceof Anthropic.CredentialsError) return new ProviderError('not_configured', undefined, detail);
  if (err instanceof Anthropic.AuthenticationError || err instanceof Anthropic.PermissionDeniedError) {
    return new ProviderError('not_configured', undefined, detail);
  }
  if (err instanceof Anthropic.RateLimitError) return new ProviderError('rate_limited', BUSY, detail);
  if (err instanceof Anthropic.NotFoundError) return new ProviderError('upstream_error', undefined, `model/resource not found: ${detail}`);
  if (err instanceof Anthropic.BadRequestError) return new ProviderError('upstream_error', undefined, detail);
  if (err instanceof Anthropic.InternalServerError) return new ProviderError('upstream_error', undefined, detail); // incl. 504/529
  if (err instanceof Anthropic.APIConnectionError) return new ProviderError('upstream_error', undefined, detail);
  if (err instanceof Anthropic.APIError) {
    // Errors inside an SSE stream arrive as a plain APIError (status 200/unset)
    // and are not retried by the SDK; classify by `type`.
    if (err.type === 'rate_limit_error') return new ProviderError('rate_limited', BUSY, detail);
    return new ProviderError('upstream_error', undefined, detail);
  }
  return new ProviderError('upstream_error', undefined, detail);
}

export function create(config) {
  const client = new Anthropic({
    // Per-attempt HTTP timeout; the overall deadline is enforced via AbortSignal.
    timeout: config.answerTimeoutMs,
    // The SDK retries 408/409/429/5xx (incl. 529 overloaded) with backoff.
    maxRetries: 2,
  });

  /**
   * Streams internally (no idle timeouts on long answers) and resolves once
   * the full message has arrived.
   */
  async function generate({ system, question, model, maxTokens, signal }) {
    const params = {
      model: model || config.answerModel,
      max_tokens: maxTokens || config.answerMaxTokens,
      system: toSdkSystem(system),
      messages: [{ role: 'user', content: buildUserMessage(question) }],
    };
    // Thinking stays at the model default (adaptive); depth is set by effort.
    if (EFFORTS.has(config.answerEffort)) params.output_config = { effort: config.answerEffort };

    const useFallbacks = config.answerFallbacks === 'default' && FALLBACK_CAPABLE.has(params.model);
    let message;
    try {
      const stream = useFallbacks
        ? client.beta.messages.stream({ ...params, betas: [FALLBACK_BETA], fallbacks: 'default' }, { signal })
        : client.messages.stream(params, { signal });
      message = await stream.finalMessage();
    } catch (err) {
      throw mapApiError(err, signal);
    }

    if (message.stop_reason === 'refusal') {
      throw new ProviderError('upstream_error', CANT_ANSWER, `refusal (category=${message.stop_details?.category ?? 'unknown'}, model=${message.model})`);
    }
    const markdown = textOf(message);
    if (!markdown) throw new ProviderError('upstream_error', CANT_ANSWER, `empty output (stop_reason=${message.stop_reason})`);
    if (message.stop_reason === 'max_tokens') console.warn(`[api] answer hit max_tokens (${params.max_tokens}); returning truncated text`);
    return markdown;
  }

  /** Pick a subject id with the cheap router model (structured JSON output). */
  async function route({ subjects, question, signal }) {
    const ids = subjects.map((s) => s.id);
    const { system, user } = buildRouterPrompt(subjects, question);
    let response;
    try {
      response = await client.messages.create(
        {
          model: config.routerModel,
          max_tokens: 2048,
          system,
          messages: [{ role: 'user', content: user }],
          output_config: {
            effort: 'low',
            format: {
              type: 'json_schema',
              schema: {
                type: 'object',
                properties: { subject: { type: 'string', enum: ids } },
                required: ['subject'],
                additionalProperties: false,
              },
            },
          },
        },
        { signal, timeout: config.routerTimeoutMs, maxRetries: 1 },
      );
    } catch (err) {
      throw mapApiError(err, signal);
    }
    if (response.stop_reason !== 'end_turn') throw new ProviderError('upstream_error', undefined, `router stop_reason=${response.stop_reason}`);
    const parsed = JSON.parse(textOf(response));
    if (!ids.includes(parsed?.subject)) throw new ProviderError('upstream_error', undefined, `router returned unknown subject: ${parsed?.subject}`);
    return parsed.subject;
  }

  return { name, generate, route };
}
