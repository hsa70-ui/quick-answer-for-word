// Error codes are part of the public API contract. Messages are shown to
// students, so they must stay short, friendly, and free of internals.
export const ERROR_STATUS = {
  bad_request: 400,
  rate_limited: 429,
  timeout: 504,
  upstream_error: 502,
  not_configured: 503,
};

export const DEFAULT_MESSAGES = {
  bad_request: 'That request could not be processed. Please select a question and try again.',
  rate_limited: 'Too many questions at once. Please wait a moment and try again.',
  timeout: 'This is taking longer than expected. Please try again.',
  upstream_error: "We couldn't answer this question right now. Please try again, or rephrase the question.",
  not_configured: 'The answering service is not set up yet. Please contact your administrator.',
};

export class AppError extends Error {
  /**
   * @param {keyof ERROR_STATUS} code
   * @param {string} [message] student-safe message
   * @param {string} [detail] internal detail for logs only
   */
  constructor(code, message, detail) {
    super(message || DEFAULT_MESSAGES[code] || DEFAULT_MESSAGES.upstream_error);
    this.code = ERROR_STATUS[code] ? code : 'upstream_error';
    this.status = ERROR_STATUS[this.code];
    this.detail = detail || '';
  }
}

/**
 * The typed error every provider throws: `code` is one of the contract's error
 * codes, `message` is student-safe, `detail` is for server logs only.
 */
export class ProviderError extends AppError {}

export function errorBody(requestId, err) {
  const appErr = err instanceof AppError ? err : new AppError('upstream_error');
  return {
    requestId: typeof requestId === 'string' ? requestId : null,
    error: { code: appErr.code, message: appErr.message },
  };
}
