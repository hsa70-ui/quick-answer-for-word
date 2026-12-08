// Simple fixed-window in-memory rate limiter keyed by client IP.
export class RateLimiter {
  /**
   * @param {number} limit  max requests per window (0 disables limiting)
   * @param {number} windowMs
   */
  constructor(limit, windowMs = 60_000, now = () => Date.now()) {
    this.limit = limit;
    this.windowMs = windowMs;
    this.now = now;
    this.hits = new Map(); // key -> { start, count }
    this.sweeper = setInterval(() => this.sweep(), windowMs);
    this.sweeper.unref?.();
  }

  /** @returns {boolean} true if the request is allowed */
  take(key) {
    if (!this.limit) return true;
    const t = this.now();
    let entry = this.hits.get(key);
    if (!entry || t - entry.start >= this.windowMs) {
      entry = { start: t, count: 0 };
      this.hits.set(key, entry);
    }
    entry.count += 1;
    return entry.count <= this.limit;
  }

  sweep() {
    const t = this.now();
    for (const [key, entry] of this.hits) {
      if (t - entry.start >= this.windowMs) this.hits.delete(key);
    }
  }

  close() {
    clearInterval(this.sweeper);
  }
}
