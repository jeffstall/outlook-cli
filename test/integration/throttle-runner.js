/**
 * E3: Throttle-aware test runner for E2E tests.
 *
 * Helper utility that wraps Graph API calls with rate limiting to prevent
 * 429 errors during E2E test runs. Tracks requests per minute and
 * automatically waits when approaching the throttle limit.
 *
 * Usage:
 *   import { ThrottleRunner } from './throttle-runner.js';
 *   const runner = new ThrottleRunner({ maxPerMinute: 60 });
 *   const result = await runner.execute(() => client.get('/me/messages'));
 *   runner.report();
 */

/**
 * Tracks requests and enforces rate limiting with exponential backoff.
 */
export class ThrottleRunner {
  /**
   * @param {object} options
   * @param {number} [options.maxPerMinute=60] - Maximum requests per minute before throttling
   * @param {number} [options.backoffBaseMs=1000] - Base delay for exponential backoff (ms)
   * @param {number} [options.backoffMaxMs=60000] - Maximum backoff delay (ms)
   * @param {number} [options.throttleBuffer=0.8] - Start throttling at this fraction of maxPerMinute
   */
  constructor(options = {}) {
    this.maxPerMinute = options.maxPerMinute ?? 60;
    this.backoffBaseMs = options.backoffBaseMs ?? 1000;
    this.backoffMaxMs = options.backoffMaxMs ?? 60_000;
    this.throttleBuffer = options.throttleBuffer ?? 0.8;

    this._requestTimes = [];
    this._totalRequests = 0;
    this._throttleWaits = 0;
    this._retries = 0;
    this._errors = [];
    this._startTime = Date.now();
  }

  /**
   * Get the number of requests made in the last 60 seconds.
   */
  get requestsInLastMinute() {
    const oneMinuteAgo = Date.now() - 60_000;
    this._requestTimes = this._requestTimes.filter(t => t > oneMinuteAgo);
    return this._requestTimes.length;
  }

  /**
   * Wait if we're approaching the throttle limit.
   * Called automatically before each execute().
   */
  async waitIfNeeded() {
    const threshold = Math.floor(this.maxPerMinute * this.throttleBuffer);

    if (this.requestsInLastMinute >= threshold) {
      // Calculate how long to wait for the oldest request to expire from the window
      const oldestInWindow = this._requestTimes[0];
      const waitMs = Math.max(0, oldestInWindow + 60_000 - Date.now()) + 100; // +100ms buffer

      if (waitMs > 0) {
        this._throttleWaits++;
        await sleep(waitMs);
      }
    }
  }

  /**
   * Execute a Graph API call with rate limiting and retry on 429.
   *
   * @param {function} fn - Async function that makes the Graph API call
   * @param {object} [options]
   * @param {number} [options.maxRetries=3] - Maximum retries on 429
   * @returns {Promise<*>} Result of fn()
   */
  async execute(fn, options = {}) {
    const maxRetries = options.maxRetries ?? 3;

    await this.waitIfNeeded();

    for (let attempt = 0; attempt <= maxRetries; attempt++) {
      try {
        this._requestTimes.push(Date.now());
        this._totalRequests++;

        const result = await fn();
        return result;
      } catch (err) {
        if (isThrottleError(err) && attempt < maxRetries) {
          this._retries++;
          const retryAfter = getRetryAfterMs(err);
          const backoff = Math.min(
            this.backoffBaseMs * Math.pow(2, attempt),
            this.backoffMaxMs
          );
          const waitMs = Math.max(retryAfter, backoff);

          await sleep(waitMs);
          continue;
        }

        this._errors.push({
          timestamp: new Date().toISOString(),
          attempt,
          error: err.message,
          statusCode: err.statusCode,
        });
        throw err;
      }
    }
  }

  /**
   * Report throttle runner statistics.
   * @returns {object} Statistics about the run
   */
  report() {
    const elapsedMs = Date.now() - this._startTime;
    const elapsedMinutes = elapsedMs / 60_000;

    return {
      totalRequests: this._totalRequests,
      throttleWaits: this._throttleWaits,
      retries: this._retries,
      errors: this._errors.length,
      elapsedMs,
      requestsPerMinute: elapsedMinutes > 0 ? this._totalRequests / elapsedMinutes : 0,
      errorDetails: this._errors,
    };
  }

  /**
   * Reset statistics (useful between test suites).
   */
  reset() {
    this._requestTimes = [];
    this._totalRequests = 0;
    this._throttleWaits = 0;
    this._retries = 0;
    this._errors = [];
    this._startTime = Date.now();
  }
}

/**
 * Check if an error is a 429 throttle response.
 */
function isThrottleError(err) {
  if (err.statusCode === 429) return true;
  if (err.code === 'GRAPH_THROTTLED' || err.code === 'THROTTLED') return true;
  return false;
}

/**
 * Extract Retry-After delay from error (in milliseconds).
 */
function getRetryAfterMs(err) {
  if (err.retryAfterSeconds) return err.retryAfterSeconds * 1000;
  // Default to 5 seconds if no Retry-After header
  return 5000;
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}
