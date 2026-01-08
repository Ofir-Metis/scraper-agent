/**
 * Retry Utility Module
 * Implements exponential backoff with jitter and circuit breaker pattern
 * Following Node.js best practices for resilient applications
 */

import CircuitBreaker from 'opossum';

/**
 * Default configuration for retry logic
 */
const DEFAULT_RETRY_CONFIG = {
    maxRetries: 3,
    baseDelayMs: 1000,
    maxDelayMs: 30000,
    jitterFactor: 0.3, // 30% random jitter
    timeoutMs: 60000   // 60 second timeout per operation
};

/**
 * Default configuration for circuit breaker
 */
const DEFAULT_CIRCUIT_CONFIG = {
    timeout: 60000,           // 60 seconds before timing out
    errorThresholdPercentage: 50,  // Open circuit after 50% failures
    resetTimeout: 30000,      // Try again after 30 seconds
    volumeThreshold: 3        // Minimum requests before circuit can trip
};

/**
 * Calculate delay with exponential backoff and jitter
 * @param {number} attempt - Current attempt number (0-indexed)
 * @param {object} config - Retry configuration
 * @returns {number} Delay in milliseconds
 */
export function calculateBackoffDelay(attempt, config = DEFAULT_RETRY_CONFIG) {
    // Exponential backoff: baseDelay * 2^attempt
    const exponentialDelay = config.baseDelayMs * Math.pow(2, attempt);

    // Cap at maximum delay
    const cappedDelay = Math.min(exponentialDelay, config.maxDelayMs);

    // Add jitter: random value between -jitter% and +jitter% of the delay
    const jitter = cappedDelay * config.jitterFactor * (Math.random() * 2 - 1);

    return Math.max(0, Math.round(cappedDelay + jitter));
}

/**
 * Sleep for specified milliseconds
 * @param {number} ms - Milliseconds to sleep
 * @returns {Promise<void>}
 */
export function sleep(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
}

/**
 * Execute a function with retry logic and exponential backoff
 * @param {Function} fn - Async function to execute
 * @param {object} options - Retry options
 * @returns {Promise<any>} Result of the function
 */
export async function withRetry(fn, options = {}) {
    const config = { ...DEFAULT_RETRY_CONFIG, ...options };
    let lastError;

    for (let attempt = 0; attempt <= config.maxRetries; attempt++) {
        try {
            // Wrap with timeout
            const result = await Promise.race([
                fn(),
                new Promise((_, reject) =>
                    setTimeout(() => reject(new Error('Operation timed out')), config.timeoutMs)
                )
            ]);
            return result;
        } catch (error) {
            lastError = error;

            // Don't retry on non-transient errors
            if (isNonTransientError(error)) {
                throw error;
            }

            // If we have more retries, wait and try again
            if (attempt < config.maxRetries) {
                const delay = calculateBackoffDelay(attempt, config);
                console.log(`[Retry] Attempt ${attempt + 1} failed, retrying in ${delay}ms...`);
                await sleep(delay);
            }
        }
    }

    throw new Error(`All ${config.maxRetries + 1} attempts failed. Last error: ${lastError.message}`);
}

/**
 * Check if error is non-transient (should not be retried)
 * @param {Error} error - The error to check
 * @returns {boolean}
 */
function isNonTransientError(error) {
    const nonTransientPatterns = [
        'Invalid parameter',
        'Invalid URL',
        'not found',
        'permission denied',
        'unauthorized',
        'forbidden',
        '400',
        '401',
        '403',
        '404'
    ];

    const message = error.message?.toLowerCase() || '';
    return nonTransientPatterns.some(pattern =>
        message.includes(pattern.toLowerCase())
    );
}

/**
 * Create a circuit breaker for an async function
 * @param {Function} fn - Async function to wrap
 * @param {object} options - Circuit breaker options
 * @returns {CircuitBreaker} Circuit breaker instance
 */
export function createCircuitBreaker(fn, options = {}) {
    const config = { ...DEFAULT_CIRCUIT_CONFIG, ...options };

    const breaker = new CircuitBreaker(fn, config);

    // Log circuit state changes
    breaker.on('open', () => {
        console.log('[CircuitBreaker] Circuit OPENED - too many failures, requests will fail fast');
    });

    breaker.on('halfOpen', () => {
        console.log('[CircuitBreaker] Circuit HALF-OPEN - testing if service recovered');
    });

    breaker.on('close', () => {
        console.log('[CircuitBreaker] Circuit CLOSED - service recovered, normal operation');
    });

    breaker.on('timeout', () => {
        console.log('[CircuitBreaker] Operation timed out');
    });

    breaker.on('reject', () => {
        console.log('[CircuitBreaker] Request rejected - circuit is open');
    });

    breaker.on('fallback', (result) => {
        console.log('[CircuitBreaker] Fallback executed');
    });

    return breaker;
}

/**
 * Execute a function with both circuit breaker and retry logic
 * @param {CircuitBreaker} breaker - Circuit breaker instance
 * @param {any[]} args - Arguments to pass to the function
 * @param {object} retryOptions - Retry options
 * @returns {Promise<any>}
 */
export async function executeWithCircuitBreaker(breaker, args = [], retryOptions = {}) {
    const config = { ...DEFAULT_RETRY_CONFIG, ...retryOptions };

    // If circuit is open, check for fallback
    if (breaker.opened) {
        if (breaker.options.fallback) {
            return breaker.fallback(...args);
        }
        throw new Error('Circuit breaker is open and no fallback is configured');
    }

    return withRetry(
        () => breaker.fire(...args),
        config
    );
}

/**
 * Create a timeout wrapper for any async function
 * @param {Function} fn - Async function to wrap
 * @param {number} timeoutMs - Timeout in milliseconds
 * @returns {Function} Wrapped function with timeout
 */
export function withTimeout(fn, timeoutMs = DEFAULT_RETRY_CONFIG.timeoutMs) {
    return async (...args) => {
        return Promise.race([
            fn(...args),
            new Promise((_, reject) =>
                setTimeout(() => reject(new Error(`Operation timed out after ${timeoutMs}ms`)), timeoutMs)
            )
        ]);
    };
}

/**
 * Graceful degradation helper - returns fallback value on error
 * @param {Function} fn - Async function to execute
 * @param {any} fallbackValue - Value to return on error
 * @param {Function} onError - Optional error callback
 * @returns {Promise<any>}
 */
export async function gracefulDegradation(fn, fallbackValue, onError = null) {
    try {
        return await fn();
    } catch (error) {
        if (onError) {
            onError(error);
        }
        console.log(`[GracefulDegradation] Returning fallback due to: ${error.message}`);
        return fallbackValue;
    }
}

export default {
    withRetry,
    withTimeout,
    createCircuitBreaker,
    executeWithCircuitBreaker,
    calculateBackoffDelay,
    gracefulDegradation,
    sleep
};
