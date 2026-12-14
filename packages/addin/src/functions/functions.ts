/**
 * Custom Functions for Excel Add-in Template.
 *
 * All functions use the @customfunction JSDoc tag for registration.
 * Shared Runtime allows access to appState from @eywaria-tpl-excel/core.
 */
import { getCached, setCached } from '@eywaria-tpl-excel/core';

/**
 * Adds two numbers.
 * @customfunction ADD
 * @param {number} a First number
 * @param {number} b Second number
 * @returns {number} Sum of the two numbers
 */
export function add(a: number, b: number): number {
  return a + b;
}

/**
 * Multiplies two numbers.
 * @customfunction MULTIPLY
 * @param {number} a First number
 * @param {number} b Second number
 * @returns {number} Product of the two numbers
 */
export function multiply(a: number, b: number): number {
  return a * b;
}

/**
 * Returns a greeting message.
 * @customfunction GREET
 * @param {string} name The name to greet
 * @returns {string} Greeting message
 */
export function greet(name: string): string {
  return `Hello, ${name}!`;
}

/**
 * Gets current timestamp (volatile — recalculates on every sheet recalc).
 * @customfunction TIMESTAMP
 * @volatile
 * @returns {number} Current Unix timestamp in milliseconds
 */
export function timestamp(): number {
  return Date.now();
}

/**
 * Streams a clock value that updates every second.
 * @customfunction CLOCK
 * @streaming
 * @param {CustomFunctions.StreamingInvocation<string>} handler Streaming handler
 */
export function clock(handler: CustomFunctions.StreamingInvocation<string>): void {
  const update = () => {
    handler.setResult(new Date().toLocaleTimeString());
  };

  update();
  const interval = setInterval(update, 1000);
  handler.onCanceled = () => clearInterval(interval);
}

/**
 * Fetches data with caching (demonstrates shared state with task pane).
 * @customfunction CACHED_LOOKUP
 * @param {string} key The lookup key
 * @returns {string} The cached or fetched value
 */
export async function cachedLookup(key: string): Promise<string> {
  const cached = getCached<string>(key);
  if (cached !== undefined) {
    return cached;
  }

  // Simulate API call — replace with real fetch in production
  const value = `Value for "${key}" at ${new Date().toLocaleTimeString()}`;
  setCached(key, value, 30000); // Cache for 30 seconds
  return value;
}

// ============================================================
// BATCHING PATTERN (uncomment and customize for production use)
// ============================================================

// let batch: Array<{ args: string[]; resolve: (v: string) => void; reject: (e: Error) => void }> = [];
// let batchScheduled = false;
//
// /**
//  * Batch lookup — groups multiple cell calls into single API request.
//  * @customfunction BATCH_LOOKUP
//  * @param {string} id The ID to look up
//  * @returns {string} The looked-up value
//  */
// export function batchLookup(id: string): Promise<string> {
//   return new Promise((resolve, reject) => {
//     batch.push({ args: [id], resolve, reject });
//     if (!batchScheduled) {
//       batchScheduled = true;
//       setTimeout(executeBatch, 100);
//     }
//   });
// }
//
// async function executeBatch(): Promise<void> {
//   const current = batch.splice(0);
//   batchScheduled = false;
//   const ids = current.map(item => item.args[0]);
//   try {
//     const results = await apiRequest<string[]>("/batch-lookup", {
//       method: "POST",
//       body: { ids },
//     });
//     current.forEach((item, idx) => item.resolve(results[idx]));
//   } catch (e) {
//     current.forEach(item => item.reject(e as Error));
//   }
// }
