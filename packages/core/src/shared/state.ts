/**
 * Shared application state — accessible from both task pane and custom functions
 * because this project uses Shared Runtime.
 */

export interface AppState {
  /** API configuration */
  apiBaseUrl: string;
  apiKey: string;

  /** Runtime cache for custom function results */
  cache: Map<string, { value: unknown; expiry: number }>;

  /** Whether the add-in has been initialized */
  initialized: boolean;
}

export const appState: AppState = {
  apiBaseUrl: '',
  apiKey: '',
  cache: new Map(),
  initialized: false,
};

/**
 * Get cached value if not expired.
 */
export function getCached<T>(key: string): T | undefined {
  const entry = appState.cache.get(key);
  if (!entry) return undefined;
  if (Date.now() > entry.expiry) {
    appState.cache.delete(key);
    return undefined;
  }
  return entry.value as T;
}

/**
 * Set cached value with TTL in milliseconds.
 */
export function setCached(key: string, value: unknown, ttlMs: number): void {
  appState.cache.set(key, { value, expiry: Date.now() + ttlMs });
}

/**
 * Clear all cached entries.
 */
export function clearCache(): void {
  appState.cache.clear();
}
