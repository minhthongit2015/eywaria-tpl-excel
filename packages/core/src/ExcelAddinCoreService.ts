import { appState, clearCache, getCached, setCached } from './shared/state';
import type {
  ExcelAddinCoreAPI,
  ExcelAddinRuntime,
  ExcelAddinRuntimeSnapshot,
} from './ExcelAddinCoreAPI';

/**
 * The one owner of the add-in's product behaviour.
 *
 * `appState` is the Shared Runtime store both Office contexts see; this class is
 * the contract over it, so the task pane, the custom functions, and the Eywaria
 * server all go through the same methods instead of mutating the object.
 */
export class ExcelAddinCoreService implements ExcelAddinCoreAPI {
  #host = 'unknown';
  #runtime: ExcelAddinRuntime = 'taskpane';

  ping(): string {
    return 'pong';
  }

  configure(options: { apiBaseUrl?: string; apiKey?: string }): void {
    if (options.apiBaseUrl !== undefined) appState.apiBaseUrl = options.apiBaseUrl;
    if (options.apiKey !== undefined) appState.apiKey = options.apiKey;
    appState.initialized = true;
  }

  setRuntime(runtime: ExcelAddinRuntime): void {
    this.#runtime = runtime;
  }

  setHost(host: string): void {
    this.#host = host;
  }

  getCached<T>(key: string): T | undefined {
    return getCached<T>(key);
  }

  setCached(key: string, value: unknown, ttlMs: number): void {
    setCached(key, value, ttlMs);
  }

  clearCache(): void {
    clearCache();
  }

  getRuntimeSnapshot(): ExcelAddinRuntimeSnapshot {
    return {
      host: this.#host,
      runtime: this.#runtime,
      apiBaseUrl: appState.apiBaseUrl,
      // The key itself never leaves this runtime; whether one is set does.
      isConfigured: appState.apiKey !== '',
      cachedEntries: appState.cache.size,
    };
  }
}

/**
 * The one instance every Office context shares. Shared Runtime is what makes a
 * single object correct here — a second one would give the custom functions a
 * different cache from the task pane that populated it.
 */
export const excelAddinCoreAPI: ExcelAddinCoreAPI = new ExcelAddinCoreService();
