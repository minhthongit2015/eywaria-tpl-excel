/** Which Office runtime the snapshot was taken in. */
export type ExcelAddinRuntime = 'taskpane' | 'functions' | 'commands';

/**
 * What the add-in reports about itself when the Eywaria server asks.
 *
 * Deliberately without the API key. The snapshot crosses a process boundary, and
 * a credential that leaves this runtime to satisfy a status read is a credential
 * leak — `isConfigured` answers the only question a caller actually has.
 */
export interface ExcelAddinRuntimeSnapshot {
  host: string;
  runtime: ExcelAddinRuntime;
  apiBaseUrl: string;
  isConfigured: boolean;
  cachedEntries: number;
}

/**
 * Every renderer-independent capability this add-in owns, as one contract.
 *
 * The task pane, the custom functions runtime, and the Eywaria server all reach
 * product behaviour through the exported instance of this interface. Office's
 * Shared Runtime is what makes that one object rather than three.
 */
export interface ExcelAddinCoreAPI {
  /** @eywariaEffect read */
  ping(): string;
  configure(options: { apiBaseUrl?: string; apiKey?: string }): void;
  setRuntime(runtime: ExcelAddinRuntime): void;
  setHost(host: string): void;
  getCached<T>(key: string): T | undefined;
  setCached(key: string, value: unknown, ttlMs: number): void;
  clearCache(): void;
  /** @eywariaEffect read */
  getRuntimeSnapshot(): ExcelAddinRuntimeSnapshot;
}
