import { beforeEach, describe, expect, it } from 'vitest';
import { ExcelAddinCoreService, appState, clearCache } from '@eywaria-tpl-excel/core';

describe('ExcelAddinCoreService', () => {
  beforeEach(() => {
    clearCache();
    appState.apiBaseUrl = '';
    appState.apiKey = '';
    appState.initialized = false;
  });

  it('should answer ping so a connected server can prove the add-in is alive', () => {
    expect(new ExcelAddinCoreService().ping()).toBe('pong');
  });

  it('should apply only the configuration fields it was given', () => {
    const core = new ExcelAddinCoreService();

    core.configure({ apiBaseUrl: 'https://example.test' });

    expect(appState.apiBaseUrl).toBe('https://example.test');
    expect(appState.apiKey).toBe('');
    expect(appState.initialized).toBe(true);
  });

  it('should never expose the API key in a snapshot that crosses a process boundary', () => {
    const core = new ExcelAddinCoreService();
    core.configure({ apiBaseUrl: 'https://example.test', apiKey: 'super-secret' });

    const snapshot = core.getRuntimeSnapshot();

    expect(JSON.stringify(snapshot)).not.toContain('super-secret');
    expect(snapshot.isConfigured).toBe(true);
    expect(snapshot.apiBaseUrl).toBe('https://example.test');
  });

  it('should report the host, the naming context, and the live cache size', () => {
    const core = new ExcelAddinCoreService();
    core.setHost('Excel');
    core.setRuntime('functions');
    core.setCached('a', 1, 5000);

    expect(core.getRuntimeSnapshot()).toMatchObject({
      host: 'Excel',
      runtime: 'functions',
      cachedEntries: 1,
    });
  });
});
