import { describe, it, expect, beforeEach } from 'vitest';
import { appState, getCached, setCached, clearCache } from '@eywaria-tpl-excel/core';

describe('Shared State', () => {
  beforeEach(() => {
    clearCache();
    appState.apiBaseUrl = '';
    appState.apiKey = '';
    appState.initialized = false;
  });

  describe('getCached / setCached', () => {
    it('should return undefined for missing key', () => {
      expect(getCached('nonexistent')).toBeUndefined();
    });

    it('should return cached value within TTL', () => {
      setCached('key1', 'value1', 5000);
      expect(getCached('key1')).toBe('value1');
    });

    it('should return undefined for expired entry', () => {
      setCached('key2', 'value2', -1); // Already expired
      expect(getCached('key2')).toBeUndefined();
    });
  });

  describe('clearCache', () => {
    it('should clear all entries', () => {
      setCached('a', 1, 5000);
      setCached('b', 2, 5000);
      clearCache();
      expect(getCached('a')).toBeUndefined();
      expect(getCached('b')).toBeUndefined();
    });
  });
});
