import { describe, expect, it } from 'vitest';
import { eywarianId } from '@eywaria/eywarian-core';
import { excelAddinCoreAPI } from '@eywaria-tpl-excel/core';
import { excelAddinEywarianAPI, excelAddinEywarianDef } from '@eywaria-tpl-excel/eywarian';

describe('excelAddinEywarian definition', () => {
  it('should declare a stable id and a described identity', () => {
    expect(excelAddinEywarianDef.id).toBe(eywarianId('eywaria-tpl-excel'));
    expect(excelAddinEywarianDef.info.name).toBeTruthy();
    expect(excelAddinEywarianDef.info.description).toBeTruthy();
  });

  it('should hand the server the same API object the definition carries', () => {
    expect(excelAddinEywarianDef.api).toBe(excelAddinEywarianAPI);
    expect(excelAddinEywarianAPI.core.ping()).toBe('pong');
  });

  it('should read the same shared-runtime state the task pane writes', () => {
    excelAddinCoreAPI.setCached('shared', 42, 5000);

    expect(excelAddinEywarianAPI.core.getCached('shared')).toBe(42);

    excelAddinCoreAPI.clearCache();
  });
});
