/**
 * Public barrel for the domain/application logic layer.
 *
 * `packages/addin` (both the task pane and the custom functions runtime) imports everything it
 * needs from `@eywaria-tpl-excel/core` — this file — instead of reaching into internal
 * file paths across the package boundary.
 */
export * from './shared';
export * from './utils';
export type {
  ExcelAddinCoreAPI,
  ExcelAddinRuntime,
  ExcelAddinRuntimeSnapshot,
} from './ExcelAddinCoreAPI';
export { ExcelAddinCoreService, excelAddinCoreAPI } from './ExcelAddinCoreService';
