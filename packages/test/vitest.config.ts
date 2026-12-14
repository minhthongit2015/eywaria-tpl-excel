import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // The Office and Excel globals are stubbed in `src/__shared__/mocks/officeGlobals.ts`;
    // nothing here needs a DOM, because the task pane's screen is not under test.
    environment: 'node',
    include: ['src/**/*.test.ts'],
    setupFiles: ['src/__shared__/mocks/officeGlobals.ts'],
  },
});
