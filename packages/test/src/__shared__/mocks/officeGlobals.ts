/**
 * Test setup — mock Office.js globals for unit testing.
 */

// Mock Office namespace
(globalThis as unknown as Record<string, unknown>).Office = {
  onReady: (callback: (info: { host: string; platform: string }) => unknown) =>
    callback({ host: 'Excel', platform: 'PC' }),
  HostType: { Excel: 'Excel' },
  context: {
    requirements: {
      isSetSupported: () => true,
    },
  },
};

// Mock Excel namespace
(globalThis as unknown as Record<string, unknown>).Excel = {
  run: async (callback: (context: unknown) => unknown) => {
    const mockContext = {
      workbook: {
        worksheets: {
          getActiveWorksheet: () => ({
            getRange: () => createMockRange(),
            tables: { add: () => ({ name: '', getRange: () => createMockRange() }) },
          }),
        },
        getSelectedRange: () => createMockRange(),
        application: {
          suspendApiCalculationUntilNextSync: () => {},
          suspendScreenUpdatingUntilNextSync: () => {},
        },
      },
      sync: async () => {},
    };
    await callback(mockContext);
  },
  ClearApplyTo: { all: 'all', contents: 'contents' },
};

function createMockRange() {
  return {
    values: [['']],
    address: 'A1',
    format: {
      fill: { color: '' },
      font: { bold: false, size: 12 },
      autofitColumns: () => {},
    },
    load: () => {},
    clear: () => {},
    getResizedRange: () => createMockRange(),
  };
}

// Mock CustomFunctions namespace
(globalThis as unknown as Record<string, unknown>).CustomFunctions = {
  StreamingInvocation: class {},
};
