/**
 * Excel utility helpers for common operations.
 */

/**
 * Write a 2D array to a range starting at a cell address.
 */
export async function writeArrayToRange(
  sheetName: string,
  startAddress: string,
  data: unknown[][],
): Promise<void> {
  const firstRow = data[0];
  // An empty block is a caller error, not a range to resize into: `getResizedRange`
  // with a negative width writes over cells the caller never named.
  if (!firstRow) throw new Error('writeArrayToRange needs at least one row of data');

  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(sheetName);
    const startRange = sheet.getRange(startAddress);
    const targetRange = startRange.getResizedRange(data.length - 1, firstRow.length - 1);
    targetRange.values = data;
    await context.sync();
  });
}

/**
 * Read values from a named range or address.
 */
export async function readRange(address: string): Promise<unknown[][]> {
  let values: unknown[][] = [];
  await Excel.run(async (context) => {
    const range = context.workbook.worksheets.getActiveWorksheet().getRange(address);
    range.load('values');
    await context.sync();
    values = range.values;
  });
  return values;
}

/**
 * Write large datasets in chunks to avoid 5MB payload limit.
 */
export async function writeChunked(
  sheetName: string,
  startRow: number,
  startCol: number,
  data: unknown[][],
  chunkSize = 5000,
): Promise<void> {
  await Excel.run(async (context) => {
    const app = context.workbook.application;
    app.suspendApiCalculationUntilNextSync();
    app.suspendScreenUpdatingUntilNextSync();

    const sheet = context.workbook.worksheets.getItem(sheetName);
    const cols = data[0]?.length ?? 0;

    for (let i = 0; i < data.length; i += chunkSize) {
      const chunk = data.slice(i, i + chunkSize);
      const range = sheet.getRangeByIndexes(startRow + i, startCol, chunk.length, cols);
      range.values = chunk;
      await context.sync();
    }
  });
}

/**
 * Clear a range and optionally remove formatting.
 */
export async function clearRange(address: string, clearFormat = false): Promise<void> {
  await Excel.run(async (context) => {
    const range = context.workbook.worksheets.getActiveWorksheet().getRange(address);
    if (clearFormat) {
      range.clear(Excel.ClearApplyTo.all);
    } else {
      range.clear(Excel.ClearApplyTo.contents);
    }
    await context.sync();
  });
}
