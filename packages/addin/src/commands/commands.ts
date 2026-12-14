/**
 * Ribbon command handlers.
 * These run when users click ribbon buttons configured as "ExecuteFunction" actions.
 */

Office.onReady(() => {
  // Commands are ready
});

/**
 * Example command: writes the current timestamp into the active cell.
 * @param event The event object from Office
 */
function insertTimestamp(event: Office.AddinCommands.Event): void {
  Excel.run(async (context) => {
    const cell = context.workbook.getActiveCell();
    cell.values = [[new Date().toLocaleString()]];
    cell.format.autofitColumns();
    await context.sync();
  })
    .catch((error) => {
      console.error('insertTimestamp failed:', error);
    })
    .finally(() => {
      event.completed();
    });
}

// Register command handlers globally
(globalThis as unknown as Record<string, unknown>).insertTimestamp = insertTimestamp;
