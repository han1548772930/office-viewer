/** Events available to an isolated historical/preview Canvas. This does not change document permissions. */
const READ_ONLY_EVENTS = new Set([
  'select-cell', 'extend-selection', 'selection-end', 'select-header', 'extend-header-selection',
  'select-image', 'select-drawing', 'select-slicer', 'copy', 'open-hyperlink', 'copy-hyperlink', 'backend-change',
  'slicer-window', 'slicer-retry', 'chart-hover-leave',
])
const READ_ONLY_COMMANDS = new Set([
  'sheet.command.copy', 'sheet.command.copy-formulas', 'sheet.operation.open-cell-hyperlink',
  'sheet.operation.open-cell-note', 'sheet.operation.open-cell-thread',
])

export function sheetCanvasReadOnlyEventAllowed(event: string, command?: unknown): boolean {
  return READ_ONLY_EVENTS.has(event)
    || event === 'context-command' && typeof command === 'string' && READ_ONLY_COMMANDS.has(command)
}

export function sheetCanvasReadOnlyCommandAllowed(command: string): boolean {
  return READ_ONLY_COMMANDS.has(command)
}
