import { SheetPasteModes, isSheetPasteMode } from '../../domain/sheet-clipboard-modes.ts'
import type { SheetPasteMode } from './sheet-paste.ts'

export const SHEET_CLIPBOARD_COMMANDS = Object.freeze({
  copy: 'sheet.command.copy', cut: 'sheet.command.cut', paste: 'sheet.command.paste',
  copyFormulas: 'sheet.command.copy-formulas', values: 'sheet.command.paste-values',
  formulas: 'sheet.command.paste-formulas', formats: 'sheet.command.paste-formats',
  columnWidths: 'sheet.command.paste-column-widths', exceptBorders: 'sheet.command.paste-except-borders',
  comments: 'sheet.command.paste-comments', link: 'sheet.command.paste-link',
  optionalPaste: 'sheet.command.optional-paste', cancelCopy: 'sheet.operation.cancel-copy',
})

export interface SheetClipboardCommandAction {
  action: 'copy' | 'cut' | 'paste' | 'optional-paste' | 'cancel-copy'
  mode?: SheetPasteMode
  formulaOnly?: boolean
}

const aliases: Readonly<Record<string, SheetClipboardCommandAction>> = {
  [SHEET_CLIPBOARD_COMMANDS.copy]: { action: 'copy' },
  [SHEET_CLIPBOARD_COMMANDS.cut]: { action: 'cut' },
  [SHEET_CLIPBOARD_COMMANDS.paste]: { action: 'paste' },
  [SHEET_CLIPBOARD_COMMANDS.copyFormulas]: { action: 'copy', formulaOnly: true },
  [SHEET_CLIPBOARD_COMMANDS.values]: { action: 'paste', mode: SheetPasteModes.Values },
  [SHEET_CLIPBOARD_COMMANDS.formulas]: { action: 'paste', mode: SheetPasteModes.Formulas },
  [SHEET_CLIPBOARD_COMMANDS.formats]: { action: 'paste', mode: SheetPasteModes.Formats },
  [SHEET_CLIPBOARD_COMMANDS.columnWidths]: { action: 'paste', mode: SheetPasteModes.ColumnWidths },
  [SHEET_CLIPBOARD_COMMANDS.exceptBorders]: { action: 'paste', mode: SheetPasteModes.ExceptBorders },
  [SHEET_CLIPBOARD_COMMANDS.comments]: { action: 'paste', mode: SheetPasteModes.Comments },
  [SHEET_CLIPBOARD_COMMANDS.link]: { action: 'paste', mode: SheetPasteModes.Link },
  [SHEET_CLIPBOARD_COMMANDS.optionalPaste]: { action: 'optional-paste' },
  [SHEET_CLIPBOARD_COMMANDS.cancelCopy]: { action: 'cancel-copy' },
  'sheet.command.copy-formula-only': { action: 'copy', formulaOnly: true },
  'sheet.command.paste-value': { action: 'paste', mode: SheetPasteModes.Values },
  'sheet.command.paste-formula': { action: 'paste', mode: SheetPasteModes.Formulas },
  'sheet.command.paste-format': { action: 'paste', mode: SheetPasteModes.Formats },
  'sheet.command.paste-col-width': { action: 'paste', mode: SheetPasteModes.ColumnWidths },
  'sheet.command.paste-besides-border': { action: 'paste', mode: SheetPasteModes.ExceptBorders },
  'sheet.command.paste-by-short-key': { action: 'paste' },
}
export const SHEET_CLIPBOARD_COMMAND_IDS: readonly string[] = Object.freeze(Object.keys(aliases))

export function resolveSheetClipboardCommand(commandId: string): SheetClipboardCommandAction | undefined {
  const action = Object.hasOwn(aliases, commandId) ? aliases[commandId] : undefined
  return action ? { ...action } : undefined
}

const pasteHooks: Readonly<Record<string, SheetPasteMode>> = {
  'special-paste-comments': SheetPasteModes.Comments,
  'special-paste-link': SheetPasteModes.Link,
  'default-paste': SheetPasteModes.All,
  'special-paste-value': SheetPasteModes.Values,
  'special-paste-formula': SheetPasteModes.Formulas,
  'special-paste-format': SheetPasteModes.Formats,
  'special-paste-col-width': SheetPasteModes.ColumnWidths,
  'special-paste-besides-border': SheetPasteModes.ExceptBorders,
}

export type SheetClipboardPasteType = 'DEFAULT_PASTE' | 'SPECIAL_PASTE_VALUE' | 'SPECIAL_PASTE_FORMAT'
  | 'SPECIAL_PASTE_COL_WIDTH' | 'SPECIAL_PASTE_BESIDES_BORDER' | 'SPECIAL_PASTE_FORMULA' | 'SPECIAL_PASTE_COMMENTS' | 'SPECIAL_PASTE_LINK'

const pasteTypes: Readonly<Record<SheetClipboardPasteType, SheetPasteMode>> = Object.freeze({
  DEFAULT_PASTE: SheetPasteModes.All,
  SPECIAL_PASTE_VALUE: SheetPasteModes.Values,
  SPECIAL_PASTE_FORMAT: SheetPasteModes.Formats,
  SPECIAL_PASTE_COL_WIDTH: SheetPasteModes.ColumnWidths,
  SPECIAL_PASTE_BESIDES_BORDER: SheetPasteModes.ExceptBorders,
  SPECIAL_PASTE_FORMULA: SheetPasteModes.Formulas,
  SPECIAL_PASTE_COMMENTS: SheetPasteModes.Comments,
  SPECIAL_PASTE_LINK: SheetPasteModes.Link,
})

/** Univer's optional command uses the enum key in `type`; ordinary paste uses its hook value in `value`. */
export function sheetClipboardPasteMode(mode?: string, value?: string, commandMode?: SheetPasteMode, type?: string): SheetPasteMode {
  const supplied: SheetPasteMode[] = []
  for (const input of [mode, value]) if (input !== undefined) {
    if (isSheetPasteMode(input)) { supplied.push(input); continue }
    if (!Object.hasOwn(pasteHooks, input)) throw new TypeError('选择性粘贴模式无效或参数不一致。')
    supplied.push(pasteHooks[input]!)
  }
  if (type !== undefined) {
    if (!Object.hasOwn(pasteTypes, type)) throw new TypeError('选择性粘贴模式无效或参数不一致。')
    supplied.push(pasteTypes[type as SheetClipboardPasteType])
  }
  if (commandMode !== undefined) supplied.push(commandMode)
  if (supplied.some(input => input !== supplied[0])) throw new TypeError('选择性粘贴模式无效或参数不一致。')
  return supplied[0] ?? SheetPasteModes.All
}
