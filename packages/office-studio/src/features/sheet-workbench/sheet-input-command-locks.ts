import { watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { SHEET_INSERT_FUNCTION_OPERATION } from '../../api/sheet-function-commands.ts'
import { SHEET_CLEAR_COMMANDS, SHEET_CLEAR_COMMAND_ALIASES } from './sheet-clear-command.ts'
import { FORMAT_SHEET_CELL_INPUT_OPERATION } from './sheet-cell-inline-format-command.ts'
import { SHEET_FONT_FORMAT_COMMAND_IDS, SHEET_FONT_FORMAT_COMMANDS, SHEET_FONT_FORMAT_ALIASES } from './sheet-font-format-command.ts'

type SheetInputMode = 'empty' | 'text' | 'formula'
interface SheetInputLockState {
  studio?: OfficeStudio
  unitId?: string
  input?: SheetInputMode
  composing: boolean
}

const clearCommands = [SHEET_CLEAR_COMMANDS.content, SHEET_CLEAR_COMMANDS.format, SHEET_CLEAR_COMMANDS.comments, SHEET_CLEAR_COMMANDS.range,
  SHEET_CLEAR_COMMAND_ALIASES.content, SHEET_CLEAR_COMMAND_ALIASES.format]
const fillCommands: readonly string[] = [SHEET_FONT_FORMAT_COMMANDS.background, SHEET_FONT_FORMAT_COMMANDS.resetBackground, SHEET_FONT_FORMAT_ALIASES.background]
const textStyleCommands = [...SHEET_FONT_FORMAT_COMMAND_IDS.filter(id => !fillCommands.includes(id)), FORMAT_SHEET_CELL_INPUT_OPERATION]
const functionCommands = [SHEET_INSERT_FUNCTION_OPERATION, 'sheet.operation.open-function', 'sheet.operation.start-formula']

/** Mirrors editCell, editText and editFormula in the fixed ONLYOFFICE Toolbar.onEditCell. */
export function bindSheetInputCommandLocks(state: () => SheetInputLockState) {
  const observe = (commands: readonly string[], reason: { id: string; message: string }, when: (state: SheetInputLockState) => boolean) =>
    watch([() => state().studio, () => state().unitId, () => when(state())], ([studio, unitId, active], _, onCleanup) => {
      if (!active || !studio || studio.isDisposed || !unitId) return
      const lease = studio.acquireCommandLock(commands, reason, { unitId })
      onCleanup(() => lease.dispose())
    }, { immediate: true, flush: 'sync' })
  const stops = [
    observe(clearCommands, { id: 'sheet-cell-edit', message: '请先完成单元格编辑' }, state => state.input !== undefined),
    observe(textStyleCommands, { id: 'sheet-formula-edit', message: '公式输入期间不能设置文字样式' }, state => state.input === 'formula'),
    observe(functionCommands, { id: 'sheet-text-edit', message: '文字输入期间不能插入函数' }, state => state.input === 'text'),
    observe([...textStyleCommands, ...functionCommands], { id: 'sheet-input-composition', message: '请先完成输入法组合输入' }, state => state.composing),
  ]
  return { dispose() { for (const stop of stops) stop() } }
}
