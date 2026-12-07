import { readChartSheet } from '../features/charts/chart-sheet-model.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import type { CellRange } from '../domain/model.ts'
import { createComputeDeadline } from '../compute/deadline.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sheetTextToColumnsCommandInput } from './sheet-text-to-columns-commands.ts'
import { normalizeSheetCommandRange } from '../features/sheet-workbench/sheet-range-command.ts'
import { applySheetTextToColumns, type SheetTextToColumnsOptions } from '../features/sheet-workbench/sheet-text-to-columns.ts'
import type { SheetTextToColumnsAsyncOptions } from '../features/sheet-workbench/sheet-text-to-columns-async.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { planSheetTextImport, sheetTextImportPreview, SHEET_TEXT_IMPORT_MAX_BYTES,
  type SheetTextImportResult } from '../features/sheet-workbench/sheet-text-import.ts'
import { openSheetTextImportEditor, disposeSheetTextImportEditors } from './sheet-text-import-editors.ts'

export const SHEET_TEXT_IMPORT_COMMANDS = { open: 'sheet.operation.open-text-import', preview: 'sheet.operation.preview-text-import', apply: 'sheet.command.import-text' } as const
export interface SheetTextImportInput extends SheetTextToColumnsOptions {
  unitId: string; sheetId: string; range: CellRange; text?: string; expectedRevision?: number; allowOverwrite?: boolean
}
const runtimes = new WeakMap<object, SheetTextToColumnsAsyncOptions>()
export function bindSheetTextImportRuntime<T extends object>(input: T, runtime: SheetTextToColumnsAsyncOptions): T { runtimes.set(input, runtime); return input }
export class SheetTextImportOverwriteError extends Error {
  readonly code = 'SHEET_TEXT_IMPORT_OVERWRITE'
  readonly count: number
  constructor(count: number) { super(`导入将覆盖 ${count} 个非空单元格，请确认后继续。`);
    this.count = count
     this.name = 'SheetTextImportOverwriteError' }
}
export function sheetTextImportParamsSignature(raw: unknown): string {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length) throw new TypeError('文本导入参数必须是普通对象。')
  const fields: Record<string, unknown> = Object.create(null)
  for (const [key, property] of Object.entries(Object.getOwnPropertyDescriptors(raw))) {
    if (!property.enumerable || !('value' in property)) throw new TypeError('文本导入参数不能包含访问器。')
    if (key !== 'text') fields[key] = property.value
  }
  // Revalidate nested descriptors too, without walking or serializing the large
  // immutable source string at every cooperative yield.
  sheetTextToColumnsCommandInput(fields)
  return workbookCommandParamsSignature(fields)
}
export function sheetTextImportCommandInput(raw: unknown): SheetTextImportInput {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length) throw new TypeError('文本导入参数必须是普通对象。')
  const fields: Record<string, unknown> = Object.create(null)
  for (const [key, property] of Object.entries(Object.getOwnPropertyDescriptors(raw))) {
    if (!property.enumerable || !('value' in property)) throw new TypeError('文本导入参数不能包含访问器。')
    fields[key] = property.value
  }
  const text = fields.text; delete fields.text
  if (text !== undefined && (typeof text !== 'string' || text.length * 2 > SHEET_TEXT_IMPORT_MAX_BYTES)) throw new TypeError('导入文本必须在 64 MiB 以内。')
  const input = sheetTextToColumnsCommandInput(fields)
  if (!input.unitId || !input.sheetId || !input.range) throw new TypeError('文本导入需要工作簿、工作表和目标单元格。')
  const range = normalizeSheetCommandRange(input.range)
  if (range.startRow !== range.endRow || range.startCol !== range.endCol) throw new RangeError('请选择一个导入起始单元格。')
  return { ...input, unitId: input.unitId, sheetId: input.sheetId, range, text: text as string | undefined }
}
export function registerSheetTextImportCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const prepare = (raw: unknown) => {
    const input = sheetTextImportCommandInput(raw), signature = sheetTextImportParamsSignature(raw), guard = workbookCommandGuard(raw)
    guard?.()
    const query = sheetDataQuery(api, input.unitId, input.sheetId), revision = api.getWorkbookRevision(input.unitId)
    const userId = api.currentUserId, generation = api.editor.history.captureSavepoint(input.unitId).generation
    const runtime = runtimes.get(raw as object), deadline = createComputeDeadline(runtime?.timeoutMs)
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision) throw new Error('工作簿已更改，请重新导入文本。')
    const assertAllowed = (ranges: readonly CellRange[] = [input.range]) => {
      deadline.check(); runtime?.signal?.throwIfAborted(); guard?.(); query.access.assertCurrent?.()
      if (sheetTextImportParamsSignature(raw) !== signature || Object.getOwnPropertyDescriptor(raw, 'text')?.value !== input.text) throw new Error('文本导入参数已更改。')
      if (readChartSheet(query.sheet)) throw new Error('图表工作表不能导入单元格数据。')
      api.assertCanEditWorksheet(input.unitId, input.sheetId)
      for (const range of ranges) { api.assertCanViewRange(input.unitId, input.sheetId, range); api.assertCanEditRange(input.unitId, input.sheetId, range) }
      query.access.assertCurrent?.(); guard?.(); deadline.check()
    }
    assertAllowed()
    return { input, query, revision, userId, generation, runtime, deadline, assertAllowed }
  }
  const run = async (raw: unknown, commit: boolean) => {
    const prepared = prepare(raw), { input, query, revision, userId, generation, runtime, deadline, assertAllowed } = prepared
    if (input.text === undefined) throw new TypeError('请选择文本文件或输入文本数据。')
    const plan = await planSheetTextImport(query.sheet, input.range, input.text, input, { ...runtime, client, deadline,
      unitId: input.unitId, revision, access: { ...query.access, assertCurrent: () => assertAllowed() } })
    assertAllowed(plan.affected)
    const preview = await sheetTextImportPreview(query.sheet, plan, () => assertAllowed(plan.affected))
    assertAllowed(plan.affected)
    if (!commit) return preview
    if (preview.overwriteCount && !input.allowOverwrite) throw new SheetTextImportOverwriteError(preview.overwriteCount)
    const changed = !!plan.destination && api.commitWorkbook(input.unitId, '导入文本数据', candidate => {
      assertAllowed(plan.affected)
      const sheet = candidate.sheets.find(value => value.id === input.sheetId)
      if (!sheet) throw new Error('导入目标工作表已关闭。')
      applySheetTextToColumns(sheet, plan, userId, Math.min(16_000_000, Math.floor(client.memoryBudgetBytes / 256)), candidate)
      sheet.rowCount = Math.max(sheet.rowCount ?? 0, plan.destination!.endRow + 1)
      assertSheetRangeChangedValuesValid(query.sheet, candidate, input.sheetId, { userId, region: api.regionalSettings.region.value })
    }, { preserveStyleInheritance: true, expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent: () => assertAllowed(plan.affected) })
    const published = api.getWorkbookModel(input.unitId)
    if (changed) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId: input.sheetId,
      ranges: plan.affected.map(range => ({ unitId: input.unitId, sheetId: input.sheetId, startRow: range.startRow, endRow: range.endRow,
        startColumn: range.startCol, endColumn: range.endCol })) }), () => api.currentUserId === userId
        && api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision + 1)
    return { changed, range: preview.range, rowCount: preview.rowCount, columnCount: preview.columnCount } satisfies SheetTextImportResult
  }
  const registrations = [
    api.registerCommand<unknown, Awaited<ReturnType<typeof run>>>(SHEET_TEXT_IMPORT_COMMANDS.preview, raw => run(raw, false), { asynchronous: true }),
    api.registerCommand<unknown, Awaited<ReturnType<typeof run>>>(SHEET_TEXT_IMPORT_COMMANDS.apply, raw => run(raw, true), { asynchronous: true }),
    api.registerCommand<unknown, boolean>(SHEET_TEXT_IMPORT_COMMANDS.open, raw => {
      const { input, revision } = prepare(raw)
      return openSheetTextImportEditor(api, input.unitId, { ...input, expectedRevision: revision })
    }),
  ]
  return { dispose: () => { for (const registration of registrations) registration.dispose(); disposeSheetTextImportEditors(api) } }
}
