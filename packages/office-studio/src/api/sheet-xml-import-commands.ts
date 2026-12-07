import { readChartSheet } from '../features/charts/chart-sheet-model.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { createBlankSheet, type CellRange } from '../domain/model.ts'
import type { ImportOptions, OfficeParserClient } from '../services/wasmAdapter.ts'
import { createComputeDeadline } from '../compute/deadline.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sheetTextImportCommandInput, SheetTextImportOverwriteError } from './sheet-text-import-commands.ts'
import { planWorksheetInsert } from '../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { validateSheetName } from '../features/sheet-workbench/sheet-workbench.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { applySheetXmlImport, planSheetXmlImport, SHEET_XML_IMPORT_MAX_BYTES, type SheetXmlDateOrder, type SheetXmlImportResult } from '../features/sheet-workbench/sheet-xml-import.ts'
import { openSheetXmlImportEditor, disposeSheetXmlImportEditors } from './sheet-xml-import-editors.ts'

export const SHEET_XML_IMPORT_COMMANDS = { open: 'sheet.operation.open-xml-import', preview: 'sheet.operation.preview-xml-import', apply: 'sheet.command.import-xml' } as const
export interface SheetXmlImportInput { unitId: string; sheetId: string; range: CellRange; text?: string; newWorksheet?: boolean; name?: string;
  dateOrder?: SheetXmlDateOrder; expectedRevision?: number; allowOverwrite?: boolean }
export type SheetXmlImportRuntime = Pick<ImportOptions, 'signal' | 'timeoutMs' | 'onProgress'>
const runtimes = new WeakMap<object, SheetXmlImportRuntime>()
export function bindSheetXmlImportRuntime<T extends object>(input: T, runtime: SheetXmlImportRuntime): T { runtimes.set(input, runtime); return input }

function fields(raw: unknown): Record<string, unknown> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw)) || Object.getOwnPropertySymbols(raw).length) throw new TypeError('XML 导入参数必须是普通对象。')
  const result: Record<string, unknown> = Object.create(null)
  const allowed = new Set(['unitId', 'sheetId', 'range', 'text', 'newWorksheet', 'name', 'dateOrder', 'expectedRevision', 'allowOverwrite'])
  for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(raw))) {
    if (!allowed.has(key) || !descriptor.enumerable || !('value' in descriptor)) throw new TypeError('XML 导入参数包含未知字段或访问器。')
    result[key] = descriptor.value
  }
  return result
}
export function sheetXmlImportCommandInput(raw: unknown): SheetXmlImportInput {
  const { newWorksheet, name, dateOrder, ...rest } = fields(raw)
  if (newWorksheet !== undefined && typeof newWorksheet !== 'boolean' || name !== undefined && (typeof name !== 'string' || !name.trim())) throw new TypeError('XML 导入工作表设置无效。')
  if (typeof name === 'string') { const valid = validateSheetName(name, []); if (!valid.valid) throw new TypeError(valid.message) }
  const input = sheetTextImportCommandInput(rest)
  if (dateOrder !== undefined && dateOrder !== 'iso' && dateOrder !== 'dmy' && dateOrder !== 'mdy' && dateOrder !== 'ymd') throw new TypeError('XML 日期顺序无效。')
  if (input.text !== undefined && input.text.length * 2 > SHEET_XML_IMPORT_MAX_BYTES) throw new RangeError('XML 文本超过 16 MiB。')
  return { unitId: input.unitId, sheetId: input.sheetId, range: input.range, text: input.text, expectedRevision: input.expectedRevision,
    allowOverwrite: input.allowOverwrite, newWorksheet: newWorksheet as boolean | undefined, name: name as string | undefined, dateOrder }
}
export function sheetXmlImportParamsSignature(raw: unknown): string {
  const input = sheetXmlImportCommandInput(raw), { text: _text, ...small } = input
  return workbookCommandParamsSignature(small)
}

export function registerSheetXmlImportCommands(api: OfficeStudio, parserFactory: () => OfficeParserClient = () => api.createParserClient()): Disposable {
  const tasks = new Set<AbortController>()
  const prepare = (raw: unknown) => {
    const input = sheetXmlImportCommandInput(raw), signature = sheetXmlImportParamsSignature(raw), guard = workbookCommandGuard(raw)
    guard?.()
    const query = sheetDataQuery(api, input.unitId, input.sheetId), revision = api.getWorkbookRevision(input.unitId)
    const generation = api.editor.history.captureSavepoint(input.unitId).generation, userId = api.currentUserId
    const runtime = runtimes.get(raw as object), deadline = createComputeDeadline(runtime?.timeoutMs)
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision) throw new Error('工作簿已更改，请重新导入 XML。')
    const current = (ranges: readonly CellRange[] = [input.range]) => {
      runtime?.signal?.throwIfAborted(); deadline.check(); guard?.(); query.access.assertCurrent?.()
      if (sheetXmlImportParamsSignature(raw) !== signature || Object.getOwnPropertyDescriptor(raw, 'text')?.value !== input.text) throw new Error('XML 导入参数已更改。')
      api.assertCanViewWorksheet(input.unitId, input.sheetId)
      if (!input.newWorksheet) {
        if (readChartSheet(query.sheet)) throw new Error('图表工作表不能导入单元格数据。')
        api.assertCanEditWorksheet(input.unitId, input.sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, input.sheetId, range); api.assertCanEditRange(input.unitId, input.sheetId, range) }
      }
      query.access.assertCurrent?.(); guard?.(); runtime?.signal?.throwIfAborted(); deadline.check()
    }
    current()
    return { input, query, revision, generation, userId, runtime, deadline, current }
  }
  const run = async (raw: unknown, commit: boolean) => {
    const { input, query, revision, generation, userId, runtime, deadline, current } = prepare(raw)
    if (!input.text) throw new TypeError('请选择 XML 文件或输入 XML 数据。')
    const file = new File([input.text], 'import.xml', { type: 'application/xml' })
    if (file.size > SHEET_XML_IMPORT_MAX_BYTES) throw new RangeError('XML 文件超过 16 MiB。')
    const parser = parserFactory(), controller = new AbortController(), abort = () => controller.abort(runtime?.signal?.reason)
    tasks.add(controller); runtime?.signal?.addEventListener('abort', abort, { once: true })
    try {
      const check = (ranges?: readonly CellRange[]) => { controller.signal.throwIfAborted(); current(ranges) }
      check()
      const imported = await parser.parse(file, { signal: controller.signal, timeoutMs: deadline.remainingMs(), unitId: input.unitId, baseRevision: revision,
        onProgress: runtime?.onProgress, isCurrent: () => { check(); return true } })
      check()
      if (imported.kind === 'workbook' && imported.capabilities.includes('spreadsheetMl2003')) {
        throw new Error('该文件是 Excel 2003 XML 工作簿，请使用“打开文件”。“导入 XML 数据”只用于将普通 XML 导入工作表。')
      }
      if (imported.kind !== 'workbook' || imported.format !== 'xml' || !imported.capabilities.includes('xmlData') || imported.model.sheets.length !== 1) {
        throw new Error('XML 解析器没有返回有效的数据工作表。')
      }
      const source = imported.model.sheets[0]!, blank = input.newWorksheet ? createBlankSheet(input.name ?? '工作表') : undefined
      const plan = await planSheetXmlImport(blank ?? query.sheet, source, input.newWorksheet ? { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } : input.range, check, input.dateOrder)
      current(plan.affected)
      if (!commit) return plan.preview
      if (plan.preview.overwriteCount && !input.allowOverwrite) throw new SheetTextImportOverwriteError(plan.preview.overwriteCount)
      let sheetId = input.sheetId
      const changed = api.commitWorkbook(input.unitId, '导入 XML 数据', candidate => {
        check(); current(plan.affected)
        if (blank) {
          const inserted = planWorksheetInsert(candidate, { userId, name: input.name })
          Object.assign(candidate, inserted.workbook); sheetId = inserted.sheetId
        }
        const target = candidate.sheets.find(sheet => sheet.id === sheetId)
        if (!target) throw new Error('XML 导入目标已关闭。')
        applySheetXmlImport(target, plan, userId, candidate.date1904)
        if (!blank) assertSheetRangeChangedValuesValid(query.sheet, candidate, sheetId, { userId, region: api.regionalSettings.region.value })
      }, { preserveStyleInheritance: true, expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent: () => { check(); current(plan.affected) } })
      const published = api.getWorkbookModel(input.unitId)
      if (changed) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: plan.affected.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }),
      () => api.currentUserId === userId && api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision + 1)
      return { changed, sheetId, range: plan.range, rowCount: plan.preview.rowCount, columnCount: plan.preview.columnCount } satisfies SheetXmlImportResult
    } finally { tasks.delete(controller); runtime?.signal?.removeEventListener('abort', abort); parser.dispose() }
  }
  const registrations = [
    api.registerCommand<unknown, Awaited<ReturnType<typeof run>>>(SHEET_XML_IMPORT_COMMANDS.preview, input => run(input, false), { asynchronous: true }),
    api.registerCommand<unknown, Awaited<ReturnType<typeof run>>>(SHEET_XML_IMPORT_COMMANDS.apply, input => run(input, true), { asynchronous: true }),
    api.registerCommand<unknown, boolean>(SHEET_XML_IMPORT_COMMANDS.open, raw => { const { input, revision } = prepare(raw); return openSheetXmlImportEditor(api, { ...input, expectedRevision: revision }) }),
  ]
  return { dispose: () => { for (const task of tasks) task.abort(); tasks.clear(); for (const registration of registrations) registration.dispose(); disposeSheetXmlImportEditors(api) } }
}
