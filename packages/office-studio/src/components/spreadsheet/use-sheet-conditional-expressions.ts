import { computed, onActivated, onDeactivated, onMounted, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { createBlankSheet, defaultCellStyle } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { parseCellKey } from '../../services/excelViewAdapter.ts'
import type { SparklineWorkbookContext } from '../../features/sparkline/sparkline-compute-types.ts'
import { ConditionalFormatExpressions, conditionalRuleExpressions, type ConditionalFormatFormulaReader } from '../../features/conditional-formatting/conditional-format-expressions.ts'
import { conditionalScreenshotAreas, conditionalViewportAreas } from '../../rendering/spreadsheet/conditional-areas.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { ComputeError } from '../../compute/errors.ts'
import { yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'

interface Context {
  workerFactory?: () => import('../../compute/client.ts').ComputeWorkerPort
  workbook(): SparklineWorkbookContext; sheet(): ExcelSheetView; geometry(): SpreadsheetGeometry; viewport(): GridViewport
  documentId(): string; modelRevision(): number; historyGeneration(): number | undefined; permissionGeneration(): number | undefined
  userId(): string; region(): string; assertCurrent(): void; canViewCell(row: number, column: number): boolean
}
const pendingReader: ConditionalFormatFormulaReader = () => undefined
// Standalone Canvas consumers can supply views. Production uses the original
// author workbook; this detached compatibility projection is built once/yielded.
async function formulaWorkbook(scope: SparklineWorkbookContext, id: string, check: () => void): Promise<WorkbookModel> {
  if (scope.formulaWorkbook) return scope.formulaWorkbook
  const sheets: WorkbookModel['sheets'] = []; let count = 0
  for (const view of scope.sheets) {
    const sheet = createBlankSheet(view.name); sheet.id = view.id
    sheet.worksheetProtection = view.worksheetProtection ?? undefined; sheet.rangeProtectionRules = view.rangeProtectionRules
    const style = defaultCellStyle()
    for (const key in view.cells) {
      if (++count % 512 === 0) { await yieldFormulaHost(); check() }
      if (count * 512 > 64 * 1024 * 1024) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '独立画布公式来源超过准备预算，请提供工作簿模型。')
      if (!Object.hasOwn(view.cells, key)) continue
      const position = parseCellKey(key), cell = view.cells[key]!
      if (!position) continue
      sheet.cells[`${position.row}:${position.col}`] = { id: `${position.row}:${position.col}`, row: position.row, col: position.col,
        value: cell.rawValue ?? cell.value, formula: cell.formula ? (cell.formula.startsWith('=') ? cell.formula : `=${cell.formula}`) : null,
        display: cell.displayValue ?? cell.value, style }
    }
    sheets.push(sheet)
  }
  check()
  return { kind: 'workbook', id, name: 'Canvas', sheets, activeSheetId: sheets[0]?.id ?? '', metadata: scope.metadata,
    tables: scope.tables ? [...scope.tables] : undefined, date1904: scope.sheets[0]?.date1904 ?? false, modified: false, pivotTables: [] }
}
export function useSheetConditionalExpressions(context: Context) {
  const active = ref(false), pending = ref(false), error = ref(''), version = ref(0), source = shallowRef<ConditionalFormatExpressions>()
  let disposed = false, generation = 0, controller: AbortController | undefined, setup: Promise<void> | undefined,
    request: Promise<void> | undefined, timer: ReturnType<typeof setTimeout> | undefined, failure: unknown, viewGeneration = 0
  function clear() {
    generation++; viewGeneration++; controller?.abort(); controller = undefined; source.value?.dispose(); source.value = undefined
    if (timer !== undefined) clearTimeout(timer); timer = undefined; setup = undefined; request = undefined
    pending.value = false; error.value = ''; failure = undefined; version.value++
  }
  function fail(reason: unknown) {
    failure = reason; error.value = reason instanceof Error ? reason.message : '条件格式公式准备失败。'
    source.value?.dispose(); source.value = undefined; version.value++
  }
  function sync() {
    clear(); if (!active.value || disposed) return
    const scope = context.workbook(), sheet = context.sheet(), rules = sheet.conditionalFormats ?? []
    if (!rules.some(rule => conditionalRuleExpressions(rule).length)) return
    const token = generation, task = controller = new AbortController(), id = context.documentId(), revision = context.modelRevision(),
      history = context.historyGeneration(), permission = context.permissionGeneration(), user = context.userId(), region = context.region()
    const check = () => {
      if (task.signal.aborted || token !== generation || disposed || !active.value) throw new ComputeError('COMPUTE_CANCELLED', '条件格式画布准备已取消。')
      if (context.workbook() !== scope || context.sheet() !== sheet || context.documentId() !== id || context.modelRevision() !== revision
        || context.historyGeneration() !== history || context.permissionGeneration() !== permission || context.userId() !== user || context.region() !== region) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式公式来源、历史或权限已改变。')
      }
      context.assertCurrent(); scope.customFunctions?.assertCurrent()
    }
    pending.value = true
    setup = (async () => {
      try {
        await yieldFormulaHost(); check()
        const workbook = await formulaWorkbook(scope, id, check); check()
        source.value = new ConditionalFormatExpressions(workbook, sheet.id, rules, { documentId: id, modelRevision: revision,
          workerFactory: context.workerFactory,
          signal: task.signal, assertCurrent: check, userId: user, region, customFunctions: scope.customFunctions, canViewCell: context.canViewCell })
      } catch (reason) { if (token === generation && !task.signal.aborted) fail(reason) }
    })()
    schedule()
  }
  function schedule() {
    if (!active.value || disposed || !setup) return
    const token = generation, view = ++viewGeneration
    if (timer !== undefined) clearTimeout(timer)
    pending.value = true
    // Coalesce viewport changes; the source and completed cache remain live.
    timer = setTimeout(() => {
      timer = undefined
      const previous = request, initialization = setup
      request = (async () => {
        await initialization; await previous
        if (token !== generation || view !== viewGeneration) return
        if (failure || !source.value) { pending.value = false; return }
        try {
          await source.value.prepare(conditionalViewportAreas(context.geometry(), context.viewport()))
          if (token === generation) version.value++
        } catch (reason) { if (token === generation) fail(reason) }
        finally { if (token === generation && view === viewGeneration) pending.value = false }
      })()
    }, 32)
  }
  function areas(range?: CellRange) { return range ? conditionalScreenshotAreas(context.geometry(), range) : conditionalViewportAreas(context.geometry(), context.viewport()) }
  function assertReady(range?: CellRange) {
    if (!active.value || disposed) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式画布已关闭。')
    if (failure) throw failure
    if (setup && !source.value) throw new ComputeError('COMPUTE_NOT_READY', '条件格式公式仍在准备。')
    source.value?.assertReady(areas(range))
  }
  async function ensurePrepared(range?: CellRange) {
    const token = generation
    await setup; await request
    if (token !== generation) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式来源已改变。')
    if (failure) throw failure
    if (source.value) { await source.value.prepare(areas(range)); if (token === generation) version.value++ }
    assertReady(range)
  }
  watch([context.workbook, context.sheet, () => context.sheet().cells, () => context.sheet().conditionalFormats, context.documentId,
    context.modelRevision, context.historyGeneration, context.permissionGeneration, context.userId, context.region, active], sync, { flush: 'sync' })
  watch([context.geometry, context.viewport], schedule, { flush: 'post' })
  onMounted(() => { active.value = true }); onActivated(() => { active.value = true }); onDeactivated(() => { active.value = false })
  onScopeDispose(() => { disposed = true; clear() })
  return { read: computed<ConditionalFormatFormulaReader>(() => { version.value; const read = source.value?.read ?? pendingReader; return (...args) => read(...args) }), pending, error,
    assertReady, ensurePrepared, retry: sync }
}
