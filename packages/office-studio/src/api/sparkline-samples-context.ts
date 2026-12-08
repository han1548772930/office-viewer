import type { OfficeStudio } from './office-studio.ts'
import { createBlankWorkbook, type CellRange, type WorkbookModel } from '../domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView, type ExcelSheetView, type ExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'
import { ComputeError } from '../compute/errors.ts'
import type { SparklineExternalWorkbook, SparklineWorkbookContext } from '../features/sparkline/sparkline-compute-types.ts'

export interface SparklineSamplesHost {
  context: SparklineWorkbookContext
  documentId: string
  modelRevision: number
  assertCurrent(): void
  canReadSource(sheet: ExcelSheetView, range: CellRange, unitId?: string): boolean
}
interface SourceOwner {
  unitId: string
  model: WorkbookModel
  revision: number
  historyOwner: unknown
  historyGeneration: number
  historyRevision: number
  protectionGeneration: number
}
const intersects = (a: CellRange, b: CellRange) => a.startRow <= b.endRow && a.endRow >= b.startRow
  && a.startCol <= b.endCol && a.endCol >= b.startCol
function aliases(model: WorkbookModel): string[] {
  const values = [model.name, model.metadata?.fileName, model.metadata?.originalFileName, model.metadata?.sourceFileName]
    .filter((value): value is string => typeof value === 'string' && Boolean(value.trim()))
  return [...new Set(values.flatMap(value => /\.(?:xlsx|xlsm|xlsb|xls)$/iu.test(value) ? [value] : [value, `${value}.xlsx`]))]
}

/** Borrow existing author models and cache detached external views. No source file is opened here. */
export function createSparklineSamplesHostReader() {
  const externalViews = new WeakMap<WorkbookModel, { revision: number; view: ExcelWorkbookView }>()
  const detachedModels = new WeakMap<ExcelWorkbookView, { revision: number; model: WorkbookModel }>()
  return (options: { studio?: OfficeStudio; view: ExcelWorkbookView; userId: string; modelRevision?: number; readStandaloneModel?(): WorkbookModel; current?(): boolean }): SparklineSamplesHost => {
    const { studio, view, userId } = options, documentId = view.id ?? 'standalone-workbook'
    const region = studio?.regionalSettings.region.value, functions = studio?.getFormulaCustomFunctionGeneration(), customFunctions = studio?.getFormulaCustomFunctions()
    const owners = new Map<string, SourceOwner>()
    const capture = (unitId: string, model: WorkbookModel): SourceOwner => {
      const history = studio!.editor.history.captureSavepoint(unitId)
      const owner = { unitId, model, revision: studio!.getWorkbookRevision(unitId), historyOwner: studio!.editor.history.units[unitId],
        historyGeneration: history.generation, historyRevision: history.revision, protectionGeneration: studio!.getWorkbookProtectionPermissionGeneration(unitId) }
      owners.set(unitId, owner); return owner
    }
    let model = studio?.getWorkbookModel(documentId)
    if (studio && !model) throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图工作簿已关闭或被替换。')
    if (!model) {
      const revision = options.modelRevision ?? 0, cached = detachedModels.get(view)
      model = options.readStandaloneModel?.() ?? (cached?.revision === revision ? cached.model : undefined)
      if (!model) {
        model = applyExcelWorkbookView(createBlankWorkbook(), view); model.id = documentId
        detachedModels.set(view, { revision, model })
      }
    }
    const modelRevision = studio ? capture(documentId, model).revision : options.modelRevision ?? 0
    const externalWorkbooks: SparklineExternalWorkbook[] = []
    if (studio) for (const unitId of studio.getWorkbookIds()) {
      if (unitId === documentId) continue
      const source = studio.getWorkbookModel(unitId)
      if (!source) continue
      const owner = capture(unitId, source), cached = externalViews.get(source)
      const sourceView = cached?.revision === owner.revision ? cached.view : toExcelWorkbookView(source)
      if (cached?.revision !== owner.revision) externalViews.set(source, { revision: owner.revision, view: sourceView })
      externalWorkbooks.push({ unitId, aliases: aliases(source), sheets: sourceView.sheets, metadata: source.metadata,
        tables: source.tables, formulaWorkbook: source, customFunctions, userId })
    }
    const assertCurrent = () => {
      if (options.current?.() === false || studio && (studio.isDisposed || studio.currentUserId !== userId
        || studio.regionalSettings.region.value !== region || studio.getFormulaCustomFunctionGeneration() !== functions)) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图宿主、用户或公式上下文已改变。')
      }
      if (studio) {
        const ids = studio.getWorkbookIds()
        if (ids.length !== owners.size || ids.some(id => !owners.has(id))) throw new ComputeError('COMPUTE_STALE_RESULT', '已加载的迷你图来源工作簿已改变。')
        for (const owner of owners.values()) {
          const history = studio.editor.history.units[owner.unitId]
          if (studio.getWorkbookModel(owner.unitId) !== owner.model || studio.getWorkbookRevision(owner.unitId) !== owner.revision
            || history !== owner.historyOwner || history?.generation !== owner.historyGeneration || history.revision !== owner.historyRevision
            || studio.getWorkbookProtectionPermissionGeneration(owner.unitId) !== owner.protectionGeneration) {
            throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图来源的模型、历史或权限代次已改变。')
          }
        }
        studio.assertContentReadAllowed(documentId)
      }
    }
    const context: SparklineWorkbookContext = { sheets: view.sheets, metadata: model.metadata ?? view.metadata,
      tables: model.tables ?? view.tables, formulaWorkbook: model, externalWorkbooks, customFunctions, userId }
    return { context, documentId, modelRevision, assertCurrent, canReadSource: (sheet, range, unitId) => {
      assertCurrent()
      const sourceId = unitId ?? documentId, authority = studio ? owners.get(sourceId)?.model : sourceId === documentId ? model : undefined
      if (!authority) return false
      studio?.assertContentReadAllowed(sourceId)
      const source = authority.sheets.find(item => item.id === sheet.id)
      if (!source) return false
      return canViewWorksheetProtection(source, userId) && canViewProtectedRanges(source,
        [range, ...source.mergedRanges.filter(merge => intersects(merge, range))], userId)
    } }
  }
}
