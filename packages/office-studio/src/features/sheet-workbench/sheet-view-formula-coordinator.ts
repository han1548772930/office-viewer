import type { ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import type { WorkbookFormulaTaskState } from '../formula/formula-task-store.ts'
import { FormulaRecalculationService } from '../formula/formula-recalculation-service.ts'
import { WorkbookFormulaCoordinator, type FormulaRecalculationPort, type WorkbookFormulaContext,
  type WaitForWorkbookFormulaOptions } from '../formula/workbook-formula-coordinator.ts'
import { ComputeError } from '../../compute/errors.ts'
import { prepareSheetViewFormulaModels, projectSheetViewFormulaResult } from './sheet-view-formulas.ts'

export interface SheetFormulaViewHostState {
  view: ExcelWorkbookView
  owner: object
  revision: number
  userId: string
  region: string
  active: boolean
}
export interface SheetFormulaViewHost {
  read(): SheetFormulaViewHostState
  publish(view: ExcelWorkbookView, current: () => boolean): void
  state?(state: WorkbookFormulaTaskState): void
}

/** Controlled views share the live document coordinator and the domain engine.
 * Selection and unfinished input are not author revisions; cache publication
 * leaves those interaction owners alone. Preview transactions use another port. */
export class SheetViewFormulaCoordinator {
  private readonly coordinator: WorkbookFormulaCoordinator
  private ownerGeneration = 0
  private readonly documentId: string;
  private readonly host: SheetFormulaViewHost;
  constructor(documentId: string, host: SheetFormulaViewHost,
    service: FormulaRecalculationPort = new FormulaRecalculationService()) {
    this.documentId = documentId; this.host = host;
    
    if (!documentId.trim()) throw new ComputeError('COMPUTE_INVALID_INPUT', '独立工作台计算标识无效')
    const current = (context: WorkbookFormulaContext): boolean => {
      const state = host.read()
      return state.active && state.owner === context.historyOwner && state.revision === context.modelRevision
        && state.userId === context.userId && state.region === context.region && context.history.generation === this.ownerGeneration
    }
    this.coordinator = new WorkbookFormulaCoordinator(service, {
      read: id => {
        const state = host.read()
        if (id !== documentId || !state.active) return undefined
        return { ...prepareSheetViewFormulaModels(state.view, undefined, state.region).workbook, id: documentId }
      },
      capture: () => {
        const state = host.read()
        return { documentId, modelRevision: state.revision, userId: state.userId, region: state.region,
          historyOwner: state.owner, history: { unitId: documentId, revision: state.revision, generation: this.ownerGeneration } }
      },
      current,
      publish: (_source, candidate, context) => {
        if (!current(context)) throw new ComputeError('COMPUTE_STALE_RESULT', '独立工作台作者内容已更改')
        const view = host.read().view, projected = projectSheetViewFormulaResult(view, candidate).workbook
        host.publish(projected, () => current(context))
        return context.modelRevision
      },
      state: (_id, state) => host.state?.(state),
      // Lifecycle hooks are optional for a controlled host. Serializable state
      // above carries queued/progress/applied/cancelled/failed transitions.
      started: () => undefined, progress: () => undefined, applied: () => undefined, ended: () => undefined,
    })
  }
  request(forceCalculation = false): Promise<void> {
    const state = this.host.read()
    if (!forceCalculation && state.view.calculationMode === 'manual') return Promise.resolve()
    return this.coordinator.request(this.documentId, { forceCalculation })
  }
  invalidate(revision: number): void { this.coordinator.invalidate(this.documentId, revision) }
  cancel(): void { this.ownerGeneration++; this.coordinator.stop(this.documentId) }
  wait(options: WaitForWorkbookFormulaOptions = {}): Promise<void> { return this.coordinator.wait(this.documentId, options) }
  dispose(): void { this.coordinator.dispose() }
}
