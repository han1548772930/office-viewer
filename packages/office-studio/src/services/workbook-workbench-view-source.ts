import { toRaw } from 'vue'
import type { OfficeStudio } from '../api/office-studio.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { toExcelWorkbookView, type ExcelWorkbookView } from './excelViewAdapter.ts'
import { takePreparedWorkbookView, type WorkbookViewPublicationContext } from './workbook-view-publication.ts'

type WorkbookWorkbenchStudio = Pick<OfficeStudio, 'isDisposed' | 'getWorkbookModel' | 'getWorkbookRevision' | 'regionalSettings' | 'editor'>
interface WorkbookWorkbenchViewContext extends WorkbookViewPublicationContext {
  studio: WorkbookWorkbenchStudio
  historyOwner: object
}

/** One mounted workbench owns its mutable projections. The author object stays
 * authoritative; an unchanged content revision can update only view state. */
export function createWorkbookWorkbenchViewSource() {
  const views = new WeakMap<ExcelWorkbookView, WorkbookWorkbenchViewContext>()
  let owner: object = {}, ownerContext: WorkbookWorkbenchViewContext | undefined

  function context(model: WorkbookModel, candidate?: WorkbookWorkbenchStudio): WorkbookWorkbenchViewContext | undefined {
    const source = toRaw(model), studio = candidate && toRaw(candidate), unitId = source.id
    if (!studio || studio.isDisposed || !unitId || toRaw(studio.getWorkbookModel(unitId)) !== source) return undefined
    const historyOwner = studio.editor.history.units[unitId]
    if (!historyOwner) return undefined
    return { studio, historyOwner: toRaw(historyOwner), unitId, modelRevision: studio.getWorkbookRevision(unitId), region: studio.regionalSettings.region.value }
  }

  function sameSession(first: WorkbookWorkbenchViewContext, second: WorkbookWorkbenchViewContext): boolean {
    return first.studio === second.studio && first.unitId === second.unitId && first.historyOwner === second.historyOwner
  }

  function read(model: WorkbookModel, studio?: WorkbookWorkbenchStudio): ExcelWorkbookView {
    const source = toRaw(model), next = context(source, studio)
    if (next && (!ownerContext || !sameSession(ownerContext, next))) owner = {}
    if (next) ownerContext = next
    const view = (next ? takePreparedWorkbookView(source, owner, next) : undefined) ?? toExcelWorkbookView(source)
    if (next) views.set(view, next)
    return view
  }

  function copyContext(copy: ExcelWorkbookView, source: ExcelWorkbookView): void {
    const next = views.get(toRaw(source)), target = toRaw(copy)
    if (next) views.set(target, next)
    else views.delete(target)
  }

  function isDisplayed(view: ExcelWorkbookView, model: WorkbookModel, studio?: WorkbookWorkbenchStudio): boolean {
    const displayed = views.get(toRaw(view)), next = context(model, studio)
    return !!displayed && !!next && sameSession(displayed, next)
      && displayed.modelRevision === next.modelRevision && displayed.region === next.region
  }

  function retainsSession(first: ExcelWorkbookView, second: ExcelWorkbookView): boolean {
    const previous = views.get(toRaw(first)), next = views.get(toRaw(second))
    return !previous || !next || sameSession(previous, next)
  }

  return { context, read, copyContext, isDisplayed, retainsSession }
}
