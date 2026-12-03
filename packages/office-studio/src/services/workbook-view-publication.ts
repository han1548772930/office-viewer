import type { WorkbookModel } from '../domain/model.ts'
import { toExcelWorkbookViewAsync, type ExcelWorkbookView } from './excelViewAdapter.ts'
import type { WorkbookPreparationSliceOptions } from './workbook-preparation-slice.ts'

export interface WorkbookViewPublicationContext { unitId: string; modelRevision: number; region: string }
interface PreparedWorkbookView { context: WorkbookViewPublicationContext; view: ExcelWorkbookView; owner?: object }
const preparedViews = new WeakMap<WorkbookModel, PreparedWorkbookView>()

export async function prepareWorkbookViewPublication(model: WorkbookModel, context: WorkbookViewPublicationContext,
  options: WorkbookPreparationSliceOptions = {}): Promise<void> {
  if (model.id !== context.unitId || !Number.isSafeInteger(context.modelRevision) || context.modelRevision < 0) throw new TypeError('工作簿视图发布身份无效。')
  const view = await toExcelWorkbookViewAsync(model, options)
  options.check?.()
  preparedViews.set(model, { context: { ...context }, view })
}

/** A completed detached view belongs to one UI owner. Equal JSON or revision
 * alone cannot reuse it across a different author object, unit or region. */
export function takePreparedWorkbookView(model: WorkbookModel, owner: object, context: WorkbookViewPublicationContext): ExcelWorkbookView | undefined {
  const prepared = preparedViews.get(model)
  if (!prepared || prepared.owner && prepared.owner !== owner || model.id !== context.unitId
    || prepared.context.unitId !== context.unitId || prepared.context.modelRevision !== context.modelRevision
    || prepared.context.region !== context.region) return undefined
  prepared.owner = owner
  prepared.view.activeSheetId = model.activeSheetId
  return prepared.view
}
