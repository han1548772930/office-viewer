import type { WorkbookModel } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { workbookPreparationSlice, type WorkbookPreparationSliceOptions } from './workbook-preparation-slice.ts'

/** JSON snapshots keep independent author/history owners without one whole-sheet
 * stringify/parse task. Metadata and each cell use the ordinary snapshot codec. */
export async function cloneWorkbookModelAsync(workbook: WorkbookModel, options: WorkbookPreparationSliceOptions = {}): Promise<WorkbookModel> {
  const slice = workbookPreparationSlice(options)
  const { sheets, ...header } = workbook
  const result: WorkbookModel = { ...cloneModel(header), sheets: [] }
  for (const sheet of sheets) {
    const { cells, ...sheetHeader } = sheet
    const target = { ...cloneModel(sheetHeader), cells: {} } as typeof sheet
    result.sheets.push(target)
    for (const key in cells) {
      if (!Object.hasOwn(cells, key) || cells[key] === undefined) continue
      target.cells[key] = cloneModel(cells[key])
      if (slice.shouldYield()) await slice.yield()
    }
  }
  slice.check()
  return result
}
