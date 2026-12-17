import { SheetCopyTypes } from '../../domain/sheet-clipboard-modes.ts'
import { SheetDataValidationTypes, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { copyWorkbookFormulaClock } from '../formula/workbook-formula-clock.ts'
import { rewriteWorkbookFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'
import { assertSheetClipboardSnapshot, captureSheetClipboard, sheetClipboardSourceFingerprint } from './sheet-clipboard-data.ts'
import { createSheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import { applySheetClipboardPastePlan, iterateSheetClipboardPastePlan } from './sheet-clipboard.ts'
import { createCrossWorkbookCutReferences } from './sheet-clipboard-cross-references.ts'
import { iterateExternalWorkbookCache } from './sheet-external-link-service.ts'
import { assertSheetClipboardWorkbookChangesEditable } from './sheet-clipboard-permissions.ts'
import { validateSheetRangeChangedValues } from './sheet-range-editor-validation.ts'
import { sheetRangeContainsCell, sheetRangesEqual, sheetRangesIntersect } from './sheet-range-command.ts'
import { trimSheetClipboardRangeResources } from './sheet-clipboard-resources.ts'
import { clearCellComments } from './sheet-clear-command.ts'
import { rewriteSheetShapeFormulaBindings } from './sheet-worksheet-references.ts'
import { planSheetRangeThemeCut } from './sheet-range-theme-structure.ts'
import { importTableThemeDependencies } from '../sheet-tables/sheet-table-copy-themes.ts'
import { reconcileSheetDrawingState } from '../sheet-drawings/sheet-drawing-host.ts'
import { reconcileSlicerConnectionResources } from '../slicer/slicer-connections-lifecycle.ts'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../embedding/office-embed-model.ts'
import type { SheetClipboardLocation, SheetClipboardPasteContext, SheetClipboardPasteResult, SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import type { SheetClipboardMove } from './sheet-clipboard-references.ts'
import { cloneSheetClipboardWorkbookResources } from './sheet-clipboard-workbook-resources.ts'
import { remapCopiedFormulaTableReferences } from '../formula/formula-table-copy.ts'
import { sheetClipboardTableCopyContext } from './sheet-clipboard-table-bindings.ts'
import { assertFormulaSpillContentEdit } from './sheet-formula-spill-protection.ts'
import { crossCutDateRanges, crossCutDependencyScopes, iterateCrossCutDependencySheets, rebindRetainedCrossCutObjects, remapCrossCutCellCalendar } from './sheet-clipboard-cross-dependencies.ts'
import { chartSourceDateDelta, remapChartSourceAxisDates, remapChartSourcePivotDates } from '../charts/chart-source-import-dates.ts'
import { prepareCrossCutPivotDependencies, retainCrossCutPivotDependencies } from './sheet-clipboard-cross-pivots.ts'
import { refreshPivotSourceWorksheetOutputs } from '../pivot/services/pivot-source-lifecycle.ts'
import { synchronizeLinkedPivotChartReports } from '../pivot/services/pivot-chart-report-lifecycle.ts'
import { prepareClipboardSlicerTables } from './sheet-clipboard-slicer-tables.ts'

export interface CrossWorkbookCutPlan {
  source: WorkbookModel
  target: WorkbookModel
  sourceRanges: Record<string, CellRange[]>
  targetRanges: Record<string, CellRange[]>
  result: SheetClipboardPasteResult
}

/** Two independently owned candidates. No authoritative source is cleared by
 * planning; the command must publish both through linked content history. */
export function* iterateCrossWorkbookCutPlan(source: WorkbookModel, destination: WorkbookModel,
  target: SheetClipboardLocation, incoming: SheetClipboardSnapshot, context: SheetClipboardPasteContext): Generator<number, CrossWorkbookCutPlan> {
  const failed = (reason: NonNullable<SheetClipboardPasteResult['reason']>): CrossWorkbookCutPlan => ({ source, target: destination,
    sourceRanges: {}, targetRanges: {}, result: { accepted: false, changed: false, ranges: [], issues: [], reason } })
  assertSheetClipboardSnapshot(incoming)
  const location = incoming.source, sheet = source.sheets.find(sheet => sheet.id === location?.sheetId)
  if (!location || source.id === destination.id || location.unitId !== source.id || incoming.copyType !== SheetCopyTypes.Cut
    || incoming.portable || incoming.externalFormat || incoming.formulaOnly || !sheet
    || location.historyGeneration !== context.sourceHistoryGeneration
    || location.fingerprint !== sheetClipboardSourceFingerprint(sheet, location.range, source)) return failed('stale-source')
  const snapshot = captureSheetClipboard(source, location, { id: incoming.id, copyType: SheetCopyTypes.Cut, userId: context.userId,
    revision: location.revision, historyGeneration: location.historyGeneration })
  if (!sheetRangesEqual(snapshot.source!.range, location.range)) return failed('stale-source')
  assertFormulaSpillContentEdit(sheet, [location.range])
  const targetSheet = destination.sheets.find(sheet => sheet.id === target.sheetId)
  if (!targetSheet || target.unitId !== destination.id) return failed('stale-target')
  const geometry = createSheetClipboardTargetGeometry(destination, targetSheet, target.range, snapshot)
  const move: SheetClipboardMove = { sourceSheetId: sheet.id, sourceSheetName: sheet.name,
    targetSheetId: targetSheet.id, targetSheetName: targetSheet.name, sourceRange: location.range, targetRange: geometry.ranges[0]! }
  const sourceCandidate = copyWorkbookFormulaClock(source, cloneModel(source)), targetCandidate = copyWorkbookFormulaClock(destination, cloneModel(destination))
  const sourceCache = yield* iterateExternalWorkbookCache(source, context.userId)
  const targetCache = yield* iterateExternalWorkbookCache(destination, context.userId)
  const references = createCrossWorkbookCutReferences(source, destination, move, sourceCandidate, targetCandidate, sourceCache, targetCache)
  const dependencyScopes = crossCutDependencyScopes(source, snapshot)
  const dateRanges = crossCutDateRanges(source), dateDelta = chartSourceDateDelta(source.date1904, destination.date1904)
  const datedCell = (row: number, col: number) => dateRanges.get(sheet.id)?.some(range => sheetRangeContainsCell(range, row, col)) === true
  const dependencies = yield* iterateCrossCutDependencySheets(source, targetCandidate, dependencyScopes.target, move, true,
    references.formula, context.userId, destination.date1904, dateRanges)
  const tableDependencies = prepareClipboardSlicerTables(source, targetCandidate, dependencyScopes.tables, dependencies)
  const dependencyReports = prepareCrossCutPivotDependencies(source, targetCandidate, dependencyScopes.reports, dependencies, move, context.userId, dependencyScopes.ownedCharts)
  let processed = 0
  for (const cell of Object.values(snapshot.cells)) {
    references.cell(cell, sheet.name, true, { ...cell, row: snapshot.rows[cell.row]!, col: snapshot.columns[cell.col]! })
    remapCrossCutCellCalendar(cell, source, destination, datedCell(snapshot.rows[cell.row]!, snapshot.columns[cell.col]!))
    if (++processed % 1024 === 0) yield processed
  }
  for (const table of snapshot.workbookResources?.tables ?? []) {
    for (const column of table.columns) for (const key of ['formula', 'totalsRowFormula'] as const) {
      if (column[key]) column[key] = references.formula(column[key]!, sheet.name, true)
    }
    for (const saved of Object.values(table.totalsRowSource?.columns ?? {})) {
      references.cell(saved.cell, sheet.name, true); remapCrossCutCellCalendar(saved.cell, source, destination, datedCell(saved.cell.row, saved.cell.col))
    }
  }
  for (const entry of snapshot.embeddings ?? []) rewriteSheetShapeFormulaBindings(entry.shape.shapeData,
    formula => references.formula(formula, sheet.name, true))
  for (const report of snapshot.workbookResources?.pivotTables ?? []) remapChartSourcePivotDates(report, dateDelta)
  for (const chart of snapshot.workbookResources?.charts ?? []) {
    remapChartSourceAxisDates(chart, dateDelta)
    if (chart.ownedPivot) remapChartSourcePivotDates(chart.ownedPivot, dateDelta)
  }
  // Rules need the original clipped anchor before rebinding; the destination
  // planner invokes this transform after clipping, then moves that anchor.
  references.finishNames()
  const plan = yield* iterateSheetClipboardPastePlan(targetCandidate, target, snapshot, 'all', context,
    { source, transformFormula: formula => references.formula(formula, sheet.name, true), dependencies, dependencyReports, tableDependencies })
  if (!plan.result.accepted) return { ...failed(plan.result.reason ?? 'validation'), result: plan.result }
  references.finishNames()
  // Rule transforms can discover further names/links after the destination
  // planner captured its initial catalog. Publish the final shared dependency set.
  if (targetCandidate.metadata?.definedNames) {
    plan.workbookMetadata = { ...plan.workbookMetadata ?? targetCandidate.metadata, definedNames: cloneModel(targetCandidate.metadata.definedNames) }
    plan.metadataChanged = true
  }
  if (targetCandidate.externalLinks) plan.workbookResources = { ...cloneSheetClipboardWorkbookResources(targetCandidate, true),
    ...plan.workbookResources, externalLinks: targetCandidate.externalLinks }
  applySheetClipboardPastePlan(targetCandidate, plan)
  refreshPivotSourceWorksheetOutputs(destination, targetCandidate, [...dependencyReports.reportIds.values()])
  synchronizeLinkedPivotChartReports(destination, targetCandidate)
  const tableNames = new Map<string, string>()
  for (const original of snapshot.workbookResources?.tables ?? []) {
    const row = original.range.startRow + move.targetRange.startRow - move.sourceRange.startRow
    const col = original.range.startCol + move.targetRange.startCol - move.sourceRange.startCol
    const copied = targetCandidate.tables?.find(table => table.sheetId === target.sheetId && table.range.startRow === row && table.range.startCol === col)
    if (copied) tableNames.set(original.name.toLowerCase(), copied.name)
  }
  // The resource planner already remapped cell/table formulas. Apply its final
  // table identities to imported names, rules and drawing bindings as well.
  const tableContext = sheetClipboardTableCopyContext(snapshot, source, targetSheet.name)
  const tableFormula = (formula: string) => remapCopiedFormulaTableReferences(formula, tableNames, tableContext)
  const originalNames = new Set((destination.metadata?.definedNames as Array<Record<string, unknown>> | undefined ?? []).map(name => name.id ?? name.name))
  for (const name of targetCandidate.metadata?.definedNames as Array<Record<string, unknown>> | undefined ?? []) {
    if (!originalNames.has(name.id ?? name.name) && typeof name.refersTo === 'string') name.refersTo = tableFormula(name.refersTo)
  }
  const sourceDraft = sourceCandidate.sheets.find(item => item.id === sheet.id)!, targetDraft = targetCandidate.sheets.find(item => item.id === target.sheetId)!
  const priorRules = new Set([...(targetSheet.conditionalFormats ?? []), ...(targetSheet.dataValidations ?? [])].map(rule => rule.id))
  targetDraft.conditionalFormats = targetDraft.conditionalFormats?.map(rule => priorRules.has(rule.id) ? rule : mapConditionalFormatFormulas(rule, tableFormula))
  for (const rule of targetDraft.dataValidations ?? []) if (!priorRules.has(rule.id) && rule.type !== SheetDataValidationTypes.Checkbox) {
    if (rule.formula1 && (!isSheetListValidation(rule.type) || rule.formula1.startsWith('='))) rule.formula1 = tableFormula(rule.formula1)
    if (rule.formula2) rule.formula2 = tableFormula(rule.formula2)
  }
  const priorShapes = new Set(targetSheet.shapes?.map(shape => shape.id))
  for (const shape of targetDraft.shapes ?? []) if (!priorShapes.has(shape.id)) rewriteSheetShapeFormulaBindings(shape.shapeData, tableFormula)
  const movedTables = new Set(snapshot.workbookResources?.tables?.map(table => table.id)), movedPivots = new Set(snapshot.workbookResources?.pivotTables?.map(pivot => pivot.id))
  // A partial table remains a table. A partial pivot report must never lose
  // generated cells while keeping its report identity.
  for (const pivot of source.pivotTables ?? []) if (pivot.anchor.subUnitId === sheet.id
    && sheetRangesIntersect(location.range, pivot.outputRange ?? { startRow: pivot.anchor.row, endRow: pivot.anchor.row, startCol: pivot.anchor.col, endCol: pivot.anchor.col })
    && !movedPivots.has(pivot.id)) throw new RangeError('剪切需要包含完整透视输出。')
  for (const [key, cell] of Object.entries(sourceDraft.cells)) {
    if (sheetRangeContainsCell(location.range, cell.row, cell.col)) delete sourceDraft.cells[key]
    if (++processed % 1024 === 0) yield processed
  }
  sourceDraft.mergedRanges = sourceDraft.mergedRanges.filter(range => !sheetRangesIntersect(range, location.range))
  clearCellComments(sourceDraft, [location.range]); trimSheetClipboardRangeResources(sourceDraft, [location.range], true, true)
  const themes = planSheetRangeThemeCut(sheet.rangeThemeRules ?? [], targetSheet.rangeThemeRules ?? [], location.range, move.targetRange, false)
  const added = new Set(themes.targetRules.filter(rule => !targetSheet.rangeThemeRules?.some(original => original.id === rule.id)).map(rule => rule.id))
  const themeDependencies = Object.fromEntries(themes.targetRules.filter(rule => added.has(rule.id) && source.rangeThemes?.[rule.themeName])
    .map(rule => [rule.themeName, source.rangeThemes![rule.themeName]!]))
  const themeNames = importTableThemeDependencies(targetCandidate, themeDependencies, false)
  sourceDraft.rangeThemeRules = themes.sourceRules
  targetDraft.rangeThemeRules = themes.targetRules.map(rule => added.has(rule.id) ? { ...rule, themeName: themeNames.get(rule.themeName) ?? rule.themeName } : rule)
  const movedCharts = new Set(snapshot.workbookResources?.charts?.map(chart => chart.id)), movedSlicers = new Set(snapshot.workbookResources?.slicers?.map(slicer => slicer.id))
  const movedImages = new Set(snapshot.images?.map(entry => entry.image.id)), movedShapes = new Set(snapshot.embeddings?.map(entry => entry.shape.id))
  sourceCandidate.tables = sourceCandidate.tables?.filter(table => !movedTables.has(table.id))
  sourceCandidate.pivotTables = sourceCandidate.pivotTables?.filter(pivot => !movedPivots.has(pivot.id))
  sourceCandidate.charts = sourceCandidate.charts?.filter(chart => !movedCharts.has(chart.id))
  sourceCandidate.slicers = sourceCandidate.slicers?.filter(slicer => !movedSlicers.has(slicer.id))
  sourceDraft.images = sourceDraft.images?.filter(image => !movedImages.has(image.id))
  sourceDraft.shapes = sourceDraft.shapes?.filter(shape => !movedShapes.has(shape.id))
  const embedIds = new Set(snapshot.embeddings?.flatMap(entry => entry.descriptor ? [entry.descriptor.embedId] : []))
  if (embedIds.size) {
    const resource = readOfficeEmbedResource(sourceCandidate)
    for (const id of embedIds) if (resource.embeds[id]) resource.embeds[id]!.lifecycle = 'soft-deleted'
    writeOfficeEmbedResource(sourceCandidate, resource)
  }
  for (const owner of sourceCandidate.sheets) {
    for (const cell of Object.values(owner.cells)) {
      references.cell(cell, owner.name, false)
      if (++processed % 1024 === 0) yield processed
    }
    owner.conditionalFormats = owner.conditionalFormats?.map(rule => mapConditionalFormatFormulas(rule, formula => references.formula(formula, owner.name, false)))
    for (const rule of owner.dataValidations ?? []) if (rule.type !== SheetDataValidationTypes.Checkbox) {
      if (rule.formula1 && (!isSheetListValidation(rule.type) || rule.formula1.startsWith('='))) rule.formula1 = references.formula(rule.formula1, owner.name, false)
      if (rule.formula2) rule.formula2 = references.formula(rule.formula2, owner.name, false)
    }
    for (const shape of owner.shapes ?? []) rewriteSheetShapeFormulaBindings(shape.shapeData, formula => references.formula(formula, owner.name, false))
  }
  rewriteWorkbookFormulaDefinedNames(sourceCandidate, (formula, owner) => references.formula(formula, owner ?? sheet.name, false))
  for (const table of sourceCandidate.tables ?? []) {
    const owner = sourceCandidate.sheets.find(sheet => sheet.id === table.sheetId)!
    for (const column of table.columns) for (const key of ['formula', 'totalsRowFormula'] as const) if (column[key]) column[key] = references.formula(column[key]!, owner.name, false)
    for (const saved of Object.values(table.totalsRowSource?.columns ?? {})) references.cell(saved.cell, owner.name, false)
  }
  const retainedDependencies = yield* iterateCrossCutDependencySheets(source, sourceCandidate, dependencyScopes.retained, move, false,
    references.formula, context.userId, destination.date1904, dateRanges)
  prepareClipboardSlicerTables(source, sourceCandidate, dependencyScopes.retainedTables, retainedDependencies, true)
  const retainedReportSheets = retainCrossCutPivotDependencies(source, sourceCandidate, dependencyScopes.retainedReports, dependencyScopes.retainedOwnedCharts)
  rebindRetainedCrossCutObjects(sourceCandidate, retainedDependencies)
  reconcileSlicerConnectionResources(source, sourceCandidate)
  refreshPivotSourceWorksheetOutputs(source, sourceCandidate)
  synchronizeLinkedPivotChartReports(source, sourceCandidate)
  if (sourceDraft.drawingState) {
    const refs = [...sourceDraft.drawingState.rootOrder, ...sourceDraft.drawingState.groups.flatMap(group => group.members)]
    reconcileSheetDrawingState(sourceCandidate, sheet.id, { removedRefs: refs.filter(ref => ref.kind === 'shape' && movedShapes.has(ref.id)
      || ref.kind === 'image' && movedImages.has(ref.id) || ref.kind === 'chart' && movedCharts.has(ref.id)
      || (ref.kind === 'slicer' || ref.kind === 'timeline') && movedSlicers.has(ref.id)) })
  }
  // Cache receipts refer to the final candidates, including the moved values.
  // Slot numbering belongs to each recipient and survives separate save/reopen.
  for (const [owner, remote, slot] of [[targetCandidate, sourceCandidate, references.sourceSlot()],
    [sourceCandidate, targetCandidate, references.targetSlot()]] as const) if (slot !== undefined) {
    const cache = yield* iterateExternalWorkbookCache(remote, context.userId), before = owner.externalLinks!.links[slot - 1]!
    owner.externalLinks!.links[slot - 1] = { ...cache, relationshipId: before.relationshipId, relationships: before.relationships }
  }
  const sourceRanges = assertSheetClipboardWorkbookChangesEditable(source, sourceCandidate, context.userId,
    new Set([...retainedReportSheets, ...[...retainedDependencies.values()].map(binding => binding.sheetId)]))
  const targetRanges = assertSheetClipboardWorkbookChangesEditable(destination, targetCandidate, context.userId,
    new Set([...dependencyReports.sheetIds, ...[...dependencies.values()].map(binding => binding.sheetId)]))
  const issues = [...plan.result.issues]
  for (const [before, after] of [[source, sourceCandidate], [destination, targetCandidate]] as const) for (const owner of before.sheets) {
    const validation = validateSheetRangeChangedValues(owner, after, owner.id, context)
    issues.push(...validation.issues)
    if (validation.blocked) return { ...failed('validation'), result: { ...plan.result, accepted: false, changed: false, reason: 'validation', issues } }
    yield processed
  }
  return { source: sourceCandidate, target: targetCandidate, sourceRanges, targetRanges,
    result: { ...plan.result, changed: true, issues: [...new Map(issues.map(issue => [JSON.stringify(issue), issue])).values()] } }
}
