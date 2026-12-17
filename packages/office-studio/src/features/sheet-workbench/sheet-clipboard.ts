import { SheetCopyTypes, SheetPasteModes } from '../../domain/sheet-clipboard-modes.ts'
import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { assignSheetAxisSpan, sheetColumnWidth } from '../../domain/sheet-axis.ts'
import { validateSheetDataValidationChanges, type SheetValidationPosition } from '../sheet-validation/validation-engine.ts'
import { sheetValidationSourceReader } from '../sheet-validation/validation-value-read.ts'
import { copyWorkbookFormulaClock } from '../formula/workbook-formula-clock.ts'
import { assertSheetClipboardArea, assertSheetClipboardSnapshot, captureSheetClipboard, sheetClipboardCellAt, sheetClipboardSourceFingerprint } from './sheet-clipboard-data.ts'
import { createSheetClipboardPastedCell } from './sheet-clipboard-cell.ts'
import { assertSheetClipboardWorkbookChangesEditable } from './sheet-clipboard-permissions.ts'
import { sheetClipboardPasteMode } from './sheet-clipboard-command.ts'
import { moveSheetClipboardCellReferences, moveSheetClipboardDefinedNames, moveSheetClipboardFormulaReferences, type SheetClipboardMove } from './sheet-clipboard-references.ts'
import { moveSheetClipboardLinkedRuleReferences, pasteSheetClipboardRangeResources, trimSheetClipboardRangeResources } from './sheet-clipboard-resources.ts'
import { createSheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import { cloneSheetClipboardWorkbookResources, pasteSheetClipboardWorkbookResources, SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS } from './sheet-clipboard-workbook-resources.ts'
import { planSheetClipboardPasteLink, rebindCopiedExternalFormulas } from './sheet-clipboard-external-links.ts'
import { applySheetTableWriteExpansion } from '../sheet-tables/sheet-table-auto-expand.ts'
import { applyWorkbookTableConfigResources } from './sheet-table-config-resources.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesEqual, sheetRangesIntersect } from './sheet-range-command.ts'
import type { SheetClipboardLocation, SheetClipboardPasteContext, SheetClipboardPastePlan, SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import type { SheetPasteMode } from './sheet-paste.ts'
import { hasInheritedSheetStyle, resolveSheetCellStyle } from './sheet-style-inheritance.ts'
import { planSheetRangeThemeCut } from './sheet-range-theme-structure.ts'
import { sheetUsedRangeThemeRule } from './sheet-range-theme-resolver.ts'
import { pasteSheetClipboardImages } from '../sheet-images/sheet-image-clipboard.ts'
import { hiddenSheetColumns, isSheetColumnVisible } from './sheet-row-visibility.ts'
import { assertFormulaSpillContentEdit } from './sheet-formula-spill-protection.ts'
import { assertFixedFormulaClipboardProjection, sheetClipboardSpillProjection } from './sheet-formula-clipboard.ts'
import { pasteSheetClipboardEmbeddings } from './sheet-embedding-clipboard.ts'
import { rewriteSheetShapeFormulaBindings } from './sheet-worksheet-references.ts'
import { drainSheetRangePlan, sheetRangePositions } from './sheet-range-execution.ts'
import { pasteSheetClipboardCellComments } from './sheet-clipboard-cell-comments.ts'
import { clearCellComments } from './sheet-clear-command.ts'
import { assertWorkbookCellThreadBudget } from '../../domain/sheet-cell-threads.ts'
import type { ClipboardDependencyBindings, ClipboardDependencySource } from './sheet-clipboard-cross-dependencies.ts'
import { materializeSheetClipboardObjectData } from './sheet-clipboard-object-data.ts'
import { pasteClipboardObjectFormulas } from './sheet-clipboard-object-formulas.ts'
import type { ClipboardSlicerTableMapping } from './sheet-clipboard-slicer-tables.ts'
import { pasteNativeCellMetadataCatalog } from '../formula/native-cell-metadata.ts'
import { sheetClipboardNativeMetadataCells } from './sheet-cell-metadata-clipboard.ts'

export * from './sheet-clipboard-types.ts'
export * from './sheet-clipboard-data.ts'
export * from './sheet-clipboard-content.ts'
export * from './sheet-clipboard-command.ts'
export * from './sheet-clipboard-store.ts'
export * from './sheet-clipboard-changes.ts'
export * from './sheet-clipboard-permissions.ts'
export * from './sheet-clipboard-workbook-resources.ts'
export * from './sheet-clipboard-capabilities.ts'
export * from './sheet-clipboard-input.ts'

function failed(reason: NonNullable<SheetClipboardPastePlan['result']['reason']>): SheetClipboardPastePlan {
  return { sheetChanges: [], metadataChanged: false, result: { accepted: false, changed: false, ranges: [], issues: [], reason } }
}

function assertCompleteMerges(sheet: SpreadsheetSheet, ranges: readonly CellRange[]): void {
  for (const merge of sheet.mergedRanges) {
    if (ranges.some(range => sheetRangesIntersect(merge, range)) && !ranges.some(range => sheetRangeContainsCell(range, merge.startRow, merge.startCol)
      && sheetRangeContainsCell(range, merge.endRow, merge.endCol))) throw new RangeError('粘贴范围会覆盖部分合并单元格，请选择完整区域。')
  }
}

/** Planning never mutates the authoritative workbook; source clearing, references and resources form one candidate. */
export function createSheetClipboardPastePlan(
  workbook: WorkbookModel, target: SheetClipboardLocation, incoming: SheetClipboardSnapshot, requestedMode: SheetPasteMode,
  context: SheetClipboardPasteContext,
): SheetClipboardPastePlan {
  return drainSheetRangePlan(iterateSheetClipboardPastePlan(workbook, target, incoming, requestedMode, context))
}
export function* iterateSheetClipboardPastePlan(
  workbook: WorkbookModel, target: SheetClipboardLocation, incoming: SheetClipboardSnapshot, requestedMode: SheetPasteMode,
  context: SheetClipboardPasteContext,
  foreignCut?: { source: WorkbookModel; transformFormula(formula: string): string; dependencies?: ClipboardDependencyBindings;
    tableDependencies?: ClipboardSlicerTableMapping;
    dependencyReports?: { reportIds: ReadonlyMap<string, string>; chartIds: ReadonlyMap<string, string>; cacheIds: Map<string, string> } },
): Generator<number, SheetClipboardPastePlan> {
  let processed = 0
  assertSheetClipboardSnapshot(incoming)
  const mode = sheetClipboardPasteMode(requestedMode)
  if (!target || target.unitId !== workbook.id || typeof target.sheetId !== 'string') throw new TypeError('粘贴目标不属于当前工作簿。')
  assertSheetCommandRanges([target.range])
  const originalTarget = workbook.sheets.find(sheet => sheet.id === target.sheetId)
  if (!originalTarget) return failed('stale-target')
  if (foreignCut && (incoming.copyType !== SheetCopyTypes.Cut || incoming.source?.unitId !== foreignCut.source.id
    || foreignCut.source.id === workbook.id || requestedMode !== 'all')) throw new TypeError('跨簿剪切候选的来源或模式无效。')
  if (incoming.copyType === SheetCopyTypes.Cut && incoming.source?.unitId !== workbook.id && !foreignCut) return failed('cross-workbook-cut')
  if (incoming.copyType === SheetCopyTypes.Cut && incoming.portable) return failed('stale-source')
  const foreignLifetime = incoming.copyType === SheetCopyTypes.Copy && incoming.source?.unitId === workbook.id
    && incoming.source.historyGeneration !== undefined && context.sourceHistoryGeneration !== undefined
    && incoming.source.historyGeneration !== context.sourceHistoryGeneration
  let snapshot = foreignLifetime ? { ...incoming, portable: true as const } : incoming
  if (incoming.copyType === SheetCopyTypes.Cut && !foreignCut) {
    const location = incoming.source!
    const source = workbook.sheets.find(sheet => sheet.id === location.sheetId)
    if (!source || location.historyGeneration !== undefined && context.sourceHistoryGeneration !== undefined
      && location.historyGeneration !== context.sourceHistoryGeneration
      || source && sheetClipboardSourceFingerprint(source, location.range, workbook) !== location.fingerprint) return failed('stale-source')
    // A caller cannot forge cells beside a valid fingerprint and then delete the real source.
    snapshot = captureSheetClipboard(workbook, location, { id: incoming.id, copyType: SheetCopyTypes.Cut, userId: context.userId,
      revision: location.revision, historyGeneration: location.historyGeneration })
    if (JSON.stringify(snapshot.source!.range) !== JSON.stringify(location.range)) return failed('stale-source')
  }
  const actualMode = snapshot.formulaOnly && mode === SheetPasteModes.All ? SheetPasteModes.Formulas : mode
  if (actualMode === SheetPasteModes.Comments && !snapshot.cellNotes?.length && !snapshot.cellThreads?.length) return failed('empty-clipboard')
  if (snapshot.externalFormat === 'text' && (actualMode === SheetPasteModes.Formats || actualMode === SheetPasteModes.ColumnWidths)) {
    return { sheetChanges: [], metadataChanged: false, result: { accepted: false, changed: false, ranges: [], issues: [] } }
  }
  const geometry = createSheetClipboardTargetGeometry(workbook, originalTarget, target.range, snapshot)
  assertSheetClipboardArea(geometry.rows.length, geometry.columns.length)
  assertCompleteMerges(originalTarget, geometry.ranges)
  if (actualMode === SheetPasteModes.All || actualMode === SheetPasteModes.ExceptBorders || actualMode === SheetPasteModes.Formulas) assertFixedFormulaClipboardProjection(snapshot, geometry)
  assertSheetRangesEditable(originalTarget, actualMode === SheetPasteModes.ColumnWidths
    ? [{ startRow: 0, endRow: Math.max(1, originalTarget.rowCount ?? 1_048_576) - 1, startCol: geometry.columns[0]!, endCol: geometry.columns.at(-1)! }]
    : geometry.ranges, context.userId)
  const link = actualMode === SheetPasteModes.Link ? planSheetClipboardPasteLink(workbook, snapshot, geometry, originalTarget.id, context.userId, context.linkSourceName) : undefined
  const rebound = rebindCopiedExternalFormulas(workbook, snapshot, actualMode)
  snapshot = rebound.snapshot
  const externalLinks = link ? link.catalog : rebound.catalog
  const move: SheetClipboardMove | undefined = snapshot.copyType === SheetCopyTypes.Cut && actualMode === SheetPasteModes.All && !foreignCut ? {
    sourceSheetId: snapshot.source!.sheetId, sourceSheetName: snapshot.source!.sheetName,
    targetSheetId: originalTarget.id, targetSheetName: originalTarget.name,
    sourceRange: { ...snapshot.source!.range }, targetRange: { ...geometry.ranges[0]! },
  } : undefined
  const themeSource = foreignCut ? foreignCut.source.sheets.find(sheet => sheet.id === snapshot.source!.sheetId)
    : move ? workbook.sheets.find(sheet => sheet.id === move.sourceSheetId) : undefined
  if (move && move.sourceSheetId === move.targetSheetId && sheetRangesEqual(move.sourceRange, move.targetRange)) {
    return { sheetChanges: [], metadataChanged: false, result: { accepted: true, changed: false, ranges: geometry.ranges.map(range => ({ ...range })), issues: [] } }
  }
  if (actualMode !== SheetPasteModes.Comments && actualMode !== SheetPasteModes.Formats && actualMode !== SheetPasteModes.ColumnWidths) {
    assertFormulaSpillContentEdit(originalTarget, move?.sourceSheetId === originalTarget.id
      ? [...geometry.ranges, move.sourceRange] : geometry.ranges)
  }
  if (move) {
    const source = workbook.sheets.find(sheet => sheet.id === move.sourceSheetId)!
    assertCompleteMerges(source, [move.sourceRange]); assertSheetRangesEditable(source, [move.sourceRange], context.userId)
    assertFormulaSpillContentEdit(source, [move.sourceRange])
  }
  const drafts = new Map<string, SpreadsheetSheet>()
  const draftFor = (sheet: SpreadsheetSheet): SpreadsheetSheet => {
    let draft = drafts.get(sheet.id)
    if (!draft) { draft = cloneModel(sheet); drafts.set(sheet.id, draft) }
    return draft
  }
  if (move) for (const sheet of workbook.sheets) {
    const updatedCells = Object.values(sheet.cells).map(cell => moveSheetClipboardCellReferences(cell, sheet.name, sheet.name, workbook, move))
    const changed = updatedCells.filter(cell => JSON.stringify(cell) !== JSON.stringify(sheet.cells[cell.id]))
    const resources = { ...sheet }
    moveSheetClipboardLinkedRuleReferences(resources, move)
    const names = moveSheetClipboardDefinedNames(sheet.metadata, workbook, move, sheet.id)
    const shapes = sheet.shapes?.map(shape => {
      if (!shape.shapeData) return shape
      const shapeData = cloneModel(shape.shapeData)
      rewriteSheetShapeFormulaBindings(shapeData, formula => moveSheetClipboardFormulaReferences(formula, sheet.name, sheet.name, move))
      return { ...shape, shapeData }
    })
    const shapesChanged = JSON.stringify(shapes) !== JSON.stringify(sheet.shapes)
    if (changed.length || JSON.stringify(resources.conditionalFormats) !== JSON.stringify(sheet.conditionalFormats)
      || JSON.stringify(resources.dataValidations) !== JSON.stringify(sheet.dataValidations) || JSON.stringify(names) !== JSON.stringify(sheet.metadata) || shapesChanged) {
      const draft = draftFor(sheet)
      for (const cell of changed) draft.cells[cell.id] = cell
      draft.conditionalFormats = resources.conditionalFormats; draft.dataValidations = resources.dataValidations
      draft.metadata = names
      if (shapesChanged) draft.shapes = shapes
    }
  }
  const targetDraft = draftFor(originalTarget)
  yield processed
  const validationPositions = new Map<string, Map<string, SheetValidationPosition>>()
  const includePosition = (sheetId: string, row: number, column: number): void => {
    const positions = validationPositions.get(sheetId) ?? new Map<string, SheetValidationPosition>()
    positions.set(`${row}:${column}`, { row, column }); validationPositions.set(sheetId, positions)
  }
  if (move) {
    const sourceDraft = draftFor(workbook.sheets.find(sheet => sheet.id === move.sourceSheetId)!)
    for (const [key, cell] of Object.entries(sourceDraft.cells)) if (sheetRangeContainsCell(move.sourceRange, cell.row, cell.col)) {
      delete sourceDraft.cells[key]; includePosition(sourceDraft.id, cell.row, cell.col)
    }
    sourceDraft.mergedRanges = sourceDraft.mergedRanges.filter(merge => !sheetRangesIntersect(merge, move.sourceRange))
    clearCellComments(sourceDraft, [move.sourceRange])
    trimSheetClipboardRangeResources(sourceDraft, [move.sourceRange], true, true)
    if (themeSource?.rangeThemeRules?.length || originalTarget.rangeThemeRules?.length) {
      const themes = planSheetRangeThemeCut(themeSource?.rangeThemeRules ?? [], originalTarget.rangeThemeRules ?? [],
        move.sourceRange, move.targetRange, move.sourceSheetId === move.targetSheetId)
      sourceDraft.rangeThemeRules = themes.sourceRules; targetDraft.rangeThemeRules = themes.targetRules
    }
  }
  if (actualMode === SheetPasteModes.All || actualMode === SheetPasteModes.ExceptBorders || actualMode === SheetPasteModes.Comments) pasteSheetClipboardCellComments(targetDraft, snapshot, geometry, !!move || !!foreignCut)
  if (actualMode === SheetPasteModes.ColumnWidths) {
    const columnVisibility = { ...targetDraft, columnCount: Math.max(targetDraft.columnCount ?? 16_384, geometry.columns.at(-1)! + 1) }
    const hiddenColumns = hiddenSheetColumns(columnVisibility)
    for (let column = 0; column < geometry.columns.length; column++) {
      const destination = geometry.columns[column]!, width = snapshot.columnWidths[column % snapshot.columns.length]!
      if (width === 0 || !isSheetColumnVisible(columnVisibility, destination, hiddenColumns)) continue
      if (sheetColumnWidth(targetDraft, destination) !== width) {
        targetDraft.columnWidthSpans = assignSheetAxisSpan(targetDraft.columnWidthSpans, destination, destination, width)
        delete targetDraft.columnWidths[destination]
      }
    }
  } else if (actualMode !== SheetPasteModes.Comments) {
    const sparklineGroups = new Map<string, string>()
    for (const address of sheetRangePositions(geometry.rows, geometry.columns,
      { sourceRows: snapshot.rows.length, sourceColumns: snapshot.columns.length, direction: 'copy' })) {
      const { sourceRowOffset: sourceRow, sourceColOffset: sourceCol, rowOffset: row, colOffset: column } = address
      const position = { row: address.row, col: address.col }, key = `${position.row}:${position.col}`
      let sourceCell = link ? link.cell(sourceRow, sourceCol) : sheetClipboardCellAt(snapshot, sourceRow, sourceCol)
      if (sourceCell && move) sourceCell = moveSheetClipboardCellReferences(sourceCell, move.sourceSheetName, move.targetSheetName, workbook, move)
      const pasted = createSheetClipboardPastedCell(sourceCell, targetDraft.cells[key], position, actualMode === SheetPasteModes.Link ? 'formulas' : actualMode, {
        rowDelta: position.row - snapshot.rows[sourceRow]!, columnDelta: position.col - snapshot.columns[sourceCol]!,
        externalFormat: snapshot.externalFormat, date1904: workbook.date1904,
        sourceDate1904: snapshot.copyType === SheetCopyTypes.Copy ? snapshot.source?.date1904 : undefined, region: context.region,
        preserveFormulaReferences: !!link || snapshot.copyType === SheetCopyTypes.Cut, contentOnly: !!geometry.contentOnlyMerge,
        preserveRangeThemeSource: !!themeSource && !!sheetUsedRangeThemeRule(themeSource, {
          startRow: snapshot.rows[sourceRow]!, endRow: snapshot.rows[sourceRow]!, startCol: snapshot.columns[sourceCol]!, endCol: snapshot.columns[sourceCol]!,
        }),
        sourceIsVirtual: !link && !snapshot.cells[`${sourceRow}:${sourceCol}`] && !!sourceCell,
        targetStyle: resolveSheetCellStyle(targetDraft, position.row, position.col, targetDraft.cells[key], workbook),
        targetHasInheritedStyle: hasInheritedSheetStyle(targetDraft, position.row, position.col, workbook, targetDraft.cells[key]?.themeStyle),
        ...(!link && sheetClipboardSpillProjection(snapshot, geometry.rows, geometry.columns, row, column, targetDraft.id)),
      })
      if (pasted?.sparkline?.groupId && (snapshot.copyType !== SheetCopyTypes.Cut || foreignCut)
        && (actualMode === SheetPasteModes.All || actualMode === SheetPasteModes.ExceptBorders)) {
        const group = JSON.stringify([Math.floor(row / snapshot.rows.length), Math.floor(column / snapshot.columns.length), pasted.sparkline.groupId])
        let identity = sparklineGroups.get(group)
        if (!identity) { identity = `clipboard-sparkline-${crypto.randomUUID()}`; sparklineGroups.set(group, identity) }
        pasted.sparkline.groupId = identity
      }
      if (pasted) targetDraft.cells[key] = pasted
      else delete targetDraft.cells[key]
      if (actualMode !== SheetPasteModes.Formats) includePosition(targetDraft.id, position.row, position.col)
      if (++processed % 1024 === 0) yield processed
    }
    if (!geometry.contentOnlyMerge && (actualMode === SheetPasteModes.All || actualMode === SheetPasteModes.Formats || actualMode === SheetPasteModes.ExceptBorders)) {
      targetDraft.mergedRanges = [...targetDraft.mergedRanges.filter(merge => !geometry.ranges.some(range => sheetRangesIntersect(merge, range))),
        ...geometry.merges.map(merge => ({ ...merge }))]
    }
    pasteSheetClipboardRangeResources(targetDraft, snapshot, geometry, actualMode, move, foreignCut?.transformFormula)
  }
  yield processed
  if (targetDraft.columnCount !== undefined) targetDraft.columnCount = Math.max(targetDraft.columnCount, geometry.columns.at(-1)! + 1)
  if (actualMode !== SheetPasteModes.ColumnWidths && targetDraft.rowCount !== undefined) targetDraft.rowCount = Math.max(targetDraft.rowCount, geometry.rows.at(-1)! + 1)
  const metadata = move ? moveSheetClipboardDefinedNames(workbook.metadata, workbook, move) : workbook.metadata
  const sheets = workbook.sheets.map(sheet => drafts.get(sheet.id) ?? sheet)
  if (snapshot.cellThreads?.length && (actualMode === SheetPasteModes.All || actualMode === SheetPasteModes.ExceptBorders || actualMode === SheetPasteModes.Comments)) assertWorkbookCellThreadBudget(sheets, metadata?.nativeThreadPeople)
  const candidate: WorkbookModel = cloneModel({ ...workbook, sheets, metadata })
  if (externalLinks !== workbook.externalLinks) candidate.externalLinks = externalLinks
  const carriesData = snapshot.objectData && (snapshot.portable || snapshot.source?.unitId !== workbook.id) && !geometry.contentOnlyMerge
    && (actualMode === SheetPasteModes.All || actualMode === SheetPasteModes.ExceptBorders)
  const objectData: { sheets: SpreadsheetSheet[]; bindings: Map<string, ClipboardDependencySource>; tables?: ClipboardSlicerTableMapping } | undefined = carriesData ? snapshot.objectFormulas ? yield* pasteClipboardObjectFormulas(candidate, snapshot, context.userId)
    : yield* materializeSheetClipboardObjectData(candidate, snapshot) : undefined
  if (objectData) candidate.sheets.push(...objectData.sheets)
  pasteSheetClipboardWorkbookResources(workbook, candidate, target, snapshot, geometry, actualMode, move, !!foreignCut,
    foreignCut?.dependencies ?? objectData?.bindings, foreignCut?.dependencyReports,
    foreignCut?.tableDependencies ?? objectData?.tables)
  pasteSheetClipboardImages(workbook, candidate, target, snapshot, geometry, actualMode, move)
  pasteSheetClipboardEmbeddings(candidate, target, snapshot, geometry, actualMode, move)
  yield processed
  if (snapshot.copyType !== SheetCopyTypes.Cut && actualMode !== SheetPasteModes.Comments && actualMode !== SheetPasteModes.Formats && actualMode !== SheetPasteModes.ColumnWidths) {
    // Geometry describes actual writes, including explicit empty cells and
    // filtered gaps. Diff-only discovery would allow formula fill to replace
    // a deliberately empty paste value.
    const expansion = applySheetTableWriteExpansion(candidate, workbook, { sheetId: target.sheetId, source: 'paste', ranges: geometry.ranges,
      writtenCells: geometry.rows.flatMap(row => geometry.columns.map(column => ({ row, column }))) })
    for (const tableId of expansion.tableIds) applyWorkbookTableConfigResources(candidate, workbook, tableId)
  }
  if (actualMode !== SheetPasteModes.Formats && actualMode !== SheetPasteModes.Comments && actualMode !== SheetPasteModes.ColumnWidths) {
    pasteNativeCellMetadataCatalog(candidate, snapshot.nativeCellMetadata, sheetClipboardNativeMetadataCells({
      cells: candidate.sheets.find(sheet => sheet.id === target.sheetId)!.cells,
      workbookResources: { tables: candidate.tables },
    }))
  }
  const finalResources = cloneSheetClipboardWorkbookResources(candidate)
  const metadataChanged = JSON.stringify(candidate.metadata) !== JSON.stringify(workbook.metadata)
  const workbookResources = externalLinks === workbook.externalLinks && JSON.stringify(finalResources) === JSON.stringify(cloneSheetClipboardWorkbookResources(workbook))
    ? undefined : { ...finalResources, externalLinks: candidate.externalLinks }
  const originals = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const changes = candidate.sheets.filter(sheet => originals.has(sheet.id) && JSON.stringify(sheet) !== JSON.stringify(originals.get(sheet.id)))
  const addedSheets = candidate.sheets.filter(sheet => !originals.has(sheet.id))
  for (const after of changes) {
    const before = workbook.sheets.find(sheet => sheet.id === after.id)!
    const positions = new Set([...Object.keys(before.cells), ...Object.keys(after.cells)])
    for (const key of positions) if (JSON.stringify(before.cells[key]) !== JSON.stringify(after.cells[key])) {
      const cell = after.cells[key] ?? before.cells[key]!
      const content = (cell: typeof before.cells[string] | undefined) => [cell?.value ?? null, cell?.formula ?? null, cell?.richText ?? null]
      if (actualMode !== SheetPasteModes.Formats && JSON.stringify(content(after.cells[key])) !== JSON.stringify(content(before.cells[key]))) includePosition(after.id, cell.row, cell.col)
    }
  }
  const changedRanges = assertSheetClipboardWorkbookChangesEditable(workbook, candidate, context.userId, new Set(addedSheets.map(sheet => sheet.id)))
  yield processed
  copyWorkbookFormulaClock(workbook, candidate)
  const validations = foreignCut ? [] : [...validationPositions].map(([sheetId, positions]) => validateSheetDataValidationChanges(candidate, sheetId,
    [...positions.values()], sheetValidationSourceReader(context.userId), context.region))
  const issues = validations.flatMap(result => result.issues)
  if (validations.some(result => result.blocked)) return { ...failed('validation'), result: { accepted: false, changed: false,
    ranges: geometry.ranges.map(range => ({ ...range })), issues, reason: 'validation' } }
  return { sheetChanges: changes.map(sheet => cloneModel(sheet)), changedRanges, workbookMetadata: candidate.metadata ? cloneModel(candidate.metadata) : undefined, metadataChanged,
    workbookResources, ...(addedSheets.length ? { addedSheets } : {}),
    ...(candidate.styles && JSON.stringify(candidate.styles) !== JSON.stringify(workbook.styles) ? { workbookStyles: cloneModel(candidate.styles) } : {}),
    result: { accepted: true, changed: changes.length > 0 || addedSheets.length > 0 || metadataChanged || workbookResources !== undefined,
      ranges: geometry.ranges.map(range => ({ ...range })), issues } }
}

export function applySheetClipboardPastePlan(draft: WorkbookModel, plan: SheetClipboardPastePlan): void {
  if (!plan.result.accepted) throw new Error('不能发布已拒绝的粘贴候选。')
  if (plan.sheetChanges.some(sheet => !draft.sheets.some(original => original.id === sheet.id))) throw new Error('粘贴目标工作表已移除。')
  if (plan.addedSheets?.some(sheet => draft.sheets.some(original => original.id === sheet.id))) throw new Error('粘贴新增的工作表标识已存在。')
  const changes = new Map(plan.sheetChanges.map(sheet => [sheet.id, sheet]))
  draft.sheets = draft.sheets.map(sheet => changes.has(sheet.id) ? cloneModel(changes.get(sheet.id)!) : sheet)
  if (plan.addedSheets?.length) draft.sheets.push(...plan.addedSheets.map(sheet => cloneModel(sheet)))
  if (plan.workbookStyles) draft.styles = cloneModel(plan.workbookStyles)
  if (plan.metadataChanged) {
    if (plan.workbookMetadata === undefined) delete draft.metadata
    else draft.metadata = cloneModel(plan.workbookMetadata)
  }
  if (plan.workbookResources) for (const key of SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS) {
    const resources = plan.workbookResources[key]
    if (resources === undefined) delete draft[key]
    else Object.assign(draft, { [key]: cloneModel(resources) })
  }
  hydrateSheetTableTotalsStyleDependencies(draft)
}
import { hydrateSheetTableTotalsStyleDependencies } from '../sheet-tables/sheet-table-totals-source.ts'
