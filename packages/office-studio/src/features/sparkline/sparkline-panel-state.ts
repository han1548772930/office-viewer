import { FOffice } from '../../api/facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { readSparklineGroups, resolveSparklineSettings, sparklineSettingsInput, SPARKLINE_POINT_ORDER, SPARKLINE_THEMES,
  type ResolvedSparklineSettings, type SparklineGroupInfo, type SparklineMutationRequest, type SparklineSettingsInput } from './sparkline-model.ts'
import { parseSparklineRangeList, parseSparklineReference } from './sparkline-reference.ts'
import { parseSparklineSourceList, resolveSparklineSource, sparklineSourceReadAreas } from './sparkline-source.ts'
import { createSparklineStudioSourceScope } from './sparkline-studio-source.ts'
import { prepareSparklineMutation } from './sparkline-command.ts'
import { FormulaIterationPending } from '../formula/formula-iteration.ts'
import { FormulaCustomPending } from '../formula/formula-custom-runtime.ts'

export interface SparklinePanelTarget { workbookId: string; sheetId: string }
export interface SparklinePanelOwner {
  studio: OfficeStudio
  target: SparklinePanelTarget
  revision: number
  historyGeneration: number
  userId: string
}
export interface SparklinePanelSnapshot {
  owner: SparklinePanelOwner
  ranges: string[]
  groups: SparklineGroupInfo[]
  selectedGroups: SparklineGroupInfo[]
}
export const SparklineDataOperation = { Settings: 'settings', Item: 'item', Group: 'group' } as const
export type SparklineDataOperation = typeof SparklineDataOperation[keyof typeof SparklineDataOperation]

export interface SparklinePanelDraft {
  settings: ResolvedSparklineSettings
  sourceText: string
  targetText: string
  dataOperation: SparklineDataOperation
  primary: string
}

export function captureSparklinePanelOwner(studio: OfficeStudio, target: SparklinePanelTarget): SparklinePanelOwner {
  const owner: SparklinePanelOwner = { studio, target: { ...target }, revision: studio.getWorkbookRevision(target.workbookId),
    historyGeneration: studio.editor.history.captureSavepoint(target.workbookId).generation, userId: studio.currentUserId }
  if (!sparklinePanelOwnerCurrent(owner)) throw new Error('迷你图工作台已更改，请重新打开面板。')
  return owner
}
export function sparklinePanelOwnerCurrent(owner: SparklinePanelOwner, published = false): boolean {
  const { studio, target } = owner, workbook = studio.getWorkbookModel(target.workbookId)
  if (studio.isDisposed || !workbook || studio.activeWorkbookId !== target.workbookId || studio.editor.state.activeKind !== 'workbook'
    || workbook.activeSheetId !== target.sheetId || !workbook.sheets.some(sheet => sheet.id === target.sheetId) || studio.currentUserId !== owner.userId) return false
  const revision = studio.getWorkbookRevision(target.workbookId)
  return (revision === owner.revision || published && revision === owner.revision + 1)
    && studio.editor.history.captureSavepoint(target.workbookId).generation === owner.historyGeneration
}
export function sparklinePanelOwnerContext(owner: SparklinePanelOwner) {
  if (!sparklinePanelOwnerCurrent(owner)) throw new Error('迷你图内容或历史已更改，请重新读取后再应用。')
  return { host: 'workbench' as const, expectedRevision: owner.revision, historyGeneration: owner.historyGeneration, expectedUserId: owner.userId }
}
function currentSheet(owner: SparklinePanelOwner): SpreadsheetSheet {
  const sheet = owner.studio.getWorkbookModel(owner.target.workbookId)?.sheets.find(candidate => candidate.id === owner.target.sheetId)
  if (!sheet) throw new Error('迷你图所在工作表已关闭。')
  return sheet
}

export function readSparklinePanelState(studio: OfficeStudio, target: SparklinePanelTarget, ranges: readonly string[]): SparklinePanelSnapshot {
  const owner = captureSparklinePanelOwner(studio, target), sheet = currentSheet(owner)
  if (!canViewWorksheetProtection(sheet, owner.userId)) throw new Error('当前用户无权查看迷你图所在工作表。')
  const facade = FOffice.newAPI(studio).getWorkbook(target.workbookId)?.getSheetBySheetId(target.sheetId)
  if (!facade) throw new Error('迷你图所在工作表已关闭。')
  return { owner, ranges: [...ranges], groups: facade.getSparklineGroups(), selectedGroups: facade.getSparklineGroups(ranges) }
}

export interface SparklinePanelAnchor { groupId: string; primary: string }

/** Pin the actual cell as well as the group. An explicit anchor may never fall through to a different group. */
export function resolveSparklinePanelAnchor(snapshot: Pick<SparklinePanelSnapshot, 'selectedGroups'>,
  primary?: string, groupId?: string): SparklinePanelAnchor | undefined {
  const group = snapshot.selectedGroups.find(item => (groupId === undefined || groupId === item.groupId)
    && (primary === undefined || item.selectedAddresses.includes(primary)))
  const address = primary ?? group?.selectedAddresses[0]
  if (!group || !address || !group.members.some(member => member.address === address)) return
  return { groupId: group.groupId, primary: address }
}

export function createSparklinePanelDraft(snapshot: SparklinePanelSnapshot, groupId?: string, primary?: string,
  operation: SparklinePanelDraft['dataOperation'] = SparklineDataOperation.Settings): SparklinePanelDraft {
  const group = groupId ? snapshot.groups.find(candidate => candidate.groupId === groupId)
    : snapshot.selectedGroups.find(candidate => candidate.members.some(member => member.address === primary)) ?? snapshot.selectedGroups[0]
  const member = group?.members.find(candidate => candidate.address === primary) ?? group?.members.find(candidate => group.selectedAddresses.includes(candidate.address)) ?? group?.members[0]
  return { settings: cloneModel(group?.settings ?? resolveSparklineSettings()), primary: member?.address ?? '', dataOperation: operation,
    sourceText: operation === SparklineDataOperation.Group && group ? group.sourceRanges.join('; ') : member?.sourceRange ?? 'B1:E1',
    targetText: operation === SparklineDataOperation.Group && group ? group.targetRanges.join('; ') : member?.address ?? snapshot.ranges.join('; ') }
}

/** A draft may temporarily hold an empty custom number; publication performs the strict validation. */
export function editSparklineSettingsDraft(current: ResolvedSparklineSettings, patch: SparklineSettingsInput): ResolvedSparklineSettings {
  const next = cloneModel(current)
  for (const key of ['type', 'color', 'themeType', 'emptyCells', 'nonNumericCells', 'containHiddenCells', 'lineWidth', 'showGradient', 'showRadius'] as const) {
    if (patch[key] !== undefined) Object.assign(next, { [key]: patch[key] })
  }
  if (patch.axisOptions) next.axisOptions = { ...next.axisOptions, ...patch.axisOptions }
  if (patch.extremumMin) next.extremumMin = { ...next.extremumMin, ...patch.extremumMin, type: patch.extremumMin.type ?? next.extremumMin.type }
  if (patch.extremumMax) next.extremumMax = { ...next.extremumMax, ...patch.extremumMax, type: patch.extremumMax.type ?? next.extremumMax.type }
  for (const name of SPARKLINE_POINT_ORDER) if (patch.points?.[name]) next.points[name] = { ...next.points[name], ...patch.points[name] }
  if (patch.themeType !== undefined && patch.themeType !== 'custom') {
    const palette = SPARKLINE_THEMES[patch.themeType]
    next.color = palette[0]
    for (const name of SPARKLINE_POINT_ORDER) next.points[name].color = palette[1]
  } else if (patch.color !== undefined || SPARKLINE_POINT_ORDER.some(name => patch.points?.[name]?.color !== undefined)) next.themeType = 'custom'
  return next
}

/** Changed nested fields alone update mixed groups without replacing untouched settings. */
export function buildSparklineSettingsPatch(current: ResolvedSparklineSettings, original: ResolvedSparklineSettings): SparklineSettingsInput {
  resolveSparklineSettings(current)
  const patch: SparklineSettingsInput = {}
  for (const key of ['type', 'color', 'themeType', 'emptyCells', 'nonNumericCells', 'containHiddenCells', 'lineWidth', 'showGradient', 'showRadius'] as const) {
    if (!Object.is(current[key], original[key])) Object.assign(patch, { [key]: current[key] })
  }
  for (const key of ['visible', 'reverse', 'color'] as const) if (!Object.is(current.axisOptions[key], original.axisOptions[key])) {
    patch.axisOptions ??= {}; Object.assign(patch.axisOptions, { [key]: current.axisOptions[key] })
  }
  for (const end of ['extremumMin', 'extremumMax'] as const) for (const key of ['type', 'value'] as const) if (!Object.is(current[end][key], original[end][key])) {
    patch[end] ??= {}; Object.assign(patch[end]!, { [key]: current[end][key] })
  }
  for (const name of SPARKLINE_POINT_ORDER) for (const key of ['visible', 'color'] as const) if (!Object.is(current.points[name][key], original.points[name][key])) {
    patch.points ??= {}; patch.points[name] ??= {}; Object.assign(patch.points[name]!, { [key]: current.points[name][key] })
  }
  return patch
}
export function sparklinePanelDraftDirty(current: SparklinePanelDraft, original: SparklinePanelDraft): boolean {
  return !equivalentModelData(current, original)
}
export function buildSparklinePanelRequest(draft: SparklinePanelDraft, original: SparklinePanelDraft, ranges: readonly string[], existing: boolean): SparklineMutationRequest {
  const settings = buildSparklineSettingsPatch(draft.settings, original.settings)
  if (!existing) return { kind: 'insert', sourceRanges: parseSparklineSourceList(draft.sourceText), targetRanges: parseSparklineRangeList(draft.targetText), settings: sparklineSettingsInput(draft.settings) }
  if (draft.dataOperation === SparklineDataOperation.Settings) return { kind: 'settings', ranges, settings }
  return { kind: 'change-source', ranges: [draft.primary], resetType: draft.dataOperation, primary: draft.primary,
    sourceRanges: parseSparklineSourceList(draft.sourceText), targetRanges: parseSparklineRangeList(draft.targetText), ...(Object.keys(settings).length ? { settings } : {}) }
}

export function sparklinePanelRepairsRetainedSource(owner: SparklinePanelOwner, draft: SparklinePanelDraft): boolean {
  if (draft.dataOperation === SparklineDataOperation.Settings || !draft.primary) return false
  const target = parseSparklineReference(draft.primary), sheet = owner.studio.getWorkbookModel(owner.target.workbookId)?.sheets.find(sheet => sheet.id === owner.target.sheetId)
  return Boolean(target && sheet?.cells[`${target.range.startRow}:${target.range.startCol}`]?.sparkline?.sourceReference)
}

export function readSparklinePanelSourceStatus(owner: SparklinePanelOwner, draft: SparklinePanelDraft, ranges: readonly string[]): { type: 'warning' | 'info'; title: string } | undefined {
  sparklinePanelOwnerContext(owner)
  const workbook = owner.studio.getWorkbookModel(owner.target.workbookId), sheet = currentSheet(owner)
  if (!workbook) return undefined
  const groups = draft.dataOperation === SparklineDataOperation.Settings ? readSparklineGroups(sheet, ranges) : []
  const sources = groups.length ? groups.flatMap(group => group.members) : parseSparklineSourceList(draft.sourceText)
  const scope = createSparklineStudioSourceScope(owner.studio, workbook, { assertCurrent: () => { sparklinePanelOwnerContext(owner) } })
  let unavailable
  try { unavailable = sources.map(source => resolveSparklineSource(source, sheet, scope)).filter(source => source.status !== 'resolved' && source.status !== 'calculated') }
  catch (error) {
    if (error instanceof FormulaIterationPending || error instanceof FormulaCustomPending) return { type: 'info', title: '动态来源将在应用时通过同一公式服务准备并核对权限。' }
    return { type: 'warning', title: error instanceof Error ? error.message : '迷你图来源当前不可读取。' }
  }
  if (unavailable.length) {
    const broken = unavailable.some(source => source.status === 'broken')
    return { type: 'warning', title: broken ? '部分迷你图来源已断开，现有设置和原文仍保留。可选择“修改数据来源”后填写有效范围或名称并应用。'
      : '部分名称、外部或三维来源暂时无法取数，来源原文与设置仍保留。名称指向有效范围后会重新读取；也可修改数据来源。' }
  }
  return sparklinePanelRepairsRetainedSource(owner, draft) ? { type: 'info', title: '应用后将移除断开标记，并按当前数据来源恢复迷你图。' } : undefined
}

export function canEditSparklinePanelRanges(owner: SparklinePanelOwner, ranges: readonly string[]): boolean {
  const sheet = currentSheet(owner), parsed: CellRange[] = []
  for (const range of ranges) {
    const reference = parseSparklineReference(range)
    if (!reference || reference.sheetName !== undefined && reference.sheetName !== sheet.id && reference.sheetName.toLocaleLowerCase() !== sheet.name.toLocaleLowerCase()) return false
    parsed.push(reference.range)
  }
  return parsed.length > 0 && canViewWorksheetProtection(sheet, owner.userId) && canEditWorksheetProtection(sheet, owner.userId)
    && canViewProtectedRanges(sheet, parsed, owner.userId) && canEditProtectedRanges(sheet, parsed, owner.userId)
}

/** Check known source footprints now; dynamic sources are checked after async preparation. */
export function assertSparklinePanelMutation(owner: SparklinePanelOwner, request: SparklineMutationRequest): void {
  const prepared = prepareSparklineMutation(owner.studio, { unitId: owner.target.workbookId, sheetId: owner.target.sheetId,
    request, ...sparklinePanelOwnerContext(owner) }, { deferSources: true })
  prepared.assertTargetPermission()
  for (const [address, next] of Object.entries(prepared.patches)) {
    if (!next) continue
    const target = parseSparklineReference(address)!.range
    const previous = prepared.sheet.cells[`${target.startRow}:${target.startCol}`]?.sparkline
    for (const spec of [previous, next]) {
      if (!spec) continue
      const source = resolveSparklineSource(spec, prepared.sheet, prepared.scope)
      for (const area of sparklineSourceReadAreas(source)) {
        const scope = area.unitId ? prepared.scope.externalWorkbooks?.find(book => book.unitId === area.unitId) : prepared.scope
        if (!scope || scope.canReadSource?.(area.sheet, area.range, area.unitId) === false
          || !canViewWorksheetProtection(area.sheet, owner.userId) || !canViewProtectedRanges(area.sheet, [area.range], owner.userId)) {
          throw new Error('没有查看迷你图数据来源范围的权限。')
        }
      }
    }
  }
}
