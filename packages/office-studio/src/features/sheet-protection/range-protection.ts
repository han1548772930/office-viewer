import type { CellRange, SheetRangeProtectionDraft, SheetRangeProtectionRule, SheetWorksheetProtectionRule, SpreadsheetSheet } from '../../domain/model.ts'
import { protectionRangesConflict } from './sheet-protection-range-conflicts.ts'

const MAX_ROW_INDEX = 1_048_575
const MAX_COLUMN_INDEX = 16_383

/** Domain sheets and partial view DTOs share the observable permission state. */
export interface SheetWorksheetProtectionState { worksheetProtection?: SheetWorksheetProtectionRule | null }

export function parseProtectionRange(value: string): CellRange {
  const columnRange = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/i.exec(value.trim())
  if (columnRange) return validateProtectionRange({ startRow: 0, endRow: MAX_ROW_INDEX,
    startCol: columnIndex(columnRange[1]!), endCol: columnIndex(columnRange[2]!) })
  const rowRange = /^\$?([1-9]\d*):\$?([1-9]\d*)$/.exec(value.trim())
  if (rowRange) return validateProtectionRange({ startRow: Number(rowRange[1]) - 1, endRow: Number(rowRange[2]) - 1,
    startCol: 0, endCol: MAX_COLUMN_INDEX })
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i.exec(value.trim())
  if (!match) throw new TypeError('请输入有效的单元格区域，例如 A1 或 A1:B4。')
  const firstColumn = columnIndex(match[1]!)
  const firstRow = Number(match[2]) - 1
  const lastColumn = match[3] ? columnIndex(match[3]) : firstColumn
  const lastRow = match[4] ? Number(match[4]) - 1 : firstRow
  if (firstColumn > lastColumn || firstRow > lastRow) throw new RangeError('保护区域必须从左上角延伸到右下角。')
  return validateProtectionRange({ startRow: firstRow, startCol: firstColumn, endRow: lastRow, endCol: lastColumn })
}

/** Keep disjoint areas disjoint; a bounding rectangle would protect the gaps. */
export function normalizeProtectionRanges(ranges: readonly CellRange[]): CellRange[] {
  if (!Array.isArray(ranges) || !ranges.length || ranges.length > 16_384 || Object.keys(ranges).length !== ranges.length) {
    throw new RangeError('请选择 1 至 16384 个有效的保护区域。')
  }
  const seen = new Set<string>(), result: CellRange[] = []
  for (const range of ranges) {
    const next = validateProtectionRange(range)
    const key = `${next.startRow}:${next.startCol}:${next.endRow}:${next.endCol}`
    if (!seen.has(key)) { seen.add(key); result.push(next) }
  }
  return result
}

export function parseProtectionRanges(value: string, sheetName?: string): CellRange[] {
  return parseAreas(value, sheetName)
}

/** Expand axis references against this worksheet only. Keep general import normalization unchanged. */
export function protectionDraftRanges(value: string, sheet: SpreadsheetSheet, ruleId?: string): CellRange[] {
  const ranges = parseAreas(value, sheet.name, sheet)
  assertProtectionRangesAvailable(sheet, ranges, ruleId)
  return ranges
}

function parseAreas(value: string, sheetName?: string, sheet?: SpreadsheetSheet): CellRange[] {
  if (typeof value !== 'string' || !value.trim() || value.length > 262_144) throw new TypeError('请输入有效的保护区域。')
  const parts: string[] = [], ranges: CellRange[] = []
  let start = 0, quoted = false
  for (let index = 0; index < value.length; index++) {
    if (value[index] === "'") {
      if (quoted && value[index + 1] === "'") index++
      else quoted = !quoted
    } else if (!quoted && /[,;\r\n]/.test(value[index]!)) {
      const part = value.slice(start, index).trim()
      if (part) parts.push(part)
      start = index + 1
    }
  }
  if (quoted) throw new TypeError('保护区域中的工作表名称引号不完整。')
  const last = value.slice(start).trim()
  if (last) parts.push(last)
  const append = (text: string) => {
    const range = parseProtectionRange(text)
    if (sheet) {
      if (/^\$?[A-Z]{1,3}:/i.test(text)) range.endRow = (sheet.rowCount ?? MAX_ROW_INDEX + 1) - 1
      if (/^\$?[1-9]\d*:/.test(text)) range.endCol = (sheet.columnCount ?? MAX_COLUMN_INDEX + 1) - 1
    }
    ranges.push(range)
  }
  for (const part of parts) {
    const separator = part.lastIndexOf('!')
    if (separator < 0) { append(part); continue }
    const referenceName = part.slice(0, separator).trim()
    const name = referenceName.startsWith("'") && referenceName.endsWith("'")
      ? referenceName.slice(1, -1).replace(/''/g, "'") : referenceName
    if (!sheetName || name !== sheetName) throw new RangeError('保护区域必须位于当前工作表。')
    append(part.slice(separator + 1).trim())
  }
  const normalized = normalizeProtectionRanges(ranges)
  if (sheet && normalized.length !== ranges.length) throw new Error('范围不能重叠')
  return normalized
}

export function formatProtectionRange(range: CellRange): string {
  const first = `${columnLabel(range.startCol)}${range.startRow + 1}`
  const last = `${columnLabel(range.endCol)}${range.endRow + 1}`
  return first === last ? first : `${first}:${last}`
}

export function createSheetRangeProtectionRule(
  draft: SheetRangeProtectionDraft,
  ranges: readonly CellRange[],
  ownerUserId: string,
): SheetRangeProtectionRule {
  return validateSheetRangeProtectionRule({
    id: draft.id?.trim() || crypto.randomUUID(),
    permissionId: draft.permissionId?.trim() || crypto.randomUUID(),
    ranges: [...ranges],
    description: draft.description ?? '',
    ownerUserId,
    allowedUserIds: draft.allowedUserIds ?? [],
    editState: draft.editState,
    viewState: draft.viewState ?? 'othersCanView',
    metadata: draft.metadata,
  })
}

export function validateSheetRangeProtectionRule(rule: SheetRangeProtectionRule): SheetRangeProtectionRule {
  if (!rule || typeof rule.id !== 'string' || !rule.id.trim() || typeof rule.permissionId !== 'string' || !rule.permissionId.trim()
    || typeof rule.ownerUserId !== 'string' || !rule.ownerUserId.trim()) throw new TypeError('保护规则不完整。')
  if (rule.editState !== 'onlyMe' && rule.editState !== 'designedUserCanEdit') throw new TypeError('范围编辑权限无效。')
  if (rule.viewState !== 'othersCanView' && rule.viewState !== 'noOneElseCanView') throw new TypeError('范围查看权限无效。')
  if (rule.description !== undefined && typeof rule.description !== 'string') throw new TypeError('保护说明必须是文本。')
  const description = rule.description?.trim()
  if (description && description.length > 255) throw new RangeError('保护说明不能超过 255 个字符。')
  if (!Array.isArray(rule.allowedUserIds) || rule.allowedUserIds.some(userId => typeof userId !== 'string')) {
    throw new TypeError('允许编辑的用户必须是用户 ID 列表。')
  }
  const allowedUserIds = [...new Set(rule.allowedUserIds.map(userId => userId.trim()).filter(Boolean))]
  if (allowedUserIds.some(userId => userId.length > 255)) throw new RangeError('用户 ID 不能超过 255 个字符。')
  if (rule.editState === 'designedUserCanEdit' && !allowedUserIds.length) throw new RangeError('请至少填写一个允许编辑的用户 ID。')
  if (rule.metadata !== undefined && (!rule.metadata || typeof rule.metadata !== 'object' || Array.isArray(rule.metadata))) throw new TypeError('保护规则扩展必须是数据对象。')
  return { ...rule, id: rule.id.trim(), permissionId: rule.permissionId.trim(), ownerUserId: rule.ownerUserId.trim(),
    description, ranges: normalizeProtectionRanges(rule.ranges), allowedUserIds,
    ...(rule.metadata === undefined ? {} : { metadata: { ...rule.metadata } }) }
}

export function assertProtectionRangesAvailable(sheet: Pick<SpreadsheetSheet, 'rangeProtectionRules'> & SheetWorksheetProtectionState,
  ranges: readonly CellRange[], ruleId?: string): void {
  const proposed = normalizeProtectionRanges(ranges)
  const existingRule = ruleId ? sheet.rangeProtectionRules?.find(rule => rule.id === ruleId) : undefined
  if (!existingRule && sheet.worksheetProtection) throw new Error('该工作表已有整表保护，不能再创建范围保护。')
  const existing = (sheet.rangeProtectionRules ?? []).filter(rule => rule.id !== ruleId)
    .flatMap(rule => rule.ranges.map(validateProtectionRange))
  if (protectionRangesConflict(proposed, existing)) throw new Error('保护区域不能彼此相交，也不能与其他保护规则相交。')
}

export function assertRangeProtectionChanges(before: { sheets: SpreadsheetSheet[] }, after: { sheets: SpreadsheetSheet[] }, userId: string): void {
  for (const sheet of before.sheets) {
    const next = after.sheets.find(candidate => candidate.id === sheet.id)
    for (const rule of sheet.rangeProtectionRules ?? []) {
      const updated = next?.rangeProtectionRules?.find(candidate => candidate.id === rule.id)
      if (JSON.stringify(rule) !== JSON.stringify(updated) && rule.ownerUserId !== userId) {
        throw new Error('只有保护规则创建者可以修改或移除该规则。')
      }
    }
  }
  for (const sheet of after.sheets) {
    const previous = before.sheets.find(candidate => candidate.id === sheet.id)
    const ids = new Set<string>()
    for (const rule of sheet.rangeProtectionRules ?? []) {
      if (ids.has(rule.id)) throw new TypeError('同一工作表的保护规则 ID 不能重复。')
      ids.add(rule.id)
      const original = previous?.rangeProtectionRules?.find(candidate => candidate.id === rule.id)
      if (JSON.stringify(rule) === JSON.stringify(original)) continue
      const normalized = validateSheetRangeProtectionRule(rule)
      if (normalized.ownerUserId !== userId) throw new Error('保护规则创建者必须是当前用户。')
      if (!original && sheet.worksheetProtection) throw new Error('该工作表已有整表保护，不能再创建范围保护。')
      assertProtectionRangesAvailable(sheet, normalized.ranges, normalized.id)
      Object.assign(rule, normalized)
    }
  }
}

export function canEditProtectedRanges(
  sheet: Pick<SpreadsheetSheet, 'rangeProtectionRules'>,
  ranges: readonly CellRange[],
  userId: string,
): boolean {
  const rules = sheet.rangeProtectionRules ?? []
  return rules.every(rule => !rule.ranges.some(protectedRange => ranges.some(range => rangesIntersect(protectedRange, range))) ||
    rule.ownerUserId === userId || (rule.editState === 'designedUserCanEdit' && rule.allowedUserIds.includes(userId)))
}

export function canEditWorksheetProtection(
  sheet: SheetWorksheetProtectionState,
  userId: string,
): boolean {
  const rule = sheet.worksheetProtection
  if (!rule) return true
  return rule.ownerUserId === userId || (rule.editState === 'designedUserCanEdit' && rule.allowedUserIds.includes(userId))
}

export function canViewWorksheetProtection(
  sheet: SheetWorksheetProtectionState,
  userId: string,
): boolean {
  const rule = sheet.worksheetProtection
  return !rule || rule.viewState !== 'noOneElseCanView' || rule.ownerUserId === userId ||
    (rule.editState === 'designedUserCanEdit' && rule.allowedUserIds.includes(userId))
}

export function canViewProtectedRanges(
  sheet: Pick<SpreadsheetSheet, 'rangeProtectionRules'>,
  ranges: readonly CellRange[],
  userId: string,
): boolean {
  return (sheet.rangeProtectionRules ?? []).every(rule => rule.viewState !== 'noOneElseCanView'
    || !rule.ranges.some(protectedRange => ranges.some(range => rangesIntersect(protectedRange, range)))
    || rule.ownerUserId === userId || (rule.editState === 'designedUserCanEdit' && rule.allowedUserIds.includes(userId)))
}

export function createWorksheetProtectionRule(
  input: Omit<SheetWorksheetProtectionRule, 'id' | 'permissionId' | 'unitType' | 'ownerUserId'>,
  ownerUserId: string,
): SheetWorksheetProtectionRule {
  return validateWorksheetProtectionRule({
    ...input,
    id: crypto.randomUUID(),
    permissionId: crypto.randomUUID(),
    unitType: 'worksheet',
    ownerUserId,
  })
}

export function validateWorksheetProtectionRule(
  rule: SheetWorksheetProtectionRule,
): SheetWorksheetProtectionRule {
  if (!rule || typeof rule.id !== 'string' || !rule.id.trim() ||
      typeof rule.permissionId !== 'string' || !rule.permissionId.trim() || rule.unitType !== 'worksheet' ||
      typeof rule.ownerUserId !== 'string' || !rule.ownerUserId.trim()) {
    throw new TypeError('工作表保护规则不完整。')
  }
  if (rule.editState !== 'onlyMe' && rule.editState !== 'designedUserCanEdit') throw new TypeError('工作表编辑权限无效。')
  if (rule.viewState !== 'othersCanView' && rule.viewState !== 'noOneElseCanView') throw new TypeError('工作表查看权限无效。')
  if (rule.description !== undefined && typeof rule.description !== 'string') throw new TypeError('保护说明必须是文本。')
  const description = rule.description?.trim()
  if (description && description.length > 255) throw new RangeError('保护说明不能超过 255 个字符。')
  if (!Array.isArray(rule.allowedUserIds) || rule.allowedUserIds.some(userId => typeof userId !== 'string')) {
    throw new TypeError('允许编辑的用户必须是用户 ID 列表。')
  }
  const allowedUserIds = [...new Set(rule.allowedUserIds.map(userId => userId.trim()).filter(Boolean))]
  if (allowedUserIds.some(userId => userId.length > 255)) throw new RangeError('用户 ID 不能超过 255 个字符。')
  if (rule.editState === 'designedUserCanEdit' && !allowedUserIds.length) throw new RangeError('请至少填写一个允许编辑的用户 ID。')
  return { ...rule, id: rule.id.trim(), permissionId: rule.permissionId.trim(), ownerUserId: rule.ownerUserId.trim(), description, allowedUserIds }
}

export function setWorksheetProtectionRule(sheet: SpreadsheetSheet, rule: SheetWorksheetProtectionRule): void {
  sheet.worksheetProtection = validateWorksheetProtectionRule(rule)
}

export function assertWorksheetProtectionChanges(before: { sheets: SpreadsheetSheet[] }, after: { sheets: SpreadsheetSheet[] }, userId: string): void {
  for (const sheet of before.sheets) {
    const next = after.sheets.find(candidate => candidate.id === sheet.id)
    if (sheet.worksheetProtection && JSON.stringify(sheet.worksheetProtection) !== JSON.stringify(next?.worksheetProtection) &&
        sheet.worksheetProtection.ownerUserId !== userId) {
      throw new Error('只有工作表保护创建者可以修改或移除该保护。')
    }
    if (!canEditWorksheetProtection(sheet, userId)) {
      const { worksheetProtection: _beforeRule, ...previousContent } = sheet
      const { worksheetProtection: _afterRule, ...nextContent } = next ?? {}
      if (JSON.stringify(previousContent) !== JSON.stringify(nextContent)) throw new Error('该工作表受保护，当前用户没有编辑权限。')
    }
  }
  for (const sheet of after.sheets) {
    if (!sheet.worksheetProtection) continue
    const previous = before.sheets.find(candidate => candidate.id === sheet.id)?.worksheetProtection
    if (JSON.stringify(previous) === JSON.stringify(sheet.worksheetProtection)) continue
    const rule = validateWorksheetProtectionRule(sheet.worksheetProtection)
    if (rule.ownerUserId !== userId) throw new Error('工作表保护创建者必须是当前用户。')
    sheet.worksheetProtection = rule
  }
}

export function setSheetRangeProtectionRule(sheet: SpreadsheetSheet, rule: SheetRangeProtectionRule): void {
  const existing = sheet.rangeProtectionRules ?? []
  const normalized = validateSheetRangeProtectionRule(rule)
  assertProtectionRangesAvailable(sheet, normalized.ranges, normalized.id)
  const index = existing.findIndex(item => item.id === normalized.id)
  sheet.rangeProtectionRules = index < 0 ? [...existing, cloneRule(normalized)]
    : existing.map((item, position) => position === index ? cloneRule(normalized) : item)
}

export function removeSheetRangeProtectionRule(sheet: SpreadsheetSheet, ruleId: string, userId: string): boolean {
  const existing = sheet.rangeProtectionRules ?? []
  const rule = existing.find(item => item.id === ruleId)
  if (!rule) return false
  if (rule.ownerUserId !== userId) throw new Error('只有保护规则创建者可以移除该规则。')
  sheet.rangeProtectionRules = existing.filter(item => item.id !== ruleId)
  return true
}

export function formatProtectionUserIds(value: string): string[] {
  return [...new Set(value.split(/[\s,;]+/).map(userId => userId.trim()).filter(Boolean))]
}

function validateProtectionRange(range: CellRange): CellRange {
  if (!range || typeof range !== 'object' || ![range.startRow, range.startCol, range.endRow, range.endCol].every(Number.isInteger) ||
      range.startRow < 0 || range.startCol < 0 || range.endRow < range.startRow || range.endCol < range.startCol ||
      range.endRow > MAX_ROW_INDEX || range.endCol > MAX_COLUMN_INDEX) {
    throw new RangeError('保护区域超出有效工作表范围。')
  }
  return { startRow: range.startRow, endRow: range.endRow, startCol: range.startCol, endCol: range.endCol }
}

function rangesIntersect(left: CellRange, right: CellRange): boolean {
  return left.startRow <= right.endRow && left.endRow >= right.startRow &&
    left.startCol <= right.endCol && left.endCol >= right.startCol
}

function columnIndex(value: string): number {
  let index = 0
  for (const character of value.toUpperCase()) index = index * 26 + character.charCodeAt(0) - 64
  if (index < 1 || index > MAX_COLUMN_INDEX + 1) throw new RangeError('列地址超出工作表范围。')
  return index - 1
}

function columnLabel(index: number): string {
  let label = '', cursor = index
  while (cursor >= 0) {
    label = String.fromCharCode(cursor % 26 + 65) + label
    cursor = Math.floor(cursor / 26) - 1
  }
  return label
}

function cloneRule(rule: SheetRangeProtectionRule): SheetRangeProtectionRule {
  return { ...rule, ranges: rule.ranges.map(range => ({ ...range })), allowedUserIds: [...rule.allowedUserIds], metadata: rule.metadata ? { ...rule.metadata } : undefined }
}
