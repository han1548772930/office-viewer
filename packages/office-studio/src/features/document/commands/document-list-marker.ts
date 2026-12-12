import type { DocumentBlock } from '../../../domain/model'
import { blockListPreset, presetNumberingDefinition } from '../model/document-lists'
import { blockNumberingDefinition, cloneNumberingDefinition, numberingRecord } from '../model/document-numbering'

export type DocumentListMarkerMode = 'item' | 'level' | 'list'
export type DocumentListGlyphType = 2 | 3 | 4 | 5 | 6 | 7
export type DocumentListMarkerCommand = { mode?: DocumentListMarkerMode; markerBlockId?: string } & (
  | { id: 'docs-list.command.set-glyph-type'; glyphType: DocumentListGlyphType }
  | { id: 'docs-list.command.set-glyph-symbol'; symbol: string }
  | { id: 'docs-list.command.set-prefix-suffix'; prefix: string; suffix: string }
  | { id: 'docs-list.command.promote' | 'docs-list.command.demote' }
)

const formats = { 2: 'decimal', 3: 'decimalZero', 4: 'upperLetter', 5: 'lowerLetter', 6: 'upperRoman', 7: 'lowerRoman' } as const
export const documentListMarkerTypes = [
  { label: '1', value: 2 }, { label: 'A', value: 4 }, { label: 'a', value: 5 }, { label: 'I', value: 6 }, { label: 'i', value: 7 },
] as const
export const documentListMarkerSymbols = ['●', '○', '■', '➢', '★'] as const

function validText(value: unknown): value is string {
  return typeof value === 'string' && !/[\u0000-\u001f\ufffe\uffff]/u.test(value)
}
export function documentListMarkerCommand(id: string, params: unknown): DocumentListMarkerCommand | undefined {
  if (params !== undefined && (!params || typeof params !== 'object' || Array.isArray(params))) return
  const { mode = 'list', glyphType, symbol, prefix, suffix, markerBlockId } = (params ?? {}) as Record<string, unknown>
  if (markerBlockId !== undefined && (typeof markerBlockId !== 'string' || !markerBlockId)) return
  const target = markerBlockId === undefined ? {} : { markerBlockId }
  if (mode !== 'level' && mode !== 'list' && mode !== 'item') return
  if (id === 'docs-list.command.set-glyph-type' && typeof glyphType === 'number' && Object.hasOwn(formats, glyphType)) return { id, ...target, mode, glyphType: glyphType as DocumentListGlyphType }
  if (id === 'docs-list.command.set-glyph-symbol' && validText(symbol) && symbol.length) return { id, ...target, mode, symbol }
  if (id === 'docs-list.command.set-prefix-suffix' && validText(prefix) && validText(suffix)) return { id, ...target, mode, prefix, suffix }
  if (id === 'docs-list.command.promote' || id === 'docs-list.command.demote') return { id, ...target, mode }
}

/** Keep counter identity and native restart data. Each affected paragraph receives
 * an independent level override, leaving the shared abstract definition intact. */
export function documentListMarkerDefinition(block: DocumentBlock, command: DocumentListMarkerCommand, slots: ReadonlySet<number>) {
  const preset = blockListPreset(block)
  const source = blockNumberingDefinition(block) ?? (preset && presetNumberingDefinition(preset))
  if (!source) throw new RangeError('列表缺少可编辑的编号定义。')
  const definition = cloneNumberingDefinition(source)
  const overrides = Array.isArray(definition.instance.levelOverrides) ? definition.instance.levelOverrides.map(numberingRecord) : []
  for (const level of definition.levels) {
    if (!slots.has(level.ilvl)) continue
    const placeholder = `%${level.ilvl + 1}`
    if (command.id === 'docs-list.command.set-prefix-suffix') {
      if (level.format === 'bullet' || level.pictureBullet || level.pictureBulletId !== undefined) continue
      level.text = command.prefix + placeholder + command.suffix
    } else if (command.id === 'docs-list.command.set-glyph-type' || command.id === 'docs-list.command.set-glyph-symbol') {
      if (command.id === 'docs-list.command.set-glyph-symbol') {
        level.format = 'bullet'
        level.text = command.symbol
      } else {
        if (level.format === 'bullet' || level.pictureBullet || level.pictureBulletId !== undefined || !level.text?.includes(placeholder)) level.text = placeholder
        level.format = formats[command.glyphType]
        level.isLgl = false
      }
      delete level.pictureBullet
      delete level.pictureBulletId
      delete level.customFormat
      delete level.minimumDigits
    }
    const index = overrides.findIndex(value => value.ilvl === level.ilvl)
    const updated: Record<string, unknown> = { ...level }
    // A missing key inherits the abstract value during DOCX export. Persist explicit
    // clears on this instance, including when a later edit only changes the suffix.
    const base = Array.isArray(definition.abstract.levels)
      ? definition.abstract.levels.map(numberingRecord).find(value => value.ilvl === level.ilvl) : undefined
    for (const key of ['pictureBullet', 'pictureBulletId', 'customFormat', 'minimumDigits'] as const) {
      if (level[key] === undefined && (base?.[key] != null || overrides[index]?.[key] === null)) updated[key] = null
    }
    // startOverride belongs to the instance's first use, not every nested restart.
    const originalStart = overrides[index]?.start
    if (typeof originalStart === 'number') updated.start = originalStart
    else delete updated.start
    if (index < 0) overrides.push(updated)
    else overrides[index] = updated
  }
  definition.instance.levelOverrides = overrides
  return definition
}

export const DOCUMENT_LIST_SELECT_COMMAND = 'docs-list.command.select'
export interface DocumentListRangeRequest {
  markerBlockId: string
  mode?: DocumentListMarkerMode
}
export interface DocumentListStartCommand {
  id: 'docs-list.command.set-start-number'
  markerBlockId?: string
  startNumber?: number
  restartFromPrevious?: boolean
}
export function documentListStartCommand(params: unknown): DocumentListStartCommand | undefined {
  if (!params || typeof params !== 'object' || Array.isArray(params)) return
  const { startNumber, restartFromPrevious, markerBlockId } = params as Record<string, unknown>
  if (markerBlockId !== undefined && (typeof markerBlockId !== 'string' || !markerBlockId)) return
  if (restartFromPrevious !== undefined && typeof restartFromPrevious !== 'boolean') return
  if (startNumber !== undefined && (typeof startNumber !== 'number' || !Number.isSafeInteger(startNumber) || startNumber > 2147483647)) return
  if (startNumber === undefined && restartFromPrevious !== true) return
  return { id: 'docs-list.command.set-start-number', ...(markerBlockId === undefined ? {} : { markerBlockId }),
    ...(restartFromPrevious ? { restartFromPrevious: true } : { startNumber: Math.max(1, startNumber as number) }) }
}
