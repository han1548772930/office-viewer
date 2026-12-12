import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { sheetLayerTypeNames } from '../../i18n/sheets/locales/layer-types.ts'
import type { SheetDrawingObjectEntry, SheetDrawingPropertiesPatch } from './sheet-drawing-properties.ts'

export type SheetLayerFilter = 'all' | 'hidden' | 'locked'
export type SheetLayerSection = 'floating' | 'canvas'
export function layerKey(ref: SheetDrawingRef) { return JSON.stringify([ref.kind, ref.id]) }
/** Number the full authorized front-to-back list before filtering or splitting sections. */
export function sheetLayerDisplayName(entry: SheetDrawingObjectEntry, index: number, locale = 'zh-CN') {
  const names = sheetLayerTypeNames[locale] ?? sheetLayerTypeNames['en-US']!
  const kind = entry.ref.kind
  const type = kind === 'shape' ? names[entry.shapeType ?? 'shape']
    : kind === 'slicer' || kind === 'timeline' ? entry.label : names[kind]
  return entry.name?.trim() || `${type} ${index + 1}`
}
export function sheetLayerTextPatch(entry: SheetDrawingObjectEntry, field: 'name' | 'description',
  text: string, displayName: string): SheetDrawingPropertiesPatch | undefined {
  const value = text.trim()
  if (value === (field === 'name' ? displayName : entry.description ?? '')) return
  if (!value && entry[field] == null) return
  // Slicer names are validated separately. An empty string must still pass their validator.
  const requiredName = field === 'name' && (entry.ref.kind === 'slicer' || entry.ref.kind === 'timeline')
  return { [field]: value || (requiredName ? '' : null) }
}
function sectionOf(entry: SheetDrawingObjectEntry): SheetLayerSection {
  return entry.ref.kind === 'chart' ? 'floating' : 'canvas'
}

/** Filtering and collapsing affect rows only. Details, arrangement and bulk commands use the original order. */
export function sheetLayerPanel(entries: readonly SheetDrawingObjectEntry[], selected: readonly SheetDrawingRef[],
  query: string, filter: SheetLayerFilter, focused?: string, locale = 'zh-CN') {
  const keys = new Set(selected.map(layerKey))
  // Selection order comes from the workbook. Display order changes when arranging layers.
  const byKey = new Map(entries.map(entry => [layerKey(entry.ref), entry] as const))
  let current = focused && keys.has(focused) ? byKey.get(focused) : undefined
  for (let i = selected.length - 1; !current && i >= 0; i--) current = byKey.get(layerKey(selected[i]!))
  const needle = query.trim().toLocaleLowerCase()
  const rows: Record<SheetLayerSection, SheetDrawingObjectEntry[]> = { floating: [], canvas: [] }
  const enabled = entries.filter(entry => entry.available)
  const siblings: SheetDrawingObjectEntry[] = []
  const parents: string[] = []
  const parentKeys = new Map<SheetDrawingObjectEntry, string | undefined>()
  const names = new Map<string, string>()
  for (const [index, entry] of entries.entries()) {
    const name = sheetLayerDisplayName(entry, index, locale)
    names.set(layerKey(entry.ref), name)
    parents.length = entry.depth
    parentKeys.set(entry, parents[entry.depth - 1])
    parents.push(layerKey(entry.ref))
    if (filter === 'hidden' && entry.visible !== false || filter === 'locked' && entry.selectable !== false) continue
    if (needle && ![name, entry.description ?? ''].some(text => text.toLocaleLowerCase().includes(needle))) continue
    rows[sectionOf(entry)].push(entry)
  }
  const arrange = !!current && sectionOf(current) === 'canvas'
  if (current && arrange) {
    for (const entry of entries) {
      if (sectionOf(entry) === 'canvas' && parentKeys.get(entry) === parentKeys.get(current)) siblings.push(entry)
    }
  }
  const index = current ? siblings.indexOf(current) : -1
  const sections = (['floating', 'canvas'] as const).filter(id => rows[id].length).map(id => ({ id, rows: rows[id] }))
  return { names, sections, showHeaders: rows.floating.length > 0, keys, current, arrange,
    forward: !!current?.available && index > 0, backward: !!current?.available && index >= 0 && index < siblings.length - 1,
    enabled, allVisible: enabled.length > 0 && enabled.every(entry => entry.visible !== false),
    allLocked: enabled.length > 0 && enabled.every(entry => entry.selectable === false) }
}
