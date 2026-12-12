import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import type { SheetDrawingObjectEntry } from './sheet-drawing-properties.ts'

export type SheetLayerFilter = 'all' | 'hidden' | 'locked'
export type SheetLayerSection = 'floating' | 'canvas'
export function layerKey(ref: SheetDrawingRef) { return JSON.stringify([ref.kind, ref.id]) }
function sectionOf(entry: SheetDrawingObjectEntry): SheetLayerSection {
  return entry.ref.kind === 'chart' ? 'floating' : 'canvas'
}

/** Filtering and collapsing affect rows only. Details, arrangement and bulk commands use the original order. */
export function sheetLayerPanel(entries: readonly SheetDrawingObjectEntry[], selected: readonly SheetDrawingRef[],
  query: string, filter: SheetLayerFilter, focused?: string) {
  const keys = new Set(selected.map(layerKey))
  const current = entries.find(entry => layerKey(entry.ref) === focused) ?? entries.find(entry => keys.has(layerKey(entry.ref)))
  const needle = query.trim().toLocaleLowerCase()
  const rows: Record<SheetLayerSection, SheetDrawingObjectEntry[]> = { floating: [], canvas: [] }
  const enabled = entries.filter(entry => entry.available)
  const siblings: SheetDrawingObjectEntry[] = []
  const parents: string[] = []
  const parentKeys = new Map<SheetDrawingObjectEntry, string | undefined>()
  for (const entry of entries) {
    parents.length = entry.depth
    parentKeys.set(entry, parents[entry.depth - 1])
    parents.push(layerKey(entry.ref))
    if (filter === 'hidden' && entry.visible !== false || filter === 'locked' && entry.selectable !== false) continue
    if (needle && ![entry.name || entry.ref.id, entry.description ?? ''].some(text => text.toLocaleLowerCase().includes(needle))) continue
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
  return { sections, showHeaders: rows.floating.length > 0, keys, current, arrange,
    forward: !!current?.available && index > 0, backward: !!current?.available && index >= 0 && index < siblings.length - 1,
    enabled, allVisible: enabled.length > 0 && enabled.every(entry => entry.visible !== false),
    allLocked: enabled.length > 0 && enabled.every(entry => entry.selectable === false) }
}
