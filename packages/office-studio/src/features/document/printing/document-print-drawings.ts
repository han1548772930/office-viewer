import { DocDrawingKind, DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import { drawingDescendants, drawingRefKey, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import type { DocumentLayout, LayoutGlyph, LayoutLine, LayoutImage } from '../layout/document-layout-types'
import { documentLayoutShapes } from '../layout/document-shape-layout'
import { documentLayoutCharts } from '../layout/document-chart-layout'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { resolveDocumentBlockHost } from '../services/document-block-host'
import { documentDrawingEffectiveProperties, documentDrawingLeafOwners } from '../shapes/document-drawing-state'
import { documentImageInstanceKey } from '../layout/document-image-layout'
import { documentDrawingInstanceKey, documentLayoutGroupInstances } from '../layout/document-drawing-group-layout'
import { DocumentPrintError, type DocumentPrintOptions } from './document-print-task'

function invalid(): never {
  throw new DocumentPrintError('DOC_PRINT_INVALID_SELECTION', '请选择同一内容区中的可见绘图或完整组合。')
}

/** Keys match the canvas selection layer. A stale occurrence must never select
 * a different repeated header simply because the author id still exists. */
export function matchesDocumentPrintDrawingInstance(instances: DocumentPrintOptions['drawingInstances'],
  root: string, line: LayoutLine, glyph: LayoutGlyph): boolean {
  const preferred = instances?.get(root)
  if (!preferred) return true
  if (line.page !== preferred.page) return false
  const key = documentDrawingInstanceKey(line, glyph)
  return preferred.key === undefined || preferred.key === (root.startsWith('group:') ? key : `${root}:${key}`)
}

function isIndex(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0
}

/** Only accept keys issued by the layout. Null is the JSON encoding of an absent flow field. */
function assertOccurrenceKey(root: string, page: number, key: string): void {
  const prefix = root.startsWith('group:') ? '' : root + ':'
  if (typeof key !== 'string' || !key.startsWith(prefix)) invalid()
  let address: unknown
  try { address = JSON.parse(key.slice(prefix.length)) } catch { invalid() }
  if (!Array.isArray(address) || address[0] !== page || prefix + JSON.stringify(address) !== key) invalid()
  const optionalId = (id: unknown) => id === null || typeof id === 'string'
  const optionalIndex = (index: unknown) => index === null || isIndex(index)
  if (!optionalId(address[1]) || !optionalIndex(address[2]) || !optionalIndex(address[3])
    || !optionalId(address[4]) || typeof address[5] !== 'boolean' || !optionalId(address[6])) invalid()
  if (root.startsWith('image:')) {
    const [, , , , , , , table, start, end] = address
    if (address.length !== 10 || !optionalId(table) || !(start === null && end === null
      || isIndex(start) && isIndex(end) && end >= start)) invalid()
  } else if (address.length !== 11 || !optionalIndex(address[7]) || !isIndex(address[8])
    || !Number.isFinite(address[9]) || !Number.isFinite(address[10])) invalid()
}

/** Copy before awaiting fonts/layout. Logical roots may omit an occurrence,
 * but an occurrence can only narrow an explicitly selected top-level root. */
export function snapshotDocumentPrintInstances(roots: ReadonlySet<string>, input: DocumentPrintOptions['drawingInstances'],
  currentPage?: number): DocumentPrintOptions['drawingInstances'] {
  if (input === undefined) return
  if (!input || !Number.isSafeInteger(input.size) || input.size < 0 || input.size > roots.size
    || typeof input.get !== 'function' || typeof input.has !== 'function' || typeof input[Symbol.iterator] !== 'function') invalid()
  const expected = input.size
  const captured = new Map<string, { page: number; key?: string }>()
  for (const entry of input) {
    if (!Array.isArray(entry) || entry.length !== 2) invalid()
    const [root, value] = entry
    if (!roots.has(root) || captured.has(root) || !input.has(root) || !value || typeof value !== 'object' || Array.isArray(value)
      || Object.keys(value).some(field => field !== 'key' && field !== 'page')) invalid()
    const { page, key } = value
    if (!Number.isSafeInteger(page) || page < 0 || currentPage !== undefined && page !== currentPage - 1) invalid()
    const indexed = input.get(root)
    if (!indexed || indexed.page !== page || indexed.key !== key) invalid()
    if (key !== undefined) assertOccurrenceKey(root, page, key)
    captured.set(root, key === undefined ? { page } : { page, key })
  }
  if (captured.size !== expected || input.size !== expected) invalid()
  return captured.size ? captured : undefined
}

/** Freeze the selection before the print dialog can outlive the canvas selection. */
export function captureDocumentPrintDialogInstances(refs: readonly DocumentDrawingRef[],
  requested: DocumentPrintOptions['drawingInstances'], pageCount: number) {
  if (!isIndex(pageCount) || !pageCount) invalid()
  const roots = new Set(refs.map(ref => drawingRefKey(ref)))
  if (roots.size !== refs.length) invalid()
  const snapshot = snapshotDocumentPrintInstances(roots, requested)
  if (snapshot) for (const instance of snapshot.values()) if (instance.page >= pageCount) invalid()
  return snapshot
}

/** A repeated group must be complete at every printed anchor. A bitmap on
 * another column or page cannot supply a missing member of this occurrence. */
export function assertDocumentPrintPlacements(layout: DocumentLayout, visibleLeaves: ReadonlyMap<string, string>,
  instances: DocumentPrintOptions['drawingInstances']): void {
  const remaining = new Set(visibleLeaves.keys())
  const sizes = new Map<string, number>()
  for (const root of visibleLeaves.values()) sizes.set(root, (sizes.get(root) ?? 0) + 1)
  const copies = new Map<string, Map<string, { page: number; members: Set<string> }>>()
  for (const { group, line, glyph } of documentLayoutGroupInstances(layout)) {
    const root = 'group:' + group.id, key = documentDrawingInstanceKey(line, glyph)
    const entries = copies.get(root) ?? new Map<string, { page: number; members: Set<string> }>()
    if (!sizes.has(root) || entries.has(key) || !matchesDocumentPrintDrawingInstance(instances, root, line, glyph)) invalid()
    entries.set(key, { page: line.page, members: new Set() })
    copies.set(root, entries)
  }
  const place = (id: string, page: number, key: string | undefined, group?: string) => {
    const root = group ? 'group:' + group : id
    if (visibleLeaves.get(id) !== root) invalid()
    const expected = instances?.get(root)
    if (expected && (page !== expected.page || expected.key !== undefined && expected.key !== key)) invalid()
    if (group) {
      const copy = key && copies.get(root)?.get(key)
      if (!copy || copy.page !== page || copy.members.has(id)) invalid()
      copy.members.add(id)
    }
    if (!remaining.delete(id) && expected?.key !== undefined) invalid()
  }
  for (const content of [...layout.pageContent, ...layout.auxiliaryContent ?? [], ...layout.noteDecorations ?? []]) {
    for (const image of content.images) place('image:' + image.blockId, image.page,
      image.drawingGroupId ? image.groupInstanceKey : documentImageInstanceKey(image), image.drawingGroupId)
  }
  for (const { shape, line, glyph, key, drawingGroupId } of documentLayoutShapes(layout)) {
    place('shape:' + shape.id, line.page, drawingGroupId ? documentDrawingInstanceKey(line, glyph) : key, drawingGroupId)
  }
  for (const { chart, line, glyph, key, drawingGroupId } of documentLayoutCharts(layout)) {
    place('chart:' + chart.id, line.page, drawingGroupId ? documentDrawingInstanceKey(line, glyph) : key, drawingGroupId)
  }
  for (const [root, entries] of copies) for (const { members } of entries.values()) {
    if (members.size !== sizes.get(root)) invalid()
  }
  if (remaining.size) throw new DocumentPrintError('DOC_PRINT_EMPTY_SELECTION', '选中的绘图未完整排入当前打印区域。')
}

/** Validate roots on the full author model. Linked headers identify their original owner. */
export function documentPrintDrawings(source: DocumentModel, refs: readonly DocumentDrawingRef[], host?: DocumentAuxiliaryBlockHost, requested?: DocumentPrintOptions['drawingInstances'], currentPage?: number) {
  if (!Array.isArray(refs) || !refs.length) invalid()
  const sourceHost = host && resolveDocumentBlockHost(source, host).sourceHost
  const owners = documentDrawingLeafOwners(source), properties = documentDrawingEffectiveProperties(source)
  const graph = source.drawingState && indexDrawingState(readDrawingState(source.drawingState))
  const roots = new Set<string>(), visibleLeaves = new Map<string, string>()
  for (const ref of refs) {
    if (!ref || !['image', 'shape', 'chart', 'group'].includes(ref.kind) || typeof ref.id !== 'string' || !ref.id.trim()) invalid()
    const key = drawingRefKey(ref)
    if (roots.has(key) || graph?.parents.get(key) || properties.get(key)?.visible !== true) invalid()
    roots.add(key)
    const before = visibleLeaves.size
    for (const member of graph ? drawingDescendants(graph, [ref]) : [ref]) {
      if (member.kind === DocDrawingKind.Group) continue
      const id = drawingRefKey(member), owner = owners.get(id)
      if (!owner || !sameDocumentBlockHost(owner.host, sourceHost)) invalid()
      if (properties.get(id)?.visible) {
        if (visibleLeaves.has(id)) invalid()
        visibleLeaves.set(id, key)
      }
    }
    if (visibleLeaves.size === before) invalid()
  }
  const instances = snapshotDocumentPrintInstances(roots, requested, host && host.kind !== DocHostKind.Note ? currentPage : undefined)
  return {
    // Standalone images already have absolute rectangles. A group only needs its primary glyph.
    glyph(glyph: LayoutGlyph, line: LayoutLine): boolean {
      const group = glyph.imageAtom?.group ?? glyph.shapeAtom?.group ?? glyph.chartAtom?.group
      const key = glyph.shapeAtom ? 'shape:' + glyph.shapeAtom.shapeId : glyph.chartAtom ? 'chart:' + glyph.chartAtom.chartId
        : glyph.imageAtom ? 'image:' + glyph.imageAtom.imageId : undefined
      if (!key || (group ? key !== drawingRefKey(group.primaryRef) : !!glyph.imageAtom)) return false
      const root = group ? 'group:' + group.id : key
      return roots.has(root) && matchesDocumentPrintDrawingInstance(instances, root, line, glyph)
    },
    image(image: LayoutImage): boolean {
      const id = 'image:' + image.blockId, root = image.drawingGroupId ? 'group:' + image.drawingGroupId : id
      if (visibleLeaves.get(id) !== root) return false
      const preferred = instances?.get(root)
      if (!preferred) return true
      return preferred.page === image.page && (preferred.key === undefined || preferred.key ===
        (image.drawingGroupId ? image.groupInstanceKey : documentImageInstanceKey(image)))
    },
    assertPlaced(layout: DocumentLayout) {
      assertDocumentPrintPlacements(layout, visibleLeaves, instances)
    },
  }
}
