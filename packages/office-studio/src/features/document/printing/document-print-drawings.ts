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
import { documentDrawingInstanceKey } from '../layout/document-drawing-group-layout'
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

/** Copy before awaiting fonts/layout. Logical roots may omit an occurrence,
 * but an occurrence can only narrow an explicitly selected top-level root. */
export function snapshotDocumentPrintInstances(roots: ReadonlySet<string>, input: DocumentPrintOptions['drawingInstances'],
  currentPage?: number): DocumentPrintOptions['drawingInstances'] {
  if (input === undefined) return
  if (!input || !Number.isSafeInteger(input.size) || input.size < 0 || input.size > roots.size
    || typeof input[Symbol.iterator] !== 'function') invalid()
  const captured = new Map<string, { page: number; key?: string }>()
  for (const entry of input) {
    if (!Array.isArray(entry) || entry.length !== 2) invalid()
    const [root, value] = entry
    if (!roots.has(root) || captured.has(root) || !value || typeof value !== 'object' || Array.isArray(value)
      || Object.keys(value).some(field => field !== 'key' && field !== 'page')) invalid()
    const { page, key } = value
    if (!Number.isSafeInteger(page) || page < 0 || currentPage !== undefined && page !== currentPage - 1) invalid()
    if (key !== undefined) {
      const prefix = root.startsWith('group:') ? '' : root + ':'
      if (typeof key !== 'string' || !key.startsWith(prefix)) invalid()
      let address: unknown
      try { address = JSON.parse(key.slice(prefix.length)) } catch { invalid() }
      if (!Array.isArray(address) || address[0] !== page || address.length !== (root.startsWith('image:') ? 10 : 11)) invalid()
    }
    captured.set(root, key === undefined ? { page } : { page, key })
  }
  if (captured.size !== input.size) invalid()
  return captured.size ? captured : undefined
}

/** Validate roots on the full author model. Linked headers identify their original owner. */
export function documentPrintDrawings(source: DocumentModel, refs: readonly DocumentDrawingRef[], host?: DocumentAuxiliaryBlockHost, requested?: DocumentPrintOptions['drawingInstances'], currentPage?: number) {
  if (!Array.isArray(refs) || !refs.length) invalid()
  const sourceHost = host && resolveDocumentBlockHost(source, host).sourceHost
  const owners = documentDrawingLeafOwners(source), properties = documentDrawingEffectiveProperties(source)
  const graph = source.drawingState && indexDrawingState(readDrawingState(source.drawingState))
  const roots = new Set<string>(), visibleLeaves = new Set<string>()
  for (const ref of refs) {
    if (!ref || !['image', 'shape', 'chart', 'group'].includes(ref.kind) || typeof ref.id !== 'string' || !ref.id.trim()) invalid()
    const key = drawingRefKey(ref)
    if (roots.has(key) || graph?.parents.get(key) || properties.get(key)?.visible !== true) invalid()
    roots.add(key)
    const before = visibleLeaves.size
    for (const member of graph ? drawingDescendants(graph, [ref]) : [ref]) {
      if (member.kind === 'group') continue
      const id = drawingRefKey(member), owner = owners.get(id)
      if (!owner || !sameDocumentBlockHost(owner.host, sourceHost)) invalid()
      if (properties.get(id)?.visible) visibleLeaves.add(id)
    }
    if (visibleLeaves.size === before) invalid()
  }
  const instances = snapshotDocumentPrintInstances(roots, requested, host && host.kind !== 'note' ? currentPage : undefined)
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
      if (!visibleLeaves.has(id) || !roots.has(root)) return false
      const preferred = instances?.get(root)
      if (!preferred) return true
      return preferred.page === image.page && (preferred.key === undefined || preferred.key ===
        (image.drawingGroupId ? image.groupInstanceKey : documentImageInstanceKey(image)))
    },
    assertPlaced(layout: DocumentLayout) {
      const remaining = new Set(visibleLeaves)
      for (const content of [...layout.pageContent, ...layout.auxiliaryContent ?? [], ...layout.noteDecorations ?? []]) {
        for (const image of content.images) {
          const id = 'image:' + image.blockId
          const root = image.drawingGroupId ? 'group:' + image.drawingGroupId : id
          if (!remaining.delete(id) && instances?.get(root)?.key !== undefined) invalid()
        }
      }
      for (const { shape } of documentLayoutShapes(layout)) remaining.delete('shape:' + shape.id)
      for (const { chart } of documentLayoutCharts(layout)) remaining.delete('chart:' + chart.id)
      if (remaining.size) throw new DocumentPrintError('DOC_PRINT_EMPTY_SELECTION', '选中的绘图未完整排入当前打印区域。')
    },
  }
}
