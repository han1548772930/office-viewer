import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import { cloneModel } from '../../../domain/serialization'
import { assertDrawingSelectionDisjoint, drawingDescendants, drawingRefKey, drawingSelection, indexDrawingState } from '../../drawing-groups/drawing-group-model'
import { documentChartPlaceholderIndex, documentChartPermissionTargets } from '../charts/document-chart-model'
import { documentImageEntries } from '../images/document-image-model'
import { setDocumentImageAtom } from '../images/document-image-atom'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { createParagraph, createRun, documentHtml } from '../model/document-model'
import { documentDrawingLeafOwners, normalizeDocumentDrawingState } from '../shapes/document-drawing-state'
import { documentShapePlaceholderIndex } from '../shapes/document-shape-anchors'
import { documentShapePermissionTargets } from '../shapes/document-shape-permissions'
import { permissionTargetsForImage, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentRichClipboardHtml } from './document-clipboard-payload'
import type { DocumentClipboardData } from './document-clipboard'
import { projectDocumentClipboardEmbeds } from './document-embedded-copy'

/** Resolve whole groups once and reject ancestor/descendant duplicates before
 * the clipboard or a cut transaction can observe a partial selection. */
function clipboardLeaves(model: DocumentModel, selection: readonly DocumentDrawingRef[]): DocumentDrawingRef[] {
  if (!Array.isArray(selection) || !selection.length || selection.length > 1000) throw new RangeError('复制绘图选择无效。')
  const owners = documentDrawingLeafOwners(model)
  const state = normalizeDocumentDrawingState(model.drawingState, model)
    ?? { version: 1 as const, revision: 0, groups: [], rootOrder: [...owners.values()].map(owner => owner.ref) }
  const graph = indexDrawingState(state)
  drawingSelection(graph, selection); assertDrawingSelectionDisjoint(graph, selection)
  const leaves: DocumentDrawingRef[] = []
  for (const ref of drawingDescendants(graph, selection)) {
    if (ref.kind === DocDrawingKind.Group) continue
    if (ref.kind !== DocDrawingKind.Shape && ref.kind !== DocDrawingKind.Image && ref.kind !== DocDrawingKind.Chart || !owners.has(drawingRefKey(ref))) throw new RangeError('复制绘图的真实对象已不存在。')
    leaves.push({ kind: ref.kind, id: ref.id })
  }
  if (!leaves.length || leaves.length > 1000) throw new RangeError('一次复制最多选择 1000 个绘图对象。')
  const host = owners.get(drawingRefKey(leaves[0]!))?.host
  if (leaves.some(ref => !sameDocumentBlockHost(owners.get(drawingRefKey(ref))?.host, host))) throw new RangeError('复制的绘图必须属于同一内容区。')
  return leaves
}

export function documentDrawingClipboardPermissions(model: DocumentModel, selection: readonly DocumentDrawingRef[],
  context: DocumentPermissionContext, hostEditable = true): { copy: boolean; cut: boolean } {
  try {
    const targets = clipboardLeaves(model, selection).flatMap(ref => ref.kind === DocDrawingKind.Shape ? documentShapePermissionTargets(model, ref.id)
      : ref.kind === DocDrawingKind.Chart ? documentChartPermissionTargets(model, ref.id) : permissionTargetsForImage(model, ref.id))
    const rules = model.permissionRules ?? []
    const copy = resolveDocumentPermission(rules, context, 'view', targets).allowed && resolveDocumentPermission(rules, context, 'copy', targets).allowed
    return { copy, cut: copy && hostEditable && resolveDocumentPermission(rules, context, 'edit', targets).allowed }
  } catch { return { copy: false, cut: false } }
}

/** The visible HTML remains interoperable. The bounded local payload and
 * existing drawing projection retain editable authors, groups and resources. */
export function documentDrawingClipboardData(model: DocumentModel, selection: readonly DocumentDrawingRef[]): DocumentClipboardData {
  const leaves = clipboardLeaves(model, selection), shapes = documentShapePlaceholderIndex(model), charts = documentChartPlaceholderIndex(model)
  const images = documentImageEntries(model), blocks: DocumentBlock[] = [], labels: string[] = []
  const anchors = new Map<string, { paragraphId: string; runId: string }>()
  for (const ref of leaves) {
    const point = ref.kind === DocDrawingKind.Shape ? shapes.get(ref.id) : ref.kind === DocDrawingKind.Chart ? charts.get(ref.id) : undefined
    const image = ref.kind === DocDrawingKind.Image ? images.find(entry => entry.imageId === ref.id) : undefined
    const source = point?.paragraph ?? image?.block
    if (!source) throw new RangeError('复制绘图缺少当前内容引用。')
    const block = createParagraph(); block.id = `document-clipboard-${blocks.length}`; block.style = cloneModel(source.style)
    if (point) {
      block.runs = [cloneModel(point.run)]
      const shape = ref.kind === DocDrawingKind.Shape ? model.shapes?.find(shape => shape.id === ref.id) : undefined
      const chart = ref.kind === DocDrawingKind.Chart ? model.charts?.find(chart => chart.id === ref.id) : undefined
      labels.push(shape?.shapeData?.text?.text ?? shape?.name ?? chart?.title ?? chart?.name ?? '')
    } else if (image) {
      const run = image.inline ? cloneModel(image.inline.run) : createRun('\uFFFC', { metadata: cloneModel(source.metadata) })
      if (!image.inline) run.id = `document-clipboard-image-${blocks.length}`
      setDocumentImageAtom(run, image.imageId, cloneModel(image.image)); block.runs = [run]; labels.push(image.image.alt)
    }
    const originalRunId = point?.run.id ?? image?.inline?.run.id ?? (image ? `block:${image.block.id}` : undefined)
    if (originalRunId) anchors.set(originalRunId, { paragraphId: block.id, runId: block.runs[0]!.id })
    blocks.push(block)
  }
  const placement = <T extends { anchor: { paragraphId: string; runId: string } }>(value: T): T => {
    const anchor = anchors.get(value.anchor.runId)
    return anchor ? { ...value, anchor } : value
  }
  const projection: DocumentModel = { ...model, blocks,
    ...(model.shapes ? { shapes: model.shapes.map(shape => ({ ...shape, placement: placement(shape.placement) })) } : {}),
    ...(model.charts ? { charts: model.charts.map(chart => ({ ...chart, placement: placement(chart.placement) })) } : {}),
    ...(model.drawingState ? { drawingState: { ...model.drawingState, groups: model.drawingState.groups.map(group => ({ ...group,
      ...(group.placement ? { placement: placement(group.placement) } : {}) })) } } : {}) }
  projectDocumentClipboardEmbeds(model, blocks)
  return { text: labels.join('\n'), html: documentRichClipboardHtml(documentHtml(projection), blocks) }
}
