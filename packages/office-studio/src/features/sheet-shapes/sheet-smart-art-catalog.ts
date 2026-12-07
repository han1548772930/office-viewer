import type { SheetSmartArtData, SheetSmartArtNode, SheetSmartArtPresentationShape } from '../../domain/sheet-shapes.ts'
import metadata from './data/smart-art-catalog.json'
import caches from './data/smart-art-templates.json'
import semantics from './data/smart-art-semantics.json'
import { sheetShapeDataFromPublic, sheetShapeTextFromPublic } from './sheet-shape-public-input.ts'
import { normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'
import { evaluateSheetSmartArtProgram, sheetSmartArtLayoutDefinition, type SmartArtProgramBox } from './sheet-smart-art-program.ts'
import { editSheetShapeText } from './sheet-shape-text-edit.ts'
import { sheetSmartArtStableId } from './sheet-smart-art-id.ts'
import { reframeSheetSmartArtTextGeometry } from './sheet-smart-art-presentation.ts'
import { sheetSmartArtFrameGeometry } from './sheet-smart-art-presentation.ts'
import { multiplyDrawingAffine } from '../../domain/drawing-affine.ts'
import { resolveSheetSmartArtStyleProgram } from './sheet-smart-art-style-program.ts'
import type { SheetSmartArtTheme } from './sheet-smart-art-theme.ts'

export const SHEET_SMART_ART_CATEGORIES = [
  { id: 'list', name: '列表' }, { id: 'process', name: '流程' }, { id: 'cycle', name: '循环' }, { id: 'hierarchy', name: '层次结构' },
  { id: 'relationship', name: '关系' }, { id: 'matrix', name: '矩阵' }, { id: 'pyramid', name: '金字塔' }, { id: 'picture', name: '图片' },
  { id: 'timeline', name: '时间线' }, { id: 'team', name: '团队' }, { id: 'textCard', name: '文本卡片' },
] as const
export type SheetSmartArtCategory = typeof SHEET_SMART_ART_CATEGORIES[number]['id']
type TemplateNode = { parentIndex: number; role: string }
export interface SheetSmartArtCatalogItem { id: string; category: string; name: string; defaultNodes: TemplateNode[]; maxDepth?: number; supportsAssistant: boolean; supportsAddAfter?: boolean; variants: Array<{ nodes: TemplateNode[]; presentationShapeCount: number }>; source: Record<string, string> }
export const SHEET_SMART_ART_CATALOG = metadata.catalog as readonly SheetSmartArtCatalogItem[]
// Four retained gallery records use a revision suffix absent from the canonical
// catalog/template keys. Keep the source identity and gallery position, but route
// selection and creation through the same complete template as the catalog.
const catalogIds = new Set(SHEET_SMART_ART_CATALOG.map(entry => entry.id))
export const SHEET_SMART_ART_GALLERY = metadata.gallery.map(entry => {
  const base = entry.id.endsWith('#1') ? entry.id.slice(0, -2) : entry.id
  return { ...entry, sourceId: entry.id, id: !catalogIds.has(entry.id) && catalogIds.has(base) ? base : entry.id }
})
const galleryLayoutId = (id: string) => SHEET_SMART_ART_GALLERY.find(entry => entry.sourceId === id)?.id ?? id
interface TemplateShape {
  name?: string; role: SheetSmartArtPresentationShape['role']; nodeIndexes: number[]; textNodeIndexes?: number[]
  transform: SheetSmartArtPresentationShape['geometry']; shapeType: string; shapeData?: Record<string, unknown>; shapeText?: Record<string, unknown>
  textSource?: SheetSmartArtPresentationShape['textSource']
}
interface TemplateVariant { nodes: TemplateNode[]; presentationShapes: TemplateShape[] }
interface Template extends TemplateVariant { layout: { id: string; category: string }; direction: string; viewport?: { width: number; height: number }; supportsAddAfter?: boolean; variants?: TemplateVariant[] }
interface Semantic { presentationShapes?: Array<Pick<TemplateShape, 'name' | 'role' | 'nodeIndexes' | 'textNodeIndexes' | 'textSource'>>; variants?: Array<Semantic | undefined> }
const templates = caches as unknown as Readonly<Record<string, Template>>, semantic = semantics as unknown as Readonly<Record<string, Semantic>>
const copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
function cacheFrame(variant: TemplateVariant): { left: number; top: number; width: number; height: number } {
  const boxes = variant.presentationShapes.map(shape => { const frame = shape.transform, angle = (frame.rotation ?? 0) * Math.PI / 180, width = Math.abs(frame.width * Math.cos(angle)) + Math.abs(frame.height * Math.sin(angle)), height = Math.abs(frame.width * Math.sin(angle)) + Math.abs(frame.height * Math.cos(angle)); return { left: frame.left + (frame.width - width) / 2, top: frame.top + (frame.height - height) / 2, width, height } }),
    left = Math.min(...boxes.map(box => box.left)), top = Math.min(...boxes.map(box => box.top)), right = Math.max(...boxes.map(box => box.left + box.width)), bottom = Math.max(...boxes.map(box => box.top + box.height))
  return { left, top, width: Math.max(.001, right - left), height: Math.max(.001, bottom - top) }
}
export function sheetSmartArtCatalogEntry(id: string) { return SHEET_SMART_ART_CATALOG.find(row => row.id === galleryLayoutId(id)) }
export function resolveSheetSmartArtLayoutId(id: string): string {
  id = galleryLayoutId(id)
  if (Object.hasOwn(templates, id)) return id
  const category = SHEET_SMART_ART_CATEGORIES.find(row => row.id === id)
  if (category) return SHEET_SMART_ART_CATALOG.find(row => row.category === id)!.id
  throw new SheetShapeError('SHEET_SHAPE_SMARTART_LAYOUT', `未知SmartArt布局：${id}。`)
}
export function sheetSmartArtLogicalOrder(data: SheetSmartArtData): string[] {
  const result: string[] = [], visit = (id: string) => { result.push(id); for (const child of data.nodes[id]!.childIds) visit(child) }
  for (const id of data.rootNodeIds) visit(id)
  return result
}
function matches(data: SheetSmartArtData, candidate: TemplateVariant, order: readonly string[]): boolean {
  if (order.length !== candidate.nodes.length) return false
  const indexes = new Map(order.map((id, index) => [id, index]))
  return candidate.nodes.every((expected, index) => { const node = data.nodes[order[index]!]!; return (node.parentId ? indexes.get(node.parentId) : -1) === expected.parentIndex && (node.role === 'assistant') === (expected.role === 'assistant') })
}
export function sheetSmartArtMatchingCache(data: SheetSmartArtData): { template: Template; variant: TemplateVariant; overlay?: Semantic; index: number } | undefined {
  const template = templates[data.layout.id]; if (!template) return
  const order = sheetSmartArtLogicalOrder(data), candidates = [template, ...template.variants ?? []], index = candidates.findIndex(candidate => matches(data, candidate, order))
  return index < 0 ? undefined : { template, variant: candidates[index]!, overlay: index === 0 ? semantic[data.layout.id] : semantic[data.layout.id]?.variants?.[index - 1], index }
}
/** Each cache is an observable reference diagram. It is used only for its exact
 * logical tree; every other tree is evaluated by the independent program engine. */
export function applySheetSmartArtMatchingCache(data: SheetSmartArtData, preserveStyles = true, theme?: SheetSmartArtTheme): SheetSmartArtData | undefined {
  const match = sheetSmartArtMatchingCache(data); if (!match) return
  if (data.direction !== (match.template.direction === 'rightToLeft' ? 'rtl' : 'ltr')) return
  const { variant, overlay } = match, order = sheetSmartArtLogicalOrder(data), viewport = cacheFrame(variant), sx = data.viewport.width / viewport.width, sy = data.viewport.height / viewport.height,
    shapes: Record<string, SheetSmartArtPresentationShape> = {}, presentationOrder: string[] = [], oldByKey = new Map<string, SheetSmartArtPresentationShape[]>(), occurrences = new Map<string, number>(), styleLabels = new Map<string, string[]>()
  if (data.definitions?.quickStyle || data.definitions?.colorStyle) {
    const graph = evaluateSheetSmartArtProgram(data)
    const visit = (box: SmartArtProgramBox) => { if (box.styleLabel) { const key = `${box.name}|${box.nodeIds.join('|')}`; styleLabels.set(key, [...styleLabels.get(key) ?? [], box.styleLabel]) }; box.children.forEach(visit) }
    if (graph) visit(graph.root)
  }
  for (const shape of Object.values(data.presentationShapes)) { const key = `${shape.name ?? ''}|${shape.role}|${shape.dataNodeIds.join('|')}`; oldByKey.set(key, [...oldByKey.get(key) ?? [], shape]) }
  for (const [index, source] of variant.presentationShapes.entries()) {
    const author = { ...source, ...overlay?.presentationShapes?.[index] }, dataNodeIds = author.nodeIndexes.map(index => order[index]!).filter(Boolean), textNodeIds = (author.textNodeIndexes ?? (author.textSource === 'dataNode' || author.role === 'text' ? author.nodeIndexes : [])).map(index => order[index]!).filter(Boolean),
      key = `${author.name ?? ''}|${author.role}|${dataNodeIds.join('|')}`, occurrence = occurrences.get(key) ?? 0, previous = oldByKey.get(key)?.[occurrence], id = previous?.id ?? sheetSmartArtStableId('smart', author.name ?? '', author.role, ...dataNodeIds, String(occurrence))
    occurrences.set(key, occurrence + 1)
    const canonical = sheetShapeDataFromPublic(author.shapeData ?? {}), suppliedText = author.shapeText ? sheetShapeTextFromPublic(author.shapeText) : canonical.text
    if (suppliedText) canonical.text = suppliedText
    const styleLabel = styleLabels.get(`${author.name ?? ''}|${dataNodeIds.join('|')}`)?.[occurrence] ?? previous?.styleReference?.attributes.styleLbl
    if ((!preserveStyles || !previous) && (data.definitions?.quickStyle || data.definitions?.colorStyle)) {
      const resolved = resolveSheetSmartArtStyleProgram(data, styleLabel ?? (author.role === 'connector' ? 'sibTrans' : 'node0'), Math.max(0, order.indexOf(dataNodeIds[0] ?? '')), order.length,theme,textNodeIds.map(id=>data.nodes[id]!.text.text).join('\n')), text = canonical.text
      if (author.role === 'text') delete resolved.fill
      Object.assign(canonical, resolved)
      if (text || resolved.text) canonical.text = { ...text, ...resolved.text, text: text?.text ?? '' }
    }
    if (textNodeIds.length) {
      const first = data.nodes[textNodeIds[0]!]!.text, text = textNodeIds.map(id => data.nodes[id]!.text.text).join('\n')
      const { text: _text, document, runs, ...format } = first
      canonical.text = { ...editSheetShapeText(canonical.text ?? { text: '' }, text), ...format }
      if (textNodeIds.length === 1 && document) canonical.text.document = copy(document)
      if (textNodeIds.length === 1 && runs) canonical.text.runs = copy(runs)
      if (!canonical.text.color) canonical.text.color = '#FFFFFF'
    }
    const shapeData = preserveStyles && previous ? { ...canonical, ...copy(previous.data), ...(canonical.text ? { text: { ...canonical.text, ...previous.data.text, text: canonical.text.text, document: canonical.text.document, runs: canonical.text.runs } } : {}) } : canonical,
      local = sheetSmartArtFrameGeometry({ ...author.transform, width: Math.max(.001, author.transform.width), height: Math.max(.001, author.transform.height) }), width = Math.max(.001, author.transform.width * sx), height = Math.max(.001, author.transform.height * sy), scaled = multiplyDrawingAffine({ a: sx, b: 0, c: 0, d: sy, e: -viewport.left * sx, f: -viewport.top * sy }, local.matrix),
      matrix = multiplyDrawingAffine(scaled, { a: local.width / width, b: 0, c: 0, d: local.height / height, e: 0, f: 0 }), geometry = { ...author.transform, left: matrix.e, top: matrix.f, width, height, matrix }
    let paragraphIndex = 0
    const textGeometry = preserveStyles && previous ? reframeSheetSmartArtTextGeometry(previous, geometry) : undefined
    shapes[id] = { id, ...(author.name ? { name: author.name } : {}), role: author.role, dataNodeIds, source: preserveStyles && previous ? copy(previous.source) : { preset: author.shapeType === 'conn' ? 'straightConnector1' : author.shapeType, ...(author.shapeData?.adjustValues ? { adjustments: copy(author.shapeData.adjustValues) as Record<string, number> } : {}) }, geometry, data: shapeData,
      ...(textGeometry ? { textGeometry } : {}), ...(preserveStyles && previous?.textBodyPadding ? { textBodyPadding: copy(previous.textBodyPadding) } : {}),
      ...(previous?.styleReference ? { styleReference: copy(previous.styleReference) } : styleLabel ? { styleReference: { operation: 'style', scope: 'diagram', attributes: { styleLbl: styleLabel }, children: [] } } : {}),
      ...(author.textSource ? { textSource: author.textSource } : {}), ...(textNodeIds.length ? { textBindings: textNodeIds.flatMap(nodeId => data.nodes[nodeId]!.text.text.split('\n').map(() => ({ nodeId, paragraphIndex: paragraphIndex++ }))) } : {}) }
    presentationOrder.push(id)
  }
  return normalizeSheetShapeData(copy({ version: 1, smartArt: { ...data, presentationOrder, presentationShapes: shapes, structureDirty: false } })).smartArt!
}
export function createSheetSmartArtFromLayout(requestedId: string, options: { idPrefix?: string; viewport?: { width: number; height: number }; category?: string } = {}): SheetSmartArtData {
  const id = resolveSheetSmartArtLayoutId(requestedId), template = templates[id]!, prefix = options.idPrefix ?? crypto.randomUUID(), nodes: Record<string, SheetSmartArtNode> = {}, rootNodeIds: string[] = [], ids = template.nodes.map((_node, index) => `${prefix}:node:${index + 1}`)
  for (const [index, source] of template.nodes.entries()) {
    const nodeId = ids[index]!, parentId = source.parentIndex >= 0 ? ids[source.parentIndex]! : undefined
    nodes[nodeId] = { id: nodeId, ...(parentId ? { parentId } : {}), childIds: [], role: source.role === 'assistant' ? 'assistant' : 'node', text: { text: `Text ${index + 1}` }, fontSizeMode: 'automatic' }
    if (parentId) nodes[parentId]!.childIds.push(nodeId); else rootNodeIds.push(nodeId)
  }
  const definition = sheetSmartArtLayoutDefinition(id), entry = sheetSmartArtCatalogEntry(id)!, frame = cacheFrame(template), data: SheetSmartArtData = { version: 1, viewport: options.viewport ?? { width: frame.width, height: frame.height }, layout: { id, category: options.category ?? template.layout.category, supportsAssistant: entry.supportsAssistant, ...(entry.maxDepth === undefined ? {} : { maxDepth: entry.maxDepth }), ...(template.supportsAddAfter === undefined ? {} : { supportsAddAfter: template.supportsAddAfter }) }, direction: template.direction === 'rightToLeft' ? 'rtl' : 'ltr', nodes, rootNodeIds, presentationOrder: [], presentationShapes: {}, ...(definition ? { definitions: { layout: definition } } : {}) }
  return applySheetSmartArtMatchingCache(data, false)!
}
