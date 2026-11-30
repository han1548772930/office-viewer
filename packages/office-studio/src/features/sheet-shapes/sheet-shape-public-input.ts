import type { DocumentModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapeArrow, SheetShapeData, SheetShapeFill, SheetShapePresetGeometry, SheetShapeText, SheetShapeTextRun, SheetSmartArtData, SheetSmartArtInstruction, SheetSmartArtNode } from '../../domain/sheet-shapes.ts'
import { drawingAffineFromFrame, multiplyDrawingAffine, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { sheetClipboardObjectAxes } from '../sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetImageProjectAnchor } from '../sheet-images/sheet-image-placement.ts'
import { sheetImageResourceFromDataUrl } from '../sheet-images/sheet-image-source.ts'
import { normalizeSheetImageResource } from '../sheet-images/sheet-image-model.ts'
import { assertSheetShapeGeometry, assertSheetShapeJson, normalizeSheetShape, normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'
import { SHEET_SHAPE_PLUGIN, type SheetShapePublicRecord } from './sheet-shape-public.ts'
import { parseSheetShapeSvgPath } from './sheet-shape-svg.ts'
import { sheetShapePublicProjectionMatches, sheetShapePublicProjectionState } from './sheet-shape-public-projection.ts'
import { sheetShapePlacementFromGeometry } from './sheet-shape-placement.ts'
import { shapeWithAffineTransform } from './shape-affine-transform.ts'
import { sheetShapeDependentIds } from './sheet-shape-dependencies.ts'

export interface SheetShapePublicInputOptions { decodeDocument?(snapshot: SheetShapePublicRecord): DocumentModel; canonicalAuthoritative?: boolean }
const object = (value: unknown, name: string): Record<string, unknown> => { if (!value || typeof value !== 'object' || Array.isArray(value)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC', `${name}必须是对象。`); return value as Record<string, unknown> }
const record = (value: unknown): Record<string, unknown> => value === undefined || value === null ? {} : object(value, '形状字段')
const scalarNumber = (value: unknown, fallback?: number): number => { if (value === undefined && fallback !== undefined) return fallback; if (typeof value !== 'number' || !Number.isFinite(value)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC', '形状公开数值无效。'); return value }
const optionalString = (value: unknown): string | undefined => value === undefined ? undefined : typeof value === 'string' ? value : (() => { throw new SheetShapeError('SHEET_SHAPE_PUBLIC', '形状公开文字无效。') })()
const detached = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const operators: Readonly<Record<string, string>> = { val: 'val', addSub: '+-', mulDiv: '*/', addDiv: '+/', ifelse: '?:', abs: 'abs', min: 'min', max: 'max', sqrt: 'sqrt', mod: 'mod', sin: 'sin', cos: 'cos', tan: 'tan', at2: 'at2', cat2: 'cat2', sat2: 'sat2', pin: 'pin' }
export function sheetShapeGeometryFromPublic(value: unknown): SheetShapePresetGeometry {
  assertSheetShapeJson(value); const source = object(value, '形状自定义几何'), formula = (value: unknown): string => {
    if (!Array.isArray(value) || typeof value[0] !== 'string' || !Object.hasOwn(operators, value[0]) || value.slice(1).some(entry => typeof entry !== 'string' && typeof entry !== 'number')) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_GEOMETRY', '自定义几何guide无效。')
    return [operators[value[0]], ...value.slice(1)].join(' ')
  }, adjustment = record(source.adjustValues), guides = record(source.gd), paths = source.pathLst
  if (!Array.isArray(paths) || !paths.length) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_GEOMETRY', '自定义几何缺少路径。')
  const rect = record(source.rect), result = { adjustments: Object.entries(adjustment).map(([name, value]) => ({ name, formula: formula(value) })),
    guides: (Array.isArray(source.gdKeyList) ? source.gdKeyList : Object.keys(guides)).map(name => { if (typeof name !== 'string' || !Object.hasOwn(guides, name)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_GEOMETRY', '自定义guide顺序无效。'); return { name, formula: formula(guides[name]) } }),
    handles: (Array.isArray(source.ahLst) ? source.ahLst : []).map(value => { const handle = record(value), point = record(handle.pos); return detached({ kind: handle.type === 'ahPolar' ? 'polar' : 'xy', x: point.x, y: point.y, xGuide: handle.gdRefX, yGuide: handle.gdRefY, radiusGuide: handle.gdRefR, angleGuide: handle.gdRefAng,
      minX: handle.minX, maxX: handle.maxX, minY: handle.minY, maxY: handle.maxY, minRadius: handle.minR, maxRadius: handle.maxR, minAngle: handle.minAng, maxAngle: handle.maxAng }) }),
    connections: (Array.isArray(source.cxnLst) ? source.cxnLst : []).map(value => { const site = record(value); return { x: site.x, y: site.y, angle: site.ang } }) as SheetShapePresetGeometry['connections'],
    textRect: { left: rect.l ?? 'l', top: rect.t ?? 't', right: rect.r ?? 'r', bottom: rect.b ?? 'b' } as SheetShapePresetGeometry['textRect'],
    paths: paths.map(value => {
      const path = record(value), commands = path.dataArray
      if (commands === undefined && typeof path.data === 'string') {
        const width = scalarNumber(path.w, 100), height = scalarNumber(path.h, 100)
        return { ...parseSheetShapeSvgPath(path.data, { left: 0, top: 0, width, height }).paths[0]!, fill: path.fill, stroke: path.stroke, extrusion: path.extrusionOk } as SheetShapePresetGeometry['paths'][number]
      }
      if (!Array.isArray(commands)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_GEOMETRY', '自定义路径缺少命令数组。')
      return detached({ width: path.w, height: path.h, fill: path.fill, stroke: path.stroke, extrusion: path.extrusionOk, commands: commands.map(value => {
        const command = record(value), kind = typeof command.command === 'string' ? ({ M: 'move', L: 'line', C: 'cubic', Q: 'quadratic', A: 'arc', z: 'close' } as const)[command.command as 'M'] : undefined
        if (!kind || command.center !== undefined) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_GEOMETRY', '自定义路径含尚未归一化的中心椭圆弧。')
        return { kind, values: command.points }
      }) }) as SheetShapePresetGeometry['paths'][number]
    }) }
  assertSheetShapeGeometry(result); return result
}
function publicFill(value: unknown): SheetShapeFill {
  const fill = object(value, '形状填充')
  const kinds: Readonly<Record<number, SheetShapeFill['kind']>> = { 1: 'none', 2: 'solid', 3: 'gradient', 4: 'pattern', 5: 'picture' }
  const kind = kinds[scalarNumber(fill.fillType, 2)]
  if (!kind) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_FILL', '未知公开填充类型。')
  const result: Record<string, unknown> = { kind, ...(fill.color !== undefined ? { color: optionalString(fill.color) } : {}), ...(fill.opacity !== undefined ? { opacity: scalarNumber(fill.opacity) } : {}) }
  if (kind === 'gradient') result.gradient = detached({ kind: ({ 1: 'linear', 2: 'radial', 3: 'angular', 4: 'diamond' } as const)[scalarNumber(fill.gradientType, 1) as 1], angle: fill.gradientAngle, stops: fill.gradientStops, path: fill.gradientPath, focus: fill.gradientFillToRect })
  if (kind === 'pattern') result.pattern = object(fill.officePattern, '图案来源') as SheetShapeFill['pattern']
  if (kind === 'picture') {
    const resource = fill.officeImageResource === undefined ? undefined : normalizeSheetImageResource(fill.officeImageResource)
    if (resource && fill.fillImageSource !== undefined && resource.source !== fill.fillImageSource) throw new SheetShapeError('SHEET_SHAPE_MEDIA_PREPARATION', '公开图片资源与来源不一致。')
    if (!resource && (typeof fill.fillImageSource !== 'string' || !/^data:/i.test(fill.fillImageSource))) throw new SheetShapeError('SHEET_SHAPE_MEDIA_PREPARATION', '公开形状远程图片需要先读取实际尺寸与字节。')
    result.picture = detached({ resource: resource ?? sheetImageResourceFromDataUrl(fill.fillImageSource as string), mode: fill.imageFillMode === 2 ? 'tile' : 'stretch', crop: fill.srcRect, stretch: fill.stretchFillRect, tile: fill.imageTile, rotateWithShape: fill.imageRotateWithShape })
    if (fill.imageOpacity !== undefined) result.opacity = scalarNumber(fill.imageOpacity)
  }
  return normalizeSheetShapeData({ version: 1, fill: result }).fill!
}
function publicEffects(source: Record<string, unknown>): Record<string, unknown> | undefined {
  const effects: Record<string, unknown> = {}, shadow = source.outerShadow ? record(source.outerShadow) : undefined, glow = source.glow ? record(source.glow) : undefined, reflection = source.reflection ? record(source.reflection) : undefined, scene = source.scene3d ? record(source.scene3d) : undefined, extrusion = source.shape3d ? record(source.shape3d) : undefined
  if (shadow) effects.shadow = detached({ color: shadow.color, opacity: shadow.opacity ?? 1, blur: shadow.blurRadius ?? 0, distance: shadow.distance ?? 0, angle: shadow.direction ?? 0, preset: shadow.preset, scaleX: shadow.sx, scaleY: shadow.sy, skewX: shadow.skewX, skewY: shadow.skewY, rotateWithShape: shadow.rotateWithShape })
  if (glow) effects.glow = detached({ color: glow.color, opacity: glow.opacity ?? 1, radius: glow.radius ?? glow.blurRadius ?? 0 })
  if (reflection) effects.reflection = detached({ ...reflection, blur: reflection.blurRadius, blurRadius: undefined })
  if (source.softEdge) effects.softEdge = scalarNumber(record(source.softEdge).radius)
  if (scene) { const backdrop = scene.backdrop ? record(scene.backdrop) : undefined; effects.scene3d = detached({ camera: scene.camera, light: scene.lightRig, backdrop: backdrop ? { anchor: backdrop.anchor, normal: backdrop.normal, up: backdrop.upVector } : undefined }) }
  if (extrusion) effects.shape3d = detached({ ...extrusion, depth: extrusion.extrusionHeight, extrusionHeight: undefined })
  return Object.keys(effects).length ? effects : undefined
}
function publicText(value: unknown, options: SheetShapePublicInputOptions): SheetShapeText {
  const source = record(value), dataModel = record(source.dataModel), doc = dataModel.doc ? record(dataModel.doc) : undefined, body = doc ? record(doc.body) : undefined, text = typeof source.text === 'string' ? source.text : typeof body?.dataStream === 'string' ? body.dataStream.replace(/\r\n$/, '') : '', result: Record<string, unknown> = { text }
  for (const key of ['fontFamily', 'fontSize', 'color', 'bold', 'italic', 'underline'] as const) if (source[key] !== undefined) Object.assign(result, { [key]: source[key] })
  const direction = ({ horz: 'horizontal', vert: 'vertical', vert270: 'vertical270', wordArtVert: 'stacked', eaVert: 'eastAsianVertical', mongolianVert: 'mongolianVertical', wordArtVertRtl: 'wordArtVerticalRtl' } as const)[String(source.textDirection ?? (source.isHorizontal === false ? 'vert' : 'horz')) as 'horz']
  if (!direction) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_TEXT', '未知文字方向。')
  result.direction = direction; result.wrap = source.textWrap !== 'none'
  if (source.autoFitType !== undefined) result.autoFit = ({ noAutoFit: 'none', normAutoFit: 'shrink', spAutoFit: 'resize' } as const)[String(source.autoFitType) as 'noAutoFit']
  for (const key of ['fontScale', 'lineSpaceReduction'] as const) if (source[key] !== undefined) result[key] = scalarNumber(source[key])
  if (source.verticalOverflow !== undefined) result.overflow = source.verticalOverflow as SheetShapeText['overflow']
  if (dataModel.ha !== undefined) result.align = ({ 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 5: 'distributed' } as const)[Number(dataModel.ha) as 1]
  if (dataModel.va !== undefined) result.verticalAlign = ({ 1: 'top', 2: 'middle', 3: 'bottom' } as const)[Number(dataModel.va) as 1]
  if (doc && options.decodeDocument) result.document = options.decodeDocument(doc)
  else if (body && Array.isArray(body.textRuns)) {
    const textRuns: unknown[] = body.textRuns, boundaries = new Set([0, text.length]); for (const value of textRuns) { const run = record(value); for (const key of ['st', 'ed']) { const offset = scalarNumber(run[key]); if (!Number.isSafeInteger(offset) || offset < 0 || offset > text.length + 2) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_TEXT', '形状文字运行越界。'); boundaries.add(Math.min(text.length, offset)) } }
    const ordered = [...boundaries].sort((a, b) => a - b); result.runs = ordered.slice(0, -1).map((start, index) => {
      const end = ordered[index + 1]!, run = textRuns.find(value => { const range = record(value); return scalarNumber(range.st) <= start && scalarNumber(range.ed) >= end }), style = record(record(run).ts), result: SheetShapeTextRun = { text: text.slice(start, end) }
      for (const [publicKey, local] of [['ff', 'fontFamily'], ['fs', 'fontSize']] as const) if (style[publicKey] !== undefined) Object.assign(result, { [local]: style[publicKey] })
      for (const [publicKey, local] of [['bl', 'bold'], ['it', 'italic']] as const) if (style[publicKey] !== undefined) result[local] = style[publicKey] === 1
      if (style.ul !== undefined) result.underline = record(style.ul).s === 1; if (style.st !== undefined) result.strike = record(style.st).s === 1
      if (typeof record(style.cl).rgb === 'string') result.color = record(style.cl).rgb as string
      return result
    })
  }
  const effects = publicEffects(source); if (effects) result.effects = effects
  if (source.officeTextGeometry !== undefined) result.geometry = normalizeDrawingAffineGeometry(source.officeTextGeometry)
  return normalizeSheetShapeData({ version: 1, text: result }).text!
}
export function sheetShapeTextFromPublic(value: unknown, options: SheetShapePublicInputOptions = {}): SheetShapeText { assertSheetShapeJson(value); return normalizeSheetShapeData({ version: 1, text: publicText(value, options) }).text! }
export function sheetSmartArtNodeFromPublic(value: unknown, options: SheetShapePublicInputOptions = {}): SheetSmartArtNode {
  assertSheetShapeJson(value)
  const source = object(value, 'SmartArt节点'), nodeId = optionalString(source.id), role = source.role === 'content' ? 'node' : source.role
  if (!nodeId || !['node', 'assistant'].includes(String(role)) || !Array.isArray(source.childIds) || source.childIds.some(id => typeof id !== 'string')) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_SMARTART', 'SmartArt节点ID、角色或子节点列表无效。')
  const fontSizeMode = source.fontSizeMode === 'auto' ? 'automatic' : source.fontSizeMode
  if (fontSizeMode !== undefined && fontSizeMode !== 'automatic' && fontSizeMode !== 'manual') throw new SheetShapeError('SHEET_SHAPE_PUBLIC_SMARTART', 'SmartArt字体模式无效。')
  const result: SheetSmartArtNode = { id: nodeId, role: role === 'assistant' ? 'assistant' : 'node', childIds: source.childIds.map(id => String(id)), text: sheetShapeTextFromPublic(source.text, options),
    ...(source.parentId === undefined ? {} : { parentId: optionalString(source.parentId)! }), ...(fontSizeMode === undefined ? {} : { fontSizeMode }) }
  if (source.formatOverrides !== undefined) {
    const overrides = object(source.formatOverrides, 'SmartArt直接文字格式'), mapped: NonNullable<SheetSmartArtNode['formatOverrides']> = {}
    for (const [from, to] of [['fontColor', 'color'], ['fontFamily', 'family'], ['horizontalAlignment', 'alignment'], ['textWrap', 'wrap']] as const) if (overrides[from] !== undefined) { if (typeof overrides[from] !== 'boolean') throw new SheetShapeError('SHEET_SHAPE_PUBLIC_SMARTART', 'SmartArt直接文字格式开关无效。'); mapped[to] = overrides[from] }
    result.formatOverrides = mapped
  }
  return result
}
const publicArrow = (value: unknown): SheetShapeArrow | undefined => {
  if (value === undefined) return undefined
  const arrow = record(value), kind = (['none', 'triangle', 'open', 'diamond', 'stealth', 'oval'] as const)[scalarNumber(arrow.type, 0)], size = (['small', 'medium', 'large'] as const)[scalarNumber(arrow.size, 2) - 1]
  if (!kind || !size) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_ARROW', '未知箭头类型。')
  return { kind, width: arrow.officeWidth === undefined ? size : arrow.officeWidth as SheetShapeArrow['width'], length: size }
}
function publicInstruction(value: unknown): SheetSmartArtInstruction {
  const source = object(value, 'SmartArt指令')
  if (!Array.isArray(source.parameters) || !Array.isArray(source.children)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_SMARTART', 'SmartArt指令缺少参数或子指令。')
  const parameters = source.parameters.map(value => { const parameter = record(value); if (typeof parameter.name !== 'string' || typeof parameter.value !== 'string' || parameter.scope !== undefined && typeof parameter.scope !== 'string') throw new SheetShapeError('SHEET_SHAPE_PUBLIC_SMARTART', 'SmartArt指令参数无效。'); return detached({ name: parameter.name, scope: parameter.scope, value: parameter.value }) }), attributes = Object.fromEntries(parameters.map(parameter => [parameter.name, parameter.value]))
  if (typeof source.operation !== 'string' || typeof source.scope !== 'string' || source.text !== undefined && typeof source.text !== 'string') throw new SheetShapeError('SHEET_SHAPE_PUBLIC_SMARTART', 'SmartArt指令操作、作用域或文字无效。')
  return detached({ operation: source.operation, scope: source.scope, parameters, attributes, text: source.text, children: source.children.map(publicInstruction) })
}
export function sheetSmartArtFromPublic(value: unknown, options: SheetShapePublicInputOptions = {}): SheetSmartArtData {
  assertSheetShapeJson(value); const source = object(value, '公开SmartArt'), viewport = record(source.viewport), layout = object(source.layout, 'SmartArt布局'), capabilities = record(layout.editCapabilities), style = record(source.style),
    nodes = object(source.nodes, 'SmartArt节点'), presentations = object(source.presentationShapes, 'SmartArt呈现对象'), overrides = (value: unknown) => { const data = record(value); return detached({ color: data.fontColor, family: data.fontFamily, alignment: data.horizontalAlignment, wrap: data.textWrap }) },
    result: Record<string, unknown> = detached({ version: source.version, viewport: { width: viewport.width ?? 1000, height: viewport.height ?? 600 }, layout: { id: layout.id, category: layout.category, maxDepth: capabilities.maxDepth, supportsAssistant: capabilities.supportsAssistant, supportsAddAfter: capabilities.supportsAddAfter },
      direction: source.direction === 'rightToLeft' ? 'rtl' : source.direction === 'leftToRight' ? 'ltr' : source.direction, rootNodeIds: source.rootNodeIds,
      nodes: Object.fromEntries(Object.entries(nodes).map(([key, value]) => { const node = record(value); return [key, detached({ id: node.id, parentId: node.parentId, childIds: node.childIds, role: node.role === 'content' ? 'node' : node.role, text: publicText(node.text, options), fontSizeMode: node.fontSizeMode === 'auto' ? 'automatic' : node.fontSizeMode, formatOverrides: node.formatOverrides ? overrides(node.formatOverrides) : undefined })] })),
      presentationOrder: source.presentationShapeOrder, presentationShapes: Object.fromEntries(Object.entries(presentations).map(([key, value]) => { const shape = record(value), data = record(shape.shapeData); return [key, detached({ id: shape.id, name: shape.name, role: shape.role, dataNodeIds: shape.dataNodeIds,
        source: { preset: data.customGeometry ? 'none' : data.shapeType ?? 'rect', adjustments: data.adjustValues, ...(data.customGeometry ? { geometry: sheetShapeGeometryFromPublic(data.customGeometry) } : {}) }, geometry: shape.transform, textGeometry: shape.textTransform, data: sheetShapeDataFromPublic(data, options), sourceId: shape.sourcePresentationShapeId, targetId: shape.targetPresentationShapeId,
        textBindings: Array.isArray(shape.textBindings) ? shape.textBindings.map(value => { const binding = record(value); return { nodeId: binding.dataNodeId, paragraphIndex: binding.paragraphIndex } }) : undefined,
        presentationPointId: shape.presentationPointId, textSource: shape.textSource, textBodyPadding: shape.textBodyPadding, styleReference: shape.styleReference ? publicInstruction(shape.styleReference) : undefined })] })),
      quickStyleId: style.quickStyleId, colorStyleId: style.colorStyleId, structureDirty: source.structureDirty })
  if (source.topology) {
    const topology = record(source.topology)
    result.topology = detached({ pointOrder: topology.pointOrder, points: Object.fromEntries(Object.entries(record(topology.points)).map(([key, value]) => { const point = record(value); return [key, { id: point.id, kind: point.kind, properties: point.properties, text: point.text ? publicText(point.text, options) : undefined,
      program: point.propertyProgram ? publicInstruction(point.propertyProgram) : undefined, connectionId: point.connectionId, layoutVariableOrder: point.layoutVariableOrder, layoutVariables: point.layoutVariables, formatOverrides: point.formatOverrides ? overrides(point.formatOverrides) : undefined, data: point.shapeData ? sheetShapeDataFromPublic(point.shapeData, options) : undefined }] })),
      connectionOrder: topology.connectionOrder, connections: Object.fromEntries(Object.entries(record(topology.connections)).map(([key, value]) => { const connection = record(value); return [key, { ...connection, targetId: connection.destinationId, destinationId: undefined, targetOrder: connection.destinationOrder, destinationOrder: undefined }] })) })
  }
  if (source.definitions) result.definitions = Object.fromEntries(Object.entries(record(source.definitions)).map(([key, value]) => [key, publicInstruction(value)]))
  return normalizeSheetShapeData({ version: 1, smartArt: result }).smartArt!
}
export function sheetShapeDataFromPublic(value: unknown, options: SheetShapePublicInputOptions = {}): SheetShapeData {
  assertSheetShapeJson(value); const source = object(value, '公开形状数据'), result: Record<string, unknown> = { version: 1 }, stroke = source.stroke ? record(source.stroke) : undefined
  if (source.fill !== undefined) result.fill = publicFill(source.fill)
  if (stroke) {
    result.stroke = detached({ fill: stroke.officeFill ? publicFill(stroke.officeFill) : stroke.lineStrokeType === 1 ? { kind: 'none' } : { kind: 'solid', color: stroke.color ?? '#000000', opacity: stroke.opacity }, width: stroke.width ?? 1,
      dash: ['solid', 'roundDot', 'squareDot', 'dash', 'dashDot', 'longDash', 'longDashDot', 'longDashDotDot', 'systemDash', 'systemDashDot', 'systemDashDotDot'][scalarNumber(stroke.dashType, 1) - 1],
      join: ['miter', 'round', 'bevel'][scalarNumber(stroke.lineJoinType, 1) - 1], cap: ['flat', 'round', 'square'][scalarNumber(stroke.capType, 1) - 1] })
    if (stroke.sketchType !== undefined) result.sketch = (['none', 'curved', 'freehand', 'handDrawn'] as const)[scalarNumber(stroke.sketchType) - 1]
  }
  if (source.shapeText !== undefined) { const text = publicText(source.shapeText, options); if (source.textRectPadding !== undefined) text.padding = source.textRectPadding as SheetShapeText['padding']; result.text = text }
  if (source.isTextBox !== undefined) result.isTextBox = source.isTextBox as boolean
  const effects = publicEffects(source); if (effects) result.effects = effects
  if (source.formulaBinding !== undefined) { const binding = record(source.formulaBinding), numberFormat = binding.numberFormat ? record(binding.numberFormat) : undefined, lastValue = binding.lastValue ? record(binding.lastValue) : undefined; result.formulaBinding = detached({ formula: binding.formula, animationEnabled: binding.animationEnabled, numberFormat: numberFormat?.pattern, lastValue: lastValue?.v }) }
  if (Array.isArray(source.points) && source.points.length >= 2) {
    const points = source.points.map(value => { const point = record(value); return { x: scalarNumber(point.x), y: scalarNumber(point.y) } }), relation = record(source.relation), from = record(relation.from), to = record(relation.to), line = record(source.ln)
    result.connector = detached({ start: { ...points[0]!, shapeId: from.shapeId, connectionIndex: from.cxnIndex }, end: { ...points[points.length - 1]!, shapeId: to.shapeId, connectionIndex: to.cxnIndex }, route: points.slice(1, -1),
      routing: String(source.shapeType).startsWith('curved') ? 'curved' : String(source.shapeType).startsWith('bent') ? 'orthogonal' : 'straight', startArrow: publicArrow(line.startArrow), endArrow: publicArrow(line.endArrow) })
  }
  if (source.smartArt !== undefined) result.smartArt = sheetSmartArtFromPublic(source.smartArt, options)
  return normalizeSheetShapeData(detached(result))
}
export function sheetShapeFromPublicSnapshot(value: unknown, drawingValue: unknown, workbook: WorkbookModel, sheet: SpreadsheetSheet, options: SheetShapePublicInputOptions = {}): SheetDrawingShapeDTO {
  assertSheetShapeJson(value); assertSheetShapeJson(drawingValue)
  const source = object(value, '形状资源'), drawing = object(drawingValue, '形状绘图位置'), data = object(source.shapeData, '形状作者数据')
  if (typeof source.id !== 'string' || drawing.drawingId !== undefined && drawing.drawingId !== source.id) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_ID', '形状内容与位置ID不一致。')
  const exactAuthor = drawing.officeSheetShape === undefined ? undefined : normalizeSheetShape(drawing.officeSheetShape, sheet.id)
  if (exactAuthor && exactAuthor.id !== source.id) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_ID', '形状扩展作者ID与公开内容不一致。')
  if (exactAuthor && sheetShapePublicProjectionMatches(source, drawing, exactAuthor)) return exactAuthor
  const proof = sheetShapePublicProjectionState(source, drawing, exactAuthor), axes = sheetClipboardObjectAxes(workbook, sheet), transform = record(drawing.transform),
    position = record(proof.sheetMarkersChanged && !proof.axisMarkersChanged ? drawing.sheetTransform ?? drawing.axisAlignSheetTransform : drawing.axisAlignSheetTransform ?? drawing.sheetTransform), marker = (value: unknown) => {
    const entry = object(value, '形状锚点'); return { row: scalarNumber(entry.row), column: scalarNumber(entry.column), offsetX: scalarNumber(entry.columnOffset, 0), offsetY: scalarNumber(entry.rowOffset, 0) }
  }, start = position.from === undefined ? undefined : marker(position.from), end = position.to === undefined ? undefined : marker(position.to), origin = start && sheetImageProjectAnchor(axes, start), finish = end && sheetImageProjectAnchor(axes, end),
    kind = drawing.anchorType === '2' ? 'none' : drawing.anchorType === '1' ? 'both' : 'position', inferMarkers = proof.known && proof.transformChanged && !proof.anchorsChanged,
    useMarkers = kind !== 'none' && !!origin && !inferMarkers,
    width = useMarkers && kind === 'both' && finish ? finish.left - origin!.left : scalarNumber(transform.width, origin && finish ? finish.left - origin.left : undefined),
    height = useMarkers && kind === 'both' && finish ? finish.top - origin!.top : scalarNumber(transform.height, origin && finish ? finish.top - origin.top : undefined),
    frame = { left: useMarkers ? origin!.left : scalarNumber(transform.left, origin?.left), top: useMarkers ? origin!.top : scalarNumber(transform.top, origin?.top), width, height },
    geometry = drawingAffineFromFrame(frame, scalarNumber(transform.angle, 0))
  if (transform.flipX === true || transform.flipY === true) geometry.matrix = multiplyDrawingAffine(geometry.matrix, { a: transform.flipX ? -1 : 1, b: 0, c: 0, d: transform.flipY ? -1 : 1, e: transform.flipX ? width : 0, f: transform.flipY ? height : 0 })
  const canRetainContent = exactAuthor && proof.contentMatches && proof.authorMatches,
    shapeData = canRetainContent ? exactAuthor.shapeData : sheetShapeDataFromPublic(data, options), shapeType = optionalString(source.shapeType ?? data.shapeType),
    shapeSource = canRetainContent ? exactAuthor.source : data.isCustom === true && data.customGeometry ? { kind: 'custom', geometry: sheetShapeGeometryFromPublic(data.customGeometry), adjustments: data.adjustValues } : { kind: 'preset', preset: shapeType, adjustments: data.adjustValues },
    projected = exactAuthor && proof.authorMatches && !proof.transformChanged && !proof.anchorsChanged ? { geometry: exactAuthor.geometry, metadata: exactAuthor.metadata } :
      shapeWithAffineTransform(exactAuthor && proof.authorMatches ? exactAuthor : { id: source.id, source: { kind: 'preset' as const, preset: shapeType ?? 'none' }, geometry }, { ...frame, rotation: scalarNumber(transform.angle, 0), flipX: transform.flipX === true, flipY: transform.flipY === true })
  if (!shapeType) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_TYPE', '形状资源缺少类型。')
  return normalizeSheetShape(detached({ id: source.id, sheetId: sheet.id, name: exactAuthor && source.name !== exactAuthor.name && drawing.name === exactAuthor.name ? source.name : drawing.name ?? source.name, description: drawing.description, visible: drawing.hidden !== true, selectable: drawing.selectable !== false, geometry: projected.geometry,
    source: shapeSource, shapeData,
    placement: inferMarkers ? sheetShapePlacementFromGeometry(projected.geometry, kind, axes) : kind === 'none' ? { kind, ...frame } : start ? kind === 'both' && end ? { kind, from: { row: start.row, column: start.column, rowOffset: start.offsetY, columnOffset: start.offsetX }, to: { row: end.row, column: end.column, rowOffset: end.offsetY, columnOffset: end.offsetX } } : { kind: 'position', from: { row: start.row, column: start.column, rowOffset: start.offsetY, columnOffset: start.offsetX }, width, height } : undefined,
    metadata: { ...('metadata' in projected ? projected.metadata : undefined), publicShapeSource: source, publicDrawingSource: Object.fromEntries(Object.entries(drawing).filter(([key]) => key !== 'officeSheetShape' && key !== 'officeSheetShapeProjection')),
      ...(exactAuthor ? { publicShapePreviousAuthor: { ...exactAuthor, metadata: Object.fromEntries(Object.entries(exactAuthor.metadata ?? {}).filter(([key]) => !['publicShapeSource', 'publicDrawingSource', 'publicShapePreviousAuthor', 'publicShapeProjectionDiagnostics'].includes(key))) }, publicShapeProjectionDiagnostics: ['SHEET_SHAPE_PUBLIC_PROJECTION_CHANGED'] } : {}) } }), sheet.id)
}
/** Unknown or unnormalized fixed records stay in preserved resource metadata.
 * Only successful content+frame pairs are consumed into the one shape owner. */
export function importWorkbookSheetShapeResources(workbook: WorkbookModel, resources: unknown, options: SheetShapePublicInputOptions = {}): void {
  if (resources === undefined) return
  assertSheetShapeJson(resources); if (!Array.isArray(resources)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_RESOURCE', '公开资源必须是数组。')
  const shapeResource = resources.find(value => record(value).name === SHEET_SHAPE_PLUGIN), drawingResource = resources.find(value => record(value).name === 'SHEET_DRAWING_PLUGIN')
  if (!shapeResource) return
  const parse = (value: unknown) => { const entry = object(value, '公开资源'); if (typeof entry.data !== 'string') throw new SheetShapeError('SHEET_SHAPE_PUBLIC_RESOURCE', '公开形状资源必须是JSON文本。'); const data: unknown = JSON.parse(entry.data); assertSheetShapeJson(data); return object(data, '公开资源内容') }, shapes = parse(shapeResource), drawings = drawingResource ? parse(drawingResource) : {}
  for (const sheet of workbook.sheets) {
    const entries = shapes[sheet.id]; if (entries === undefined) continue
    if (!Array.isArray(entries)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_RESOURCE', '工作表形状资源必须是数组。')
    const table = record(record(drawings[sheet.id]).data), imported: SheetDrawingShapeDTO[] = [], unresolved: Array<{ id?: string; code: string; message: string }> = [], ids = new Set<string>(), consumed = new Set<string>(), unresolvedIds = new Set<string>()
    for (const entry of entries) {
      const shape = object(entry, '公开形状'), id = optionalString(shape.id)
      if (!id || ids.has(id)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_ID', '公开形状ID缺失或重复。'); ids.add(id)
      if (options.canonicalAuthoritative && sheet.shapes?.some(shape => shape.id === id)) { consumed.add(id); continue }
      try { if (!Object.hasOwn(table, id)) throw new SheetShapeError('SHEET_SHAPE_PUBLIC_FRAME', '形状资源缺少绘图位置。'); imported.push(sheetShapeFromPublicSnapshot(shape, table[id], workbook, sheet, options)); consumed.add(id) }
      catch (error) { unresolvedIds.add(id); unresolved.push({ id, code: error instanceof SheetShapeError ? error.code : 'SHEET_SHAPE_PUBLIC_INVALID', message: error instanceof Error ? error.message : '形状资源无法归一化。' }) }
    }
    if (imported.length) { const replacements = new Map(imported.map(shape => [shape.id, shape])); sheet.shapes = [...(sheet.shapes ?? []).map(shape => replacements.get(shape.id) ?? shape), ...imported.filter(shape => !sheet.shapes?.some(current => current.id === shape.id))] }
    // An unresolved target cannot supply a real connection site. Preserve its
    // dependent source records too, instead of publishing dangling bindings
    // that would block every later shape transaction in this worksheet.
    for (const id of sheetShapeDependentIds(sheet.shapes ?? [], unresolvedIds)) if (!unresolvedIds.has(id)) {
      unresolvedIds.add(id); consumed.delete(id); unresolved.push({ id, code: 'SHEET_SHAPE_PUBLIC_TARGET_UNRESOLVED', message: '连接目标尚未归一化，当前连接器来源保留，等待目标解析。' })
    }
    const previous = Object.fromEntries((sheet.shapes ?? []).filter(shape => unresolvedIds.has(shape.id)).map(shape => [shape.id, shape]))
    if (unresolvedIds.size) sheet.shapes = sheet.shapes?.filter(shape => !unresolvedIds.has(shape.id))
    sheet.metadata = { ...sheet.metadata, sheetShapePublicDrawingIds: [...consumed], ...(unresolved.length ? { sheetShapePublicUnresolved: unresolved, sheetShapePublicPreviousAuthors: previous } : {}) }
  }
}
