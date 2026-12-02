import type { DocumentModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { OFFICE_OLE_DRAWING_TYPE, readOfficeOleOccurrence } from '../../domain/office-ole-attachment'
import type { ShapeRenderInput, SheetShapeArrow, SheetShapeData, SheetShapeEffects, SheetShapeFill, SheetShapePresetGeometry, SheetShapeText, SheetSmartArtData, SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'
import { sheetClipboardObjectAxes } from '../sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetImageAnchorAt, sheetImagePublicMarker } from '../sheet-images/sheet-image-placement.ts'
import { normalizeShapeRenderInput, normalizeSheetShape } from './sheet-shape-model.ts'
import { sheetShapeDrawingGeometry, sheetShapeFrame } from './sheet-shape-placement.ts'
import { parseSheetShapeSvgPath } from './sheet-shape-svg.ts'
import { shapeAffineTransform } from './shape-affine-transform.ts'
import { sheetShapePublicProjectionProof } from './sheet-shape-public-projection.ts'

export const SHEET_SHAPE_PLUGIN = 'SHEET_SHAPE_PLUGIN'
export type SheetShapePublicRecord = Record<string, unknown>
export interface UniverSheetShapeSnapshot { id: string; name?: string; shapeType: string; shapeData: SheetShapePublicRecord }
export interface SheetShapePublicOptions { encodeDocument?(document: DocumentModel): SheetShapePublicRecord }
const json = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const operator: Readonly<Record<string, string>> = { val: 'val', '+-': 'addSub', '*/': 'mulDiv', '+/': 'addDiv', '?:': 'ifelse', abs: 'abs', min: 'min', max: 'max', sqrt: 'sqrt', mod: 'mod', sin: 'sin', cos: 'cos', tan: 'tan', at2: 'at2', cat2: 'cat2', sat2: 'sat2', pin: 'pin' }
const dash = ['solid', 'roundDot', 'squareDot', 'dash', 'dashDot', 'longDash', 'longDashDot', 'longDashDotDot', 'systemDash', 'systemDashDot', 'systemDashDotDot']
const direction = { horizontal: 'horz', vertical: 'vert', vertical270: 'vert270', stacked: 'wordArtVert', eastAsianVertical: 'eaVert', mongolianVertical: 'mongolianVert', wordArtVerticalRtl: 'wordArtVertRtl' } as const
export function sheetShapeGeometryToPublic(definition: SheetShapePresetGeometry): SheetShapePublicRecord {
  const formula = (value: string): Array<string | number> => { const [kind, ...tokens] = value.trim().split(/\s+/); return [operator[kind!]!, ...tokens.map(token => /^-?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(token) ? Number(token) : token)] }
  return json({ arcAngleMode: 'visual', adjustValues: Object.fromEntries(definition.adjustments.map(guide => [guide.name, formula(guide.formula)])),
    gd: Object.fromEntries(definition.guides.map(guide => [guide.name, formula(guide.formula)])), gdKeyList: definition.guides.map(guide => guide.name),
    ahLst: definition.handles.map(handle => ({ type: handle.kind === 'xy' ? 'ahXY' : 'ahPolar', pos: { x: handle.x, y: handle.y }, gdRefX: handle.xGuide, gdRefY: handle.yGuide, gdRefR: handle.radiusGuide, gdRefAng: handle.angleGuide,
      minX: handle.minX, maxX: handle.maxX, minY: handle.minY, maxY: handle.maxY, minR: handle.minRadius, maxR: handle.maxRadius, minAng: handle.minAngle, maxAng: handle.maxAngle })),
    cxnLst: definition.connections.map(site => ({ x: site.x, y: site.y, ang: site.angle })), rect: { l: definition.textRect.left, t: definition.textRect.top, r: definition.textRect.right, b: definition.textRect.bottom },
    pathLst: definition.paths.map(path => ({ w: path.width, h: path.height, fill: path.fill, stroke: path.stroke, extrusionOk: path.extrusion,
      dataArray: path.commands.map(command => ({ command: ({ move: 'M', line: 'L', cubic: 'C', quadratic: 'Q', arc: 'A', close: 'z' } as const)[command.kind], points: command.values })) })) })
}
function publicFill(fill: SheetShapeFill): SheetShapePublicRecord {
  const gradient = fill.gradient, picture = fill.picture
  return json({ fillType: { none: 1, solid: 2, gradient: 3, pattern: 4, picture: 5 }[fill.kind], color: fill.color, opacity: fill.opacity,
    gradientType: gradient ? { linear: 1, radial: 2, angular: 3, diamond: 4 }[gradient.kind] : undefined, gradientAngle: gradient?.angle, gradientStops: gradient?.stops, gradientPath: gradient?.path, gradientFillToRect: gradient?.focus,
    fillImageSource: picture?.resource.source, fillImageSourceType: picture ? /^data:/i.test(picture.resource.source) ? 'BASE64' : 'URL' : undefined,
    officeImageResource: picture?.resource,
    imageFillMode: picture ? picture.mode === 'tile' ? 2 : 1 : undefined, stretchFillRect: picture?.stretch, srcRect: picture?.crop, imageTile: picture?.tile,
    imageOpacity: picture ? fill.opacity : undefined, imageRotateWithShape: picture?.rotateWithShape,
    // Pattern is not exposed by the v1.6.0 public fill type. Preserve its actual
    // author program in an explicit extension, instead of changing it to solid.
    ...(fill.pattern ? { officePattern: fill.pattern } : {}) })
}
function publicEffects(effects: SheetShapeEffects | undefined): SheetShapePublicRecord {
  const shadow = effects?.shadow, scene = effects?.scene3d, extrusion = effects?.shape3d
  return json({ outerShadow: shadow ? { color: shadow.color, opacity: shadow.opacity, blurRadius: shadow.blur, distance: shadow.distance, direction: shadow.angle, preset: shadow.preset,
    sx: shadow.scaleX, sy: shadow.scaleY, skewX: shadow.skewX, skewY: shadow.skewY, rotateWithShape: shadow.rotateWithShape } : undefined,
    glow: effects?.glow ? { color: effects.glow.color, opacity: effects.glow.opacity, radius: effects.glow.radius } : undefined,
    reflection: effects?.reflection ? { ...effects.reflection, blurRadius: effects.reflection.blur, blur: undefined } : undefined,
    softEdge: effects?.softEdge === undefined ? undefined : { radius: effects.softEdge },
    scene3d: scene ? { camera: scene.camera, lightRig: scene.light, backdrop: scene.backdrop ? { anchor: scene.backdrop.anchor, normal: scene.backdrop.normal, upVector: scene.backdrop.up } : undefined } : undefined,
    shape3d: extrusion ? { ...extrusion, extrusionHeight: extrusion.depth, depth: undefined } : undefined })
}
function publicText(text: SheetShapeText, options: SheetShapePublicOptions): SheetShapePublicRecord {
  const body = text.document && options.encodeDocument ? options.encodeDocument(text.document) : undefined
  let rich = body
  if (!rich && text.runs?.length) {
    let offset = 0
    const textRuns = text.runs.map(run => { const start = offset; offset += run.text.length; return json({ st: start, ed: offset, ts: { ff: run.fontFamily ?? text.fontFamily, fs: run.fontSize ?? text.fontSize,
      bl: (run.bold ?? text.bold) ? 1 : 0, it: (run.italic ?? text.italic) ? 1 : 0, ul: { s: (run.underline ?? text.underline) ? 1 : 0 }, st: { s: (run.strike ?? text.strike) ? 1 : 0 }, cl: { rgb: run.color ?? text.color ?? '#000000' } } }) })
    rich = { body: { dataStream: `${text.text}\r\n`, textRuns, paragraphs: [...text.text.matchAll(/\n/g)].map(match => ({ startIndex: match.index })).concat([{ startIndex: text.text.length }]), sectionBreaks: [{ startIndex: text.text.length + 1 }] } }
  }
  return json({ text: text.text, ...(rich ? { dataModel: { doc: rich, ha: { left: 1, center: 2, right: 3, justify: 4, distributed: 5 }[text.align ?? 'left'], va: { top: 1, middle: 2, bottom: 3 }[text.verticalAlign ?? 'top'] } } : { isRichText: false, fontFamily: text.fontFamily, fontSize: text.fontSize, color: text.color, bold: text.bold, italic: text.italic, underline: text.underline }),
    isHorizontal: !text.direction || text.direction === 'horizontal', textDirection: direction[text.direction ?? 'horizontal'],
    textWrap: text.wrap === false ? 'none' : 'square', autoFitType: { none: 'noAutoFit', shrink: 'normAutoFit', resize: 'spAutoFit' }[text.autoFit ?? 'none'],
    verticalOverflow: text.overflow, fontScale: text.fontScale, lineSpaceReduction: text.lineSpaceReduction, officeTextGeometry: text.geometry,
    ...publicEffects(text.effects) })
}
function publicInstruction(instruction: SheetSmartArtInstruction): SheetShapePublicRecord {
  return json({ operation: instruction.operation, scope: instruction.scope, parameters: instruction.parameters ?? Object.entries(instruction.attributes).map(([name, value]) => ({ name, value })), text: instruction.text, children: instruction.children.map(publicInstruction) })
}
function publicSmartArt(data: SheetSmartArtData, options: SheetShapePublicOptions): SheetShapePublicRecord {
  return json({ version: 1, viewport: data.viewport, layout: { id: data.layout.id, category: data.layout.category, editCapabilities: { maxDepth: data.layout.maxDepth, supportsAssistant: data.layout.supportsAssistant ?? false, supportsAddAfter: data.layout.supportsAddAfter } },
    style: { quickStyleId: data.quickStyleId, colorStyleId: data.colorStyleId }, direction: data.direction === 'rtl' ? 'rightToLeft' : 'leftToRight', rootNodeIds: data.rootNodeIds,
    nodes: Object.fromEntries(Object.entries(data.nodes).map(([key, node]) => [key, { ...node, role: node.role === 'node' ? 'content' : node.role, fontSizeMode: node.fontSizeMode === 'automatic' ? 'auto' : node.fontSizeMode, text: publicText(node.text, options), formatOverrides: node.formatOverrides ? { fontColor: node.formatOverrides.color, fontFamily: node.formatOverrides.family, horizontalAlignment: node.formatOverrides.alignment, textWrap: node.formatOverrides.wrap } : undefined }])),
    presentationShapeOrder: data.presentationOrder, presentationShapes: Object.fromEntries(Object.entries(data.presentationShapes).map(([key, shape]) => [key, { id: shape.id, name: shape.name, role: shape.role, dataNodeIds: shape.dataNodeIds,
      transform: shape.geometry, textTransform: shape.textGeometry, presentationPointId: shape.presentationPointId, textSource: shape.textSource, textBodyPadding: shape.textBodyPadding, styleReference: shape.styleReference ? publicInstruction(shape.styleReference) : undefined,
      shapeData: { ...sheetShapeDataToPublic(shape.data, options), shapeType: shape.source.preset, adjustValues: shape.source.adjustments, ...(shape.source.geometry ? { customGeometry: sheetShapeGeometryToPublic(shape.source.geometry) } : {}) },
      sourcePresentationShapeId: shape.sourceId, targetPresentationShapeId: shape.targetId, textBindings: shape.textBindings?.map(binding => ({ dataNodeId: binding.nodeId, paragraphIndex: binding.paragraphIndex })) }])),
    topology: data.topology ? { pointOrder: data.topology.pointOrder, points: Object.fromEntries(Object.entries(data.topology.points).map(([key, point]) => [key, { id: point.id, kind: point.kind, properties: point.properties, connectionId: point.connectionId, layoutVariableOrder: point.layoutVariableOrder ?? [], layoutVariables: point.layoutVariables ?? {}, text: point.text ? publicText(point.text, options) : undefined, propertyProgram: point.program ? publicInstruction(point.program) : undefined,
      formatOverrides: point.formatOverrides ? { fontColor: point.formatOverrides.color, fontFamily: point.formatOverrides.family, horizontalAlignment: point.formatOverrides.alignment, textWrap: point.formatOverrides.wrap } : undefined, shapeData: point.data ? sheetShapeDataToPublic(point.data, options) : undefined }])),
      connectionOrder: data.topology.connectionOrder, connections: Object.fromEntries(Object.entries(data.topology.connections).map(([key, relation]) => [key, { ...relation, destinationId: relation.targetId, targetId: undefined, destinationOrder: relation.targetOrder, targetOrder: undefined }])) } : undefined,
    definitions: data.definitions ? Object.fromEntries(Object.entries(data.definitions).map(([key, instruction]) => [key, publicInstruction(instruction)])) : undefined, structureDirty: data.structureDirty })
}
export function sheetSmartArtToPublic(data: SheetSmartArtData, options: SheetShapePublicOptions = {}): SheetShapePublicRecord { return publicSmartArt(data, options) }
export function sheetShapeTextToPublic(text: SheetShapeText, options: SheetShapePublicOptions = {}): SheetShapePublicRecord { return publicText(text, options) }
const publicArrow = (arrow: SheetShapeArrow | undefined) => arrow ? { type: { none: 0, triangle: 1, open: 2, diamond: 3, stealth: 4, oval: 5 }[arrow.kind], size: { small: 1, medium: 2, large: 3 }[arrow.length ?? 'medium'], officeWidth: arrow.width } : undefined
export function sheetShapeDataToPublic(data: SheetShapeData, options: SheetShapePublicOptions = {}): SheetShapePublicRecord {
  const stroke = data.stroke, binding = data.formulaBinding, connector = data.connector
  return json({ fill: data.fill ? publicFill(data.fill) : undefined,
    stroke: stroke ? { color: stroke.fill.color, opacity: stroke.fill.opacity, width: stroke.width, lineStrokeType: stroke.fill.kind === 'none' ? 1 : stroke.fill.kind === 'gradient' ? 3 : 2,
      dashType: dash.indexOf(stroke.dash ?? 'solid') + 1, capType: { flat: 1, round: 2, square: 3 }[stroke.cap ?? 'flat'], lineJoinType: { miter: 1, round: 2, bevel: 3 }[stroke.join ?? 'miter'],
      sketchType: { none: 1, curved: 2, freehand: 3, handDrawn: 4 }[data.sketch ?? 'none'], officeFill: publicFill(stroke.fill) } : undefined,
    isTextBox: data.isTextBox, shapeText: data.text ? publicText(data.text, options) : undefined, textRectPadding: data.text?.padding, ...publicEffects(data.effects),
    formulaBinding: binding ? { formula: binding.formula, animationEnabled: binding.animationEnabled, numberFormat: binding.numberFormat === undefined ? undefined : { pattern: binding.numberFormat }, lastValue: binding.lastValue === undefined ? undefined : { v: binding.lastValue } } : undefined,
    points: connector ? [connector.start, ...(connector.route ?? []), connector.end].map(({ x, y }) => ({ x, y })) : undefined,
    relation: connector ? { from: connector.start.shapeId === undefined ? undefined : { shapeId: connector.start.shapeId, cxnIndex: connector.start.connectionIndex }, to: connector.end.shapeId === undefined ? undefined : { shapeId: connector.end.shapeId, cxnIndex: connector.end.connectionIndex } } : undefined,
    ln: connector || stroke?.startArrow || stroke?.endArrow ? { startArrow: publicArrow(connector?.startArrow ?? stroke?.startArrow), endArrow: publicArrow(connector?.endArrow ?? stroke?.endArrow) } : undefined,
    smartArt: data.smartArt ? publicSmartArt(data.smartArt, options) : undefined })
}
export function sheetShapeToPublicSnapshot(raw: ShapeRenderInput, options: SheetShapePublicOptions = {}): UniverSheetShapeSnapshot {
  const shape = normalizeShapeRenderInput(raw), shapeType = shape.source.kind === 'preset' ? shape.source.preset : 'none',
    geometry = shape.source.kind === 'custom' ? shape.source.geometry : shape.source.kind === 'path' ? parseSheetShapeSvgPath(shape.source.path, shape.source.viewBox) : undefined
  return json({ id: shape.id, name: shape.name, shapeType, shapeData: { ...sheetShapeDataToPublic(shape.shapeData ?? { version: 1 }, options), shapeType,
    adjustValues: shape.source.kind === 'path' ? undefined : shape.source.adjustments,
    ...(geometry ? { isCustom: true, customGeometry: sheetShapeGeometryToPublic(geometry) } : {}) } })
}
/** Drawing manager owns the frame; SHEET_SHAPE_PLUGIN owns only shape content.
 * The extension carries the exact affine/source data for our own snapshots. */
export function sheetShapeToPublicDrawing(workbook: WorkbookModel, sheet: SpreadsheetSheet, raw: SheetDrawingShapeDTO, options: SheetShapePublicOptions = {}): SheetShapePublicRecord {
  const shape = normalizeSheetShape(raw, sheet.id), ole = readOfficeOleOccurrence(shape.metadata), axes = sheetClipboardObjectAxes(workbook, sheet), geometry = sheetShapeDrawingGeometry(shape, axes), frame = sheetShapeFrame(shape, axes),
    from = shape.placement?.kind === 'position' || shape.placement?.kind === 'both' ? shape.placement.from : sheetImagePublicMarker(sheetImageAnchorAt(axes, frame.left, frame.top)),
    to = shape.placement?.kind === 'both' ? shape.placement.to : sheetImagePublicMarker(sheetImageAnchorAt(axes, frame.left + frame.width, frame.top + frame.height)),
    display = shapeAffineTransform({ ...shape, geometry }), drawing = json({ unitId: workbook.id, subUnitId: sheet.id, drawingId: shape.id, drawingType: ole ? OFFICE_OLE_DRAWING_TYPE : 1, name: shape.name, description: shape.description, hidden: shape.visible === false, selectable: shape.selectable !== false,
    ...(ole ? { oleAttachmentId: ole.attachmentId, oleFileName: ole.fileName, oleOnlineUnit: ole.onlineUnit } : {}),
    anchorType: shape.placement?.kind === 'none' ? '2' : shape.placement?.kind === 'both' ? '1' : '0',
    axisAlignSheetTransform: { from, to }, sheetTransform: { from, to }, transform: { left: display.left, top: display.top, width: display.width, height: display.height,
      angle: display.rotation, flipX: display.flipX, flipY: display.flipY } })
  return { ...drawing, officeSheetShape: shape, officeSheetShapeProjection: sheetShapePublicProjectionProof({ ...sheetShapeToPublicSnapshot(shape, options) }, drawing, shape) }
}
export function exportSheetShapeResource(workbook: WorkbookModel, options: SheetShapePublicOptions = {}): { name: typeof SHEET_SHAPE_PLUGIN; data: string } | undefined {
  const resources = Array.isArray(workbook.metadata?.sheetImagePublicResources) ? workbook.metadata.sheetImagePublicResources : [], previous = resources.find(value => value && typeof value === 'object' && Reflect.get(value, 'name') === SHEET_SHAPE_PLUGIN),
    raw = previous && typeof Reflect.get(previous, 'data') === 'string' ? JSON.parse(Reflect.get(previous, 'data') as string) as unknown : {},
    source: Record<string, unknown> = raw && typeof raw === 'object' && !Array.isArray(raw) ? raw as Record<string, unknown> : {}
  const entries = workbook.sheets.flatMap(sheet => {
    const consumed = new Set(Array.isArray(sheet.metadata?.sheetShapePublicDrawingIds) ? sheet.metadata.sheetShapePublicDrawingIds : []), current = new Set(sheet.shapes?.map(shape => shape.id) ?? []), old = Array.isArray(source[sheet.id]) ? source[sheet.id] as unknown[] : [],
      retained = old.filter(value => { const id = value && typeof value === 'object' ? Reflect.get(value, 'id') : undefined; return typeof id !== 'string' || !consumed.has(id) && !current.has(id) }),
      rows = [...retained, ...(sheet.shapes ?? []).filter(shape => !readOfficeOleOccurrence(shape.metadata)).map(shape => sheetShapeToPublicSnapshot(shape, options))]
    return rows.length ? [[sheet.id, rows]] : []
  })
  return entries.length ? { name: SHEET_SHAPE_PLUGIN, data: JSON.stringify(Object.fromEntries(entries)) } : undefined
}
