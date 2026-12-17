import { DocWrapStyle } from '../../../domain/document-kinds'
import { documentNoteBlockLabels, documentNoteLabelClip, documentNoteLabelImageId } from '../layout/document-note-image-label'
import { documentListMarkerBounds, documentListMarkerHighlight } from '../layout/document-list-marker-hit'
import { sameDocumentBlockHost as sameMarkerHost } from '../model/document-block-host'
import { logicalTableBounds, logicalTableLine, verticalTablePosition } from '../layout/document-table-vertical'
import { hasEastAsianLetters } from '../model/document-font'
import type { DocumentModel } from '../../../domain/model'
import type { DrawCommand, RenderRect, RenderScene } from '../../../rendering/contracts'
import { intersectRect, parseColor } from '../../../rendering/geometry'
import { documentCaretCommand } from './document-caret'
import { editorOutlineCommands } from '../../../rendering/editor-outline.ts'
import type { DocumentSelection } from '../model/document-model'
import { documentTextColor, findDocumentBlock, orderedSelection, sameTarget, selectionCollapsed, tableForBlock, targetKey, textTargets, type TextTarget } from '../model/document-model'
import { caretRect, lineForPoint, documentStoryCaret, type DocumentLayout, type LayoutStoryLine } from '../layout/document-layout'
import { codeBlockData, tokenizeCode, type CodeToken, type CodeTokenKind, type DocumentCodeBlockData } from '../code-blocks/code-blocks.ts'
import { documentTocHighlightLayout } from '../toc/document-toc-layout'
import { appendDocumentTableFrame, documentTableSpacedFrames } from './document-table-scene'
import { documentTablePageBounds } from '../layout/document-table-interaction'
import { appendDocumentTableCell, documentTableExposedEdges } from './document-table-scene'
import { documentTableGrid } from '../model/document-table-grid'
import { documentTableViewRange } from '../model/document-table-selection'
import { documentTableDesktopSelectionSlices } from '../layout/document-table-controls'
import { documentTableDisplayFragments } from '../layout/document-table-touch-slice'
import { documentTableSelectionFrame } from '../layout/document-table-touch'
import type { DocumentTableGesturePreview } from '../layout/document-table-interaction'
import { documentUsesTraditionalPagination } from '../model/document-paragraph-pagination'
import { documentBlockHostId, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { resolveDocumentBlockHost } from '../services/document-block-host'
import { appendDocumentContainerDecoration } from './document-container-scene'
import type { LayoutAuxiliaryContent, LayoutGlyph, LayoutImage, LayoutNoteDecoration, LayoutRect } from '../layout/document-layout-types'
import { documentPageFlowAxis, documentPageStartAt } from '../layout/document-viewport'
import { documentHorizontalSceneOrigin, type DocumentHorizontalView } from '../layout/document-view-scale'
import { documentGlyphSourceRangeRect } from '../layout/document-form-comb-layout'
import { documentImageFrameGeometry, type DocumentImageFrame } from '../layout/document-image-layout'
import type { DocumentPageWatermarkSources } from '../watermark/document-watermark-page-cache'
import { appendDocumentPageWatermarks } from './document-author-watermark-scene'
import type { DocumentShapeRasterSources } from '../shapes/document-shape-raster'
import { invertDrawingAffine, multiplyDrawingAffine, type DrawingAffineGeometry } from '../../../domain/drawing-affine'
import type { DocumentLayoutShape } from '../layout/document-shape-layout'
import { documentShapeCanvasTransformer, documentShapeCanvasControlPolygon, type DocumentShapeCanvasTransformer } from '../controllers/document-shape-canvas'
import {documentLayoutCharts} from '../layout/document-chart-layout'
import {drawDocumentChart} from '../charts/document-chart-render'
import type {DocumentChartRenderSources} from '../charts/document-chart-render-owner'
import {documentChartPermissionTargets} from '../charts/document-chart-model'
import {resolveDocumentPermission,type DocumentPermissionContext} from '../permissions/document-permissions'
import type {DocumentCanvasDrawing} from '../controllers/document-drawing-canvas'
import type {DocumentDrawingRef} from '../../../domain/document-shapes'
import {drawingDescendants,drawingRefKey,indexDrawingState,readDrawingState} from '../../drawing-groups/drawing-group-model'
import {documentDrawingEffectiveProperties} from '../shapes/document-drawing-state'
import type { DocumentGlyphRasterOwner } from './document-glyph-raster'
import { DocumentTextScenePainter } from './document-text-scene'
import { documentGridInkGlyph } from '../layout/document-grid-ink'
import { documentRevisionOnLine, type DocumentRevisionMarkerIndex } from './document-revision-markers'
import { appendDocumentSpellingWaves, type DocumentSpellingLinePiece } from './document-spelling-markers'
import type { DocumentSpellingMatch } from '../spelling/document-spelling-model'
import type { OfficePresenceMember } from '../../collaboration/office-presence-value'
import { appendDocumentPresence } from './document-presence-scene'
import { officeOleCarriers } from '../../attachments/office-ole-carriers'
import { readOfficeOleResource } from '../../attachments/office-ole-resource'
import { officeOleCanvasCommands } from '../../attachments/office-ole-canvas'

export interface DocumentViewport extends DocumentHorizontalView { width: number; height: number; scrollLeft: number; scrollTop: number; zoom: number }
/** Resolved host tokens for editing chrome. Author colors and paper stay in the document model. */
export interface DocumentSceneInteractionTheme {
  background: string; pageBorder: string; pageShadow: string; primary: string; handle: string
  selection: string; inactiveSelection: string; caret: string; search: string; composing: string; error: string
  placeholderBackground: string; placeholderBorder: string; placeholderText: string; fontFamily: string
}
export interface DocumentSceneOptions { listTextRanges?: readonly DocumentSelection[]; listMarkerSelection?: ReadonlyMap<string, 'numbered' | 'bullet'>; interactionTheme?: DocumentSceneInteractionTheme; revisionMarkers?: DocumentRevisionMarkerIndex; spellingMatches?: readonly DocumentSpellingMatch[] }
export interface DocumentSceneOptions { shapeSelection?: DocumentLayoutShape; shapePreview?: { key: string; geometry: DrawingAffineGeometry }; shapeHandles?: boolean }
export interface DocumentSceneOptions {permission?:DocumentPermissionContext}
export interface DocumentSceneOptions {charts?:DocumentChartRenderSources;chartHover?:{key:string;commands:readonly DrawCommand[]}}
export interface DocumentSceneOptions { glyphRaster?: DocumentGlyphRasterOwner }
/** Optional editor-owned output. A separated caret is composited over content,
 * like ONLYOFFICE's independent Word WO caret host (sdk-all.js:13422).
 * The caller owns this array and must not mutate retained scene commands.
 */
export interface DocumentSceneOptions { caretCommands?: DrawCommand[] }
export interface DocumentSceneOptions { remotePresence?: readonly OfficePresenceMember[] }
export interface DocumentSceneOptions {drawingHandles?:boolean;drawingSelection?:readonly DocumentCanvasDrawing[];drawingPreview?:{refs:readonly DocumentDrawingRef[];transform:import('../../../domain/drawing-affine').DrawingAffineMatrix}}
export interface DocumentSceneOptions { drawingControls?: ReadonlyMap<string,DocumentShapeCanvasTransformer> }
export interface DocumentSceneOptions { imageSelectionKey?: string }
export interface DocumentSceneOptions { tableDeleteHeaders?: readonly LayoutRect[]; mobileFocusedTableId?: string; mobileTableSliceKey?: string; desktopTableSliceKey?: string }
export interface DocumentImageScenePreview { imageId: string; page?: number; rectangle: DocumentImageFrame; wrappingStyle?: LayoutImage['wrappingStyle'] }
export interface DocumentSceneOptions { tableFocus?: DocumentSelection['tableSelection']; objectFocus?: boolean; printing?: boolean; shapes?: DocumentShapeRasterSources; authorWatermarks?: DocumentPageWatermarkSources; selection: DocumentSelection; focused: boolean; caretVisible: boolean; composing: boolean; images: Map<string, HTMLImageElement>; imageSelection?: DocumentImageFrame; imageSelections?: DocumentImageFrame[]; imageHandles?: boolean; imagePreview?: DocumentImageScenePreview; imagePreviews?: DocumentImageScenePreview[]; imageHandleColor?: string; tocPrimaryColor?: string; formulaErrorColor?: string; tableGesture?: DocumentTableGesturePreview; searchMatches?: Array<{ target: TextTarget; start: number; end: number; host?: DocumentAuxiliaryBlockHost }>; host?: DocumentAuxiliaryBlockHost; selectionModel?: DocumentModel; selectionLayout?: DocumentLayout; story?: { location: { page: number; area: 'header' | 'footer' }; selection: { start: number; end: number } } }

export function sceneFromDocument(model: DocumentModel, layout: DocumentLayout, viewport: DocumentViewport, options: DocumentSceneOptions): RenderScene {
  const commands: DrawCommand[] = []
  const editor = options.printing ? undefined : options
  const story = editor?.story
  const interaction = options.interactionTheme
  const selectionFill = options.focused ? interaction?.selection ?? '#bdd8ff' : interaction?.inactiveSelection ?? '#dde6f2'
  const primaryColor = interaction?.primary ?? options.tocPrimaryColor ?? '#1677ff'
  const handleColor = interaction?.handle ?? options.imageHandleColor ?? '#ffffff'
  const caretColor = interaction?.caret ?? '#24569c'
  const errorColor = interaction?.error ?? options.formulaErrorColor ?? '#ff4d4f'
  options.glyphRaster?.beginFrame()
  const scale = viewport.zoom / 100
  if (!Number.isFinite(scale) || scale <= 0) return {
    width: viewport.width, height: viewport.height, background: interaction?.background ?? '#eef1f5', commands,
  }
  const drawingProperties=documentDrawingEffectiveProperties(model)
  const drawingLayers=new Map<DrawCommand,{page:number;front:boolean}>(),pushDrawing=(command:DrawCommand,page:number,front:boolean)=>{commands.push(command);drawingLayers.set(command,{page,front})}
  const { x: pageOffsetX, y: pageOffsetY } = sceneOffset(layout, viewport)
  const x = (value: number) => pageOffsetX + value * scale
  const y = (value: number) => pageOffsetY + value * scale
  const rect = (source: RenderRect): RenderRect => ({ x: x(source.x), y: y(source.y), width: source.width * scale, height: source.height * scale })
  const visible = (source: RenderRect) => y(source.y + source.height) >= -20 && y(source.y) <= viewport.height + 20 && x(source.x + source.width) >= -20 && x(source.x) <= viewport.width + 20
  const visibleTextLine = (line: LayoutStoryLine) => visible(line) || line.tabBars?.some(position => visible(line.verticalBaseline == null
    ? { x: position, y: line.y, width: 1, height: line.height }
    : { x: line.x, y: verticalTablePosition(line, position - line.x), width: line.width, height: 1 }))
  // Fixed Univer Documents/Liquid traverse physical pages along their selected
  // page axis; content and hit testing share these projected page positions.
  const visiblePages = new Set<number>()
  const pageAxis = layout.pageLayoutType === 'horizontal' ? 'x' : documentPageFlowAxis(layout.pages)
  let pageIndex = scale > 0 ? documentPageStartAt(layout.pages,
    pageAxis === 'x' ? (-20 - pageOffsetX) / scale : (-20 - pageOffsetY) / scale, pageAxis) : 0
  for (; pageIndex < layout.pages.length; pageIndex++) {
    const page = layout.pages[pageIndex]!
    if (scale > 0 && (pageAxis === 'x' ? x(page.x) > viewport.width + 20 : y(page.y) > viewport.height + 20)) break
    if (visible(page)) visiblePages.add(page.index)
  }
  const auxiliaryByPage = new Map<number, Array<LayoutAuxiliaryContent | LayoutNoteDecoration>>()
  for (const fragments of [layout.auxiliaryContent, layout.noteDecorations]) for (const fragment of fragments ?? []) {
    if (!visiblePages.has(fragment.page)) continue
    const page = auxiliaryByPage.get(fragment.page)
    if (page) page.push(fragment)
    else auxiliaryByPage.set(fragment.page, [fragment])
  }
  const bodyFrames = new Map<number, NonNullable<DocumentLayout['tableFragments']>>()
  for (const fragment of layout.tableFragments ?? []) {
    if (!visiblePages.has(fragment.page) || !fragment.rows[0]?.spacingFrame) continue
    const entries = bodyFrames.get(fragment.page)
    if (entries) entries.push(fragment)
    else bodyFrames.set(fragment.page, [fragment])
  }
  const visibleLines = [...visiblePages].flatMap(page => [...(layout.pageContent[page]?.lines ?? []),
    ...(auxiliaryByPage.get(page) ?? []).flatMap(content => content.lines)])
  const chartsByPage = new Map<number, ReturnType<typeof documentLayoutCharts>>()
  for (const chart of documentLayoutCharts(layout, visibleLines)) {
    const page = chartsByPage.get(chart.page)
    if (page) page.push(chart)
    else chartsByPage.set(chart.page, [chart])
  }
  const appendTabBars = (line: LayoutStoryLine, clip: RenderRect) => {
    const color = documentTextColor(line.glyphs[0]?.run.color ?? model.defaultStyle?.text.color ?? '#1f2937')
    for (const position of line.tabBars ?? []) commands.push({ kind: 'line', x1: x(position), y1: y(line.y), x2: x(position), y2: y(line.y + line.height),
      color, width: Math.max(0.7, scale), clip })
  }
  const imagePreview = editor?.imagePreview, shapePreview = editor?.shapePreview
  const imagePreviews = new Map([...(imagePreview ? [imagePreview] : []), ...(editor?.imagePreviews ?? [])].map(preview => [preview.imageId, preview]))
  const oleImages = new Map(officeOleCarriers(model).filter(carrier => carrier.kind === 'document' && carrier.imageId)
    .map(carrier => [carrier.kind === 'document' ? carrier.imageId! : '', carrier]))
  const oleFiles = readOfficeOleResource(model).files
  const projectedImage = (image: LayoutImage): LayoutImage => {
    const preview = imagePreviews.get(image.blockId)
    return preview && (preview.page === undefined || preview.page === image.page)
      ? { ...image, ...preview.rectangle, wrappingStyle: preview.wrappingStyle ?? image.wrappingStyle } : image
  }
  const appendImage = (image: LayoutImage, source: HTMLImageElement, clip: RenderRect) => {
    if(drawingProperties.get('image:'+image.blockId)?.visible===false)return
    if(image.localGeometry){const geometry=image.localGeometry,crop=image.crop;pushDrawing({kind:'image',x:0,y:0,width:geometry.width,height:geometry.height,source,clip,drawingRef:{kind:'image',id:image.blockId},
      matrix:multiplyDrawingAffine({a:scale,b:0,c:0,d:scale,e:x(image.x),f:y(image.y)},geometry.matrix),...(crop?{sourceRect:{x:crop.left,y:crop.top,width:1-crop.left-crop.right,height:1-crop.top-crop.bottom}}:{})},image.page,image.wrappingStyle===DocWrapStyle.InFrontOfText);return}
    const width = image.paintWidth ?? image.width, height = image.paintHeight ?? image.height, crop = image.crop
    pushDrawing({ kind: 'image', x: x(image.x + (image.width - width) / 2), y: y(image.y + (image.height - height) / 2),drawingRef:{kind:'image',id:image.blockId},
      width: width * scale, height: height * scale, source, clip, rotation: image.angle, flipX: image.flipX, flipY: image.flipY,
      ...(crop ? { sourceRect: { x: crop.left, y: crop.top, width: 1 - crop.left - crop.right, height: 1 - crop.top - crop.bottom } } : {}) },image.page,image.wrappingStyle===DocWrapStyle.InFrontOfText)
  }
  const appendOle = (image: LayoutImage, clip: RenderRect): boolean => {
    const carrier = oleImages.get(image.blockId)
    if (!carrier) return false
    const local = image.localGeometry, width = local?.width ?? image.paintWidth ?? image.width,
      height = local?.height ?? image.paintHeight ?? image.height, angle = (image.angle ?? 0) * Math.PI / 180,
      sx = image.flipX ? -1 : 1, sy = image.flipY ? -1 : 1,
      a = Math.cos(angle) * sx, b = Math.sin(angle) * sx, c = -Math.sin(angle) * sy, d = Math.cos(angle) * sy
    const matrix = local ? multiplyDrawingAffine({ a: scale, b: 0, c: 0, d: scale, e: x(image.x), f: y(image.y) }, local.matrix)
      : { a: a * scale, b: b * scale, c: c * scale, d: d * scale,
        e: x(image.x + image.width / 2 - a * width / 2 - c * height / 2),
        f: y(image.y + image.height / 2 - b * width / 2 - d * height / 2) }
    for (const command of officeOleCanvasCommands(carrier.occurrence, width, height,
      carrier.occurrence.attachmentId ? oleFiles[carrier.occurrence.attachmentId] : undefined)) {
      pushDrawing({ ...command, matrix, clip, drawingRef: { kind: 'image', id: image.blockId } }, image.page, image.wrappingStyle === DocWrapStyle.InFrontOfText)
    }
    return true
  }
  const appendShapes = (page: number, front: boolean) => {
    for(const placed of chartsByPage.get(page) ?? []){
      if ((placed.chart.placement.wrappingStyle === DocWrapStyle.InFrontOfText) !== front) continue
      if(!visible(placed)||drawingProperties.get('chart:'+placed.chart.id)?.visible===false||options.permission&&!resolveDocumentPermission(model.permissionRules??[],options.permission,'view',documentChartPermissionTargets(model,placed.chart.id)).allowed)continue
      const clip=placed.clip?intersectRect(rect(layout.pages[page]!),rect(placed.clip)):rect(layout.pages[page]!),matrix=multiplyDrawingAffine({a:scale,b:0,c:0,d:scale,e:pageOffsetX,f:pageOffsetY},placed.geometry.matrix)
      const cached=options.charts?.get(placed.chart.id)
      for(const command of options.charts?cached??[]:drawDocumentChart(placed.chart))pushDrawing({...command,drawingRef:{kind:'chart',id:placed.chart.id},clip,matrix:command.matrix?multiplyDrawingAffine(matrix,command.matrix):matrix,...(command.clip?{localClip:command.clip}:{})},page,front)
      if (editor?.chartHover?.key === placed.key) for (const command of editor.chartHover.commands)
        pushDrawing({ ...command, drawingOverlay: true, drawingRef: { kind: 'chart', id: placed.chart.id }, clip,
          matrix: command.matrix ? multiplyDrawingAffine(matrix, command.matrix) : matrix, ...(command.clip ? { localClip: command.clip } : {}) }, page, front)
    }
    for (const { shape, raster } of [...options.shapes?.values() ?? []].filter(entry => entry.shape.page === page
      && (entry.shape.shape.placement.wrappingStyle === DocWrapStyle.InFrontOfText) === front).sort((a, b) => a.shape.layer - b.shape.layer)) {
      if (!visible(shape) || drawingProperties.get('shape:'+shape.shape.id)?.visible===false || raster.command.kind !== 'image') continue
      const clip = shape.clip ? intersectRect(rect(layout.pages[page]!), rect(shape.clip)) : rect(layout.pages[page]!)
      const command = raster.command, preview = shapePreview?.key === shape.key ? shapePreview : undefined
      const matrix = preview ? multiplyDrawingAffine(multiplyDrawingAffine(preview.geometry.matrix,invertDrawingAffine(shape.geometry.matrix)),command.matrix!) : command.matrix!
      pushDrawing({ ...command, matrix: multiplyDrawingAffine({ a: scale, b: 0, c: 0, d: scale, e: pageOffsetX, f: pageOffsetY }, matrix), clip },page,front)
    }
  }
  const primary = parseColor(primaryColor).slice(0, 3).map(value => Math.round(value * 255)).join(', ')
  const selectionModel = editor?.selectionModel ?? model, selectionLayout = editor?.selectionLayout ?? layout
  const tableView = story ? undefined : editor?.tableFocus ?? (editor?.objectFocus ? undefined : editor?.selection.tableSelection)
  // Univer v1.6.3 Documents._drawBorder snaps traditional table ink in the viewport, not its layout.
  const snapTableBorders = editor !== undefined && documentUsesTraditionalPagination(model)
  const tableBlock = tableView && findDocumentBlock(selectionModel, tableView.tableId), table = tableBlock && tableForBlock(tableBlock)
  let structuralView: typeof tableView
  if (table && tableView && (!editor?.tableGesture || editor.tableGesture.resize === 'hover')) {
    try { structuralView = { ...tableView, range: documentTableViewRange(documentTableGrid(table), tableView) } }
    catch { /* A stale structural selection has no overlay. */ }
  }
  for (const pageIndex of visiblePages) {
    const page = layout.pages[pageIndex]!
    if (editor) commands.push({ kind: 'rect', ...rect({ ...page, x: page.x + 3, y: page.y + 4 }), fill: interaction?.pageShadow ?? '#dce1e8' })
    commands.push({ kind: 'rect', ...rect(page), fill: '#ffffff', ...(editor ? { stroke: interaction?.pageBorder ?? '#d9dfe7', strokeWidth: 1, pixelSnap: true } : {}) })
    appendDocumentPageWatermarks(commands, page, rect(page), options.authorWatermarks, 'behindText')
    const headerFooter = layout.pageHeaderFooters?.[page.index]
    if (headerFooter && !headerFooter.isParityBlank) {
      const append = (lines: readonly LayoutStoryLine[], area: 'header' | 'footer') => {
        const storySelection = story?.location.page === page.index && story.location.area === area ? story.selection : undefined
        const selectedStart = storySelection ? Math.min(storySelection.start, storySelection.end) : 0
        const selectedEnd = storySelection ? Math.max(storySelection.start, storySelection.end) : 0
        for (const line of lines) {
          if (!visibleTextLine(line)) continue
          appendTabBars(line, rect(page))
          const textCommands: DrawCommand[] = [], decorationCommands: DrawCommand[] = [],
            painter = new DocumentTextScenePainter(textCommands, { x, y, scale, clip: rect(page), raster: options.glyphRaster, printing: options.printing })
          for (const glyph of line.glyphs) {
            const color = documentTextColor(glyph.run.color)
            const baseline = line.baseline + (glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * 0.4 : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * 0.2 : 0)
            if (glyph.run.highlight) commands.push({ kind: 'rect', ...rect(glyph), fill: glyph.run.highlight, clip: rect(page) })
            const selectionRect = storySelection && documentGlyphSourceRangeRect(glyph, selectedStart, selectedEnd)
            if (selectionRect) commands.push({ kind: 'rect', ...rect(selectionRect), fill: selectionFill, clip: rect(page) })
            painter.append(documentGridInkGlyph(glyph), baseline, color)
            if (glyph.run.underline) decorationCommands.push({ kind: 'line', x1: x(glyph.x), y1: y(baseline + 2), x2: x(glyph.x + glyph.width), y2: y(baseline + 2), color, width: Math.max(0.7, scale), clip: rect(page) })
            if (glyph.run.strike) decorationCommands.push({ kind: 'line', x1: x(glyph.x), y1: y(baseline - glyph.run.fontSize * 0.4), x2: x(glyph.x + glyph.width), y2: y(baseline - glyph.run.fontSize * 0.4), color, width: Math.max(0.7, scale), clip: rect(page) })
          }
          painter.flush(); commands.push(...textCommands, ...decorationCommands)
        }
        if (storySelection && editor?.focused && editor.caretVisible && selectedStart === selectedEnd) {
          const caret = documentStoryCaret(lines, selectedStart)
          if (caret && visible(caret.rect)) (editor.caretCommands ?? commands).push(documentCaretCommand(rect(caret.rect), Math.max(1, scale), caretColor, caret.vertical, rect(page)))
        }
      }
      if (!headerFooter.headerBlockLayout) append(headerFooter.headerLayoutLines ?? [], 'header')
      if (!headerFooter.footerBlockLayout) append(headerFooter.footerLayoutLines ?? [], 'footer')
    }
  }
  for (const pageIndex of visiblePages) {
    const body = layout.pageContent[pageIndex], auxiliary = auxiliaryByPage.get(pageIndex) ?? []
    if (!body && !auxiliary.length) continue
    const content = { cells: [...(body?.cells ?? []), ...auxiliary.flatMap(content => content.cells)], images: [...(body?.images ?? []), ...auxiliary.flatMap(content => content.images)],
      dividers: [...(body?.dividers ?? []), ...auxiliary.flatMap(content => content.dividers)], columnSeparators: body?.columnSeparators ?? [],
      containers: [...(body?.containers ?? []), ...auxiliary.flatMap(content => content.containers ?? [])] }
    const frames = [...documentTableSpacedFrames(bodyFrames.get(pageIndex) ?? []),
      ...auxiliary.flatMap(value => documentTableSpacedFrames(value.tableFragments))]
    const backgrounds = [...frames.map(frame => ({ kind: 'frame' as const, item: frame, layer: frame.fragment.depth * 2 })),
      ...content.cells.map(cell => ({ kind: 'cell' as const, item: cell, layer: (cell.depth ?? 0) * 2 })),
      ...content.containers.map(container => ({ kind: 'container' as const, item: container, layer: container.tableDepth === undefined ? -1 : container.tableDepth * 2 - 1 }))]
      .sort((a, b) => a.layer - b.layer || b.item.width * b.item.height - a.item.width * a.item.height)
    const exposed = documentTableExposedEdges(content.cells.filter(cell => visible(cell)))
    const edges: DrawCommand[] = []
    let layer: number | undefined
    const flushEdges = () => {
      for (const edge of edges) commands.push(edge)
      edges.length = 0
    }
    for (const background of backgrounds) {
      if (!visible(background.item)) continue
      if (layer !== background.layer) { flushEdges(); layer = background.layer }
      if (background.kind === 'frame') {
        const { fragment } = background.item
        const bounds = rect(documentTablePageBounds(layout.pages[pageIndex]!, fragment))
        appendDocumentTableFrame(edges, background.item, rect(background.item), rect(fragment),
          fragment.clip ? intersectRect(bounds, rect(fragment.clip)) : bounds, scale, snapTableBorders)
      } else if (background.kind === 'cell') appendDocumentTableCell(commands, background.item, rect(background.item), rect(documentTablePageBounds(layout.pages[pageIndex]!, background.item)), scale,
        background.item.clip ? rect(background.item.clip) : undefined, snapTableBorders, exposed.get(background.item), edges)
      else appendDocumentContainerDecoration(commands, background.item, rect(background.item), background.item.clip
        ? intersectRect(rect(documentTablePageBounds(layout.pages[pageIndex]!, background.item)), rect(background.item.clip)) : rect(layout.pages[pageIndex]!), scale)
    }
    flushEdges()
    for (const divider of content.dividers) {
      if (!visible(divider) || divider.height <= 0 || divider.width <= 0) continue
      const vertical = divider.vertical === true, width = (vertical ? divider.width : divider.height) * scale
      const length = (vertical ? divider.height : divider.width) * scale
      const color = documentTextColor(divider.color === 'auto' ? '#000000' : divider.color ?? '#b3bdca')
      const clip = divider.clip ? intersectRect(rect(documentTablePageBounds(layout.pages[pageIndex]!, divider)), rect(divider.clip)) : rect(layout.pages[pageIndex]!)
      const append = (from: number, to: number) => commands.push({ kind: 'line', x1: x(divider.x) + (vertical ? 0 : from),
        y1: y(divider.y) + (vertical ? from : 0), x2: x(divider.x) + (vertical ? 0 : to),
        y2: y(divider.y) + (vertical ? to : 0), color, width, clip })
      if (!divider.style || divider.style === 'solid') {
        append(0, length)
        continue
      }
      const segment = divider.style === 'dot' ? Math.max(1, width) : Math.max(4, width * 3), gap = Math.max(2, width * 2)
      for (let from = 0; from < length; from += segment + gap) append(from, Math.min(length, from + segment))
    }
    for (const separator of content.columnSeparators) {
      if (visible(separator)) commands.push({ kind: 'line', x1: x(separator.x), y1: y(separator.y), x2: x(separator.x), y2: y(separator.y + separator.height),
        color: '#b3bdca', width: Math.max(1, scale), clip: rect(layout.pages[pageIndex]!) })
    }
    for (const image of content.images.map(projectedImage).filter(image => image.wrappingStyle !== DocWrapStyle.InFrontOfText).sort((a, b) => (a.layer ?? 0) - (b.layer ?? 0))) {
      if (!visible(image) || drawingProperties.get('image:'+image.blockId)?.visible===false) continue
    const source = options.images.get(image.src)
    const clip = image.clip ? intersectRect(rect(documentTablePageBounds(layout.pages[pageIndex]!, image)), rect(image.clip)) : rect(layout.pages[pageIndex]!)
    if (appendOle(image, clip)) continue
    if (source?.complete && source.naturalWidth) appendImage(image, source, clip)
    else {
      commands.push({ kind: 'rect', ...rect(image), fill: interaction?.placeholderBackground ?? '#f1f4f8', stroke: interaction?.placeholderBorder ?? '#ccd5e0', clip })
      commands.push({ kind: 'text', x: x(image.x + 12), y: y(image.y + 22), text: image.alt || '图片', font: `${12 * scale}px ${interaction?.fontFamily ?? 'Arial'}`, color: interaction?.placeholderText ?? '#738096', clip })
    }
    }
    for (const item of [...content.images, ...content.dividers, ...auxiliary.flatMap(entry => entry.sourceBreaks ?? [])]) {
      if (!item.noteBodyLabel) continue
      const imageId = documentNoteLabelImageId(item)
      if (imageId && drawingProperties.get('image:' + imageId)?.visible === false) continue
      const labels = documentNoteBlockLabels(item).filter(label => visible(label.glyph))
      if (!labels.length) continue
      const page = layout.pages[pageIndex]!
      const clip = intersectRect(rect(page), rect(documentNoteLabelClip(item, item.clip ?? page)))
      if (!clip.width || !clip.height) continue
      const painter = new DocumentTextScenePainter(commands, { x, y, scale, clip, raster: options.glyphRaster, printing: options.printing })
      const vertical = item.noteBodyLabel.vertical
      if (!vertical) {
        for (const { glyph, baseline } of labels) painter.append(documentGridInkGlyph(glyph), baseline, documentTextColor(glyph.run.color))
        painter.flush()
      }
      for (const { glyph: physical, baseline } of labels) {
        const glyph = vertical ? { ...physical, width: physical.height, height: physical.width } : physical
        const first = commands.length
        if (vertical) {
          painter.append(documentGridInkGlyph(glyph), baseline, documentTextColor(glyph.run.color))
          painter.flush()
        }
        const color = documentTextColor(glyph.run.color)
        const stroke = (at: number) => commands.push({ kind: 'line', x1: x(glyph.x), y1: y(at),
          x2: x(glyph.x + glyph.width), y2: y(at), color, width: Math.max(0.7, scale), clip })
        if (glyph.run.underline) stroke(baseline + 2)
        if (glyph.run.strike) stroke(baseline - glyph.run.fontSize * 0.4)
        if (vertical) {
          const matrix = vertical === 'up'
            ? { a: 0, b: -1, c: 1, d: 0, e: x(physical.x) - y(physical.y), f: y(physical.y + physical.height) + x(physical.x) }
            : { a: 0, b: 1, c: -1, d: 0, e: x(physical.x + physical.width) + y(physical.y), f: y(physical.y) - x(physical.x) }
          for (let index = first; index < commands.length; index++) commands[index]!.matrix = matrix
        }
      }
    }
    appendShapes(pageIndex, false)
  }
  const tocHighlight = !editor || story || editor.host || tableView ? undefined : documentTocHighlightLayout(model, layout, editor.selection)
  for (const range of tocHighlight?.ranges ?? []) {
    if (!visiblePages.has(range.page) || !visible(range)) continue
    commands.push({ kind: 'rect', ...rect(range), fill: `rgba(${primary}, 0.08)`, clip: rect(layout.pages[range.page]!) })
  }
  // List ranges are local to individual paragraphs. A flat first..last selection
  // would also paint intervening body text and other lists.
  const listRanges = editor?.listTextRanges?.length && !story && !tableView && !editor.drawingSelection?.length
    ? new Map(editor.listTextRanges.map(range => [targetKey(range.anchor), range] as const)) : undefined
  const ordered = editor && !editor.objectFocus && !listRanges && !editor.drawingSelection?.length && !story && !tableView && !selectionCollapsed(editor.selection) ? orderedSelection(selectionModel, editor.selection) : undefined
  const targetOrder = ordered ? new Map(textTargets(selectionModel).map((target, index) => [targetKey(target), index])) : undefined
  const first = ordered ? targetOrder!.get(targetKey(ordered.start)) : undefined
  const last = ordered ? targetOrder!.get(targetKey(ordered.end)) : undefined
  const matchesByTarget = new Map<string, Array<{ start: number; end: number }>>()
  const searchSourceHosts = new Map<string, string | null>()
  const searchTargetKey = (target: TextTarget, host?: DocumentAuxiliaryBlockHost) => {
    let sourceId = ''
    if (host) {
      const hostId = documentBlockHostId(host)
      if (!searchSourceHosts.has(hostId)) {
        try { searchSourceHosts.set(hostId, documentBlockHostId(resolveDocumentBlockHost(model, host).sourceHost)) }
        catch { searchSourceHosts.set(hostId, null) }
      }
      const resolved = searchSourceHosts.get(hostId)
      if (resolved === null || resolved === undefined) return undefined
      sourceId = resolved
    }
    return JSON.stringify([sourceId, targetKey(target)])
  }
  for (const match of editor?.searchMatches ?? []) {
    const key = searchTargetKey(match.target, match.host)
    if (key === undefined) continue
    const matches = matchesByTarget.get(key) ?? []
    matches.push({ start: match.start, end: match.end })
    matchesByTarget.set(key, matches)
  }
  for (const matches of matchesByTarget.values()) matches.sort((a, b) => a.start - b.start)
  const spellingByTarget = new Map<string, Array<{ start: number; end: number }>>()
  if (!editor?.composing) for (const match of editor?.spellingMatches ?? []) {
    const key = searchTargetKey(match.target, match.host)
    if (key === undefined) continue
    const marks = spellingByTarget.get(key) ?? []
    marks.push({ start: match.start, end: match.end }); spellingByTarget.set(key, marks)
  }
  for (const marks of spellingByTarget.values()) marks.sort((a, b) => a.start - b.start)
  const visibleCode = new Map<string, { data: DocumentCodeBlockData; tokens: CodeToken[] } | undefined>()
  for (const physical of visibleLines) {
    const line = logicalTableLine(physical)
    if (!visibleTextLine(physical) && !(line.codeBlock?.gutterClip && visible(line.codeBlock.gutterClip))) {
      const marker = documentListMarkerBounds(physical)
      if (!marker || !visible(marker)) continue
    }
    const clip = line.clip ? intersectRect(rect(documentTablePageBounds(layout.pages[line.page]!, line)), rect(line.clip)) : rect(layout.pages[line.page]!)
    if (clip.width <= 0 || clip.height <= 0) continue
    if (editor?.revisionMarkers && documentRevisionOnLine(editor.revisionMarkers, line.target.cellBlockId ?? line.target.blockId, line.start, line.end)) {
      const markX = Math.max(clip.x + 2, x(line.x) - Math.max(3, 5 * scale))
      commands.push({ kind: 'line', x1: markX, x2: markX, y1: y(line.y) + 1, y2: y(line.y + line.height) - 1,
        color: errorColor, width: Math.max(1.5, 2 * scale), clip })
    }
    const commandStart = commands.length
    const lineTargetIndex = targetOrder?.get(targetKey(line.target))
    const listRange = listRanges && sameMarkerHost(line.host, editor?.host) ? listRanges.get(targetKey(line.target)) : undefined
    const hasSelection = !!listRange || lineTargetIndex !== undefined && first !== undefined && last !== undefined && first <= lineTargetIndex && lineTargetIndex <= last
    const lineMatchKey = searchTargetKey(line.target, line.host)
    const lineMatches = lineMatchKey === undefined ? [] : matchesByTarget.get(lineMatchKey) ?? []
    const lineSpelling = lineMatchKey === undefined ? [] : spellingByTarget.get(lineMatchKey) ?? []
    const spellingPieces: DocumentSpellingLinePiece[] = []
    const start = listRange?.anchor.offset ?? (ordered && sameTarget(line.target, ordered.start) ? ordered.start.offset : 0)
    const end = listRange?.focus.offset ?? (ordered && sameTarget(line.target, ordered.end) ? ordered.end.offset : Number.POSITIVE_INFINITY)
    const codeKey = line.codeBlock && (line.codeBlock.containerId ?? line.target.cellBlockId ?? line.target.blockId)
    if (codeKey && !visibleCode.has(codeKey)) {
      const block = findDocumentBlock(selectionModel, codeKey), data = block && codeBlockData(block)
      visibleCode.set(codeKey, data ? { data, tokens: tokenizeCode(data.source, data.language) } : undefined)
    }
    const code = codeKey ? visibleCode.get(codeKey) : undefined
    if (line.codeBlock && !line.codeBlock.containerId) {
      commands.push({ kind: 'rect', x: x(line.x - 8), y: y(line.y), width: (line.width + 16) * scale, height: line.height * scale, fill: '#f1f4f8', clip })
      if (line.codeBlock.lineNumber === 1) commands.push({ kind: 'rect', x: x(line.x - 8), y: y(line.y), width: (line.width + 16) * scale, height: Math.max(2, scale), fill: '#dce3ec', clip })
      if (code?.data.lineNumbers) commands.push({ kind: 'text', x: x(line.x - 3), y: y(line.baseline), text: String(line.codeBlock.lineNumber), font: `${10 * scale}px Consolas, monospace`, color: '#8a96a5', align: 'right', baseline: 'alphabetic', clip })
    }
    if (line.codeBlock?.containerId && line.codeBlock.showLineNumbers && line.codeBlock.numberVisible) commands.push({ kind: 'text',
      x: x((line.codeBlock.gutterX ?? line.x) - 10), y: y(line.baseline), text: String(line.codeBlock.lineNumber), font: `${10 * scale}px Consolas, monospace`, color: '#8a96a5', align: 'right', baseline: 'alphabetic',
      clip: line.codeBlock.gutterClip ? intersectRect(rect(documentTablePageBounds(layout.pages[line.page]!, line)), rect(line.codeBlock.gutterClip)) : clip })
    if (!options.printing && (line.marker || line.markerStyle?.picture)) {
      const markerKind = editor?.listMarkerSelection?.get(line.target.cellBlockId ?? line.target.blockId)
      if (markerKind && sameMarkerHost(editor?.host, line.host)) {
        const bounds = documentListMarkerHighlight(physical, markerKind, scale)
        const highlight = bounds && physical.verticalBaseline != null
          ? logicalTableBounds(physical, bounds)
          : bounds
        if (highlight) commands.push({ kind: 'rect', x: x(highlight.x), y: y(highlight.y), width: highlight.width * scale,
          height: highlight.height * scale, fill: 'rgba(138,180,248,0.45)', clip })
      }
    }
    if (line.marker) {
      const font = line.markerStyle?.font.replace(/([\d.]+)px/, (_whole, fontSize: string) => `${Number(fontSize) * scale}px`) ?? `${14 * scale}px Arial`
      commands.push({ kind: 'text', x: x(line.markerStyle?.x ?? line.x - 6), y: y(line.baseline), text: line.marker, font,
        color: line.markerStyle ? documentTextColor(line.markerStyle.color) : '#445166', align: line.markerStyle ? 'left' : 'right', baseline: 'alphabetic', clip })
    }
    appendTabBars(line, clip)
    const lineTurn = physical.verticalBaseline == null ? undefined : physical.bottomToTop
      ? { a: 0, b: -1, c: 1, d: 0, e: x(physical.x) - y(physical.y), f: y(physical.y + physical.height) + x(physical.x) }
      : { a: 0, b: 1, c: -1, d: 0, e: x(physical.x + physical.width) + y(physical.y), f: y(physical.y) - x(physical.x) }
    const textCommands: DrawCommand[] = [], decorationCommands: DrawCommand[] = [],
      painter = new DocumentTextScenePainter(textCommands, { x, y, scale, clip, raster: options.glyphRaster, printing: options.printing,
        lineTurn, rotateEastAsian: line.rotateEastAsian })
    for (const glyph of line.glyphs) {
      const textColor = documentTextColor(glyph.run.color)
      const hyperlink = glyph.run.metadata?.link as { textStyleMode?: string; textColorMode?: string } | undefined
      const hyperlinkStyle = glyph.run.href && hyperlink?.textStyleMode !== 'text'
      const hyperlinkColor = hyperlinkStyle && hyperlink?.textColorMode !== 'text' ? '#2563b6' : textColor
      const baselineOffset = glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * 0.4 : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * 0.2 : 0
      const baseline = line.baseline + baselineOffset
      if (glyph.run.highlight) commands.push({ kind: 'rect', ...rect(glyph), fill: glyph.run.highlight, clip })
      for (const match of searchMatchRectangles(lineMatches, glyph)) commands.push({ kind: 'rect', ...rect(match), fill: interaction?.search ?? '#ffe58f', clip })
      for (const mark of searchMatchRectangles(lineSpelling, glyph)) spellingPieces.push({ from: x(mark.x), to: x(mark.x + mark.width),
        baseline: Math.min(y(baseline + 2.5), y(line.y + line.height) - Math.max(1.4, scale * 1.8)) })
      const selectionRect = hasSelection && documentGlyphSourceRangeRect(glyph, start, end)
      if (selectionRect) commands.push({ kind: 'rect', ...rect(selectionRect), fill: selectionFill, clip })
      if (glyph.latex) {
        painter.flush()
        const formulaColor = glyph.latexError ? errorColor : textColor
        if (glyph.latexError) commands.push({ kind: 'rect', ...rect(glyph), fill: 'rgba(0,0,0,0)', stroke: formulaColor, strokeWidth: Math.max(1, scale), clip })
        if (glyph.latex.math) {
          if (!options.glyphRaster) throw new Error('DOC_MATH_RASTER_MISSING: 数学场景缺少公式纹理宿主。')
          const { vector, fontSize } = glyph.latex.math, tile = options.glyphRaster.getMath(vector, fontSize, formulaColor, scale)
          commands.push({ kind: 'image', source: tile.canvas, x: x(glyph.x + tile.bounds.x), y: y(baseline + tile.bounds.y),
            width: tile.bounds.width * scale, height: tile.bounds.height * scale, clip })
        }
        for (const primitive of glyph.latex.primitives) {
          if (primitive.kind === 'text') {
            const font = primitive.font.replace(/([\d.]+)px/, (_whole, fontSize: string) => `${Number(fontSize) * scale}px`)
            commands.push({ kind: 'text', x: x(glyph.x + primitive.x), y: y(baseline + primitive.y), text: primitive.text, font, color: formulaColor, baseline: 'alphabetic', clip })
          } else {
            commands.push({ kind: 'line', x1: x(glyph.x + primitive.x1), y1: y(baseline + primitive.y1), x2: x(glyph.x + primitive.x2), y2: y(baseline + primitive.y2), color: formulaColor, width: Math.max(0.8, primitive.width * scale), clip })
          }
        }
        if (glyph.run.underline || hyperlinkStyle) commands.push({ kind: 'line', x1: x(glyph.x), y1: y(baseline + 2), x2: x(glyph.x + glyph.width), y2: y(baseline + 2), color: formulaColor, width: Math.max(0.7, scale), clip })
        if (glyph.run.strike) commands.push({ kind: 'line', x1: x(glyph.x), y1: y(baseline - glyph.run.fontSize * 0.4), x2: x(glyph.x + glyph.width), y2: y(baseline - glyph.run.fontSize * 0.4), color: formulaColor, width: Math.max(0.7, scale), clip })
        continue
      }
      const token = code && documentCodeTokenAt(code.tokens, glyph.offset + (line.codeBlock?.sourceOffset ?? 0))
      const rotate = line.rotateEastAsian && !glyph.comb && hasEastAsianLetters(glyph.text)
      if (rotate) painter.flush()
      const firstCommand = textCommands.length
      painter.append(documentGridInkGlyph(glyph), baseline, token && glyph.run.metadata?.codeSyntaxHighlight !== false ? codeTokenColor(token.kind) : hyperlinkColor)
      if (rotate) {
        painter.flush()
        const cx = x(glyph.x + glyph.width / 2), cy = y(glyph.y + glyph.height / 2)
        const turn = { a: 0, b: -1, c: 1, d: 0, e: cx - cy, f: cx + cy }
        for (let index = firstCommand; index < textCommands.length; index++) {
          const command = textCommands[index]!
          command.matrix = command.matrix ? multiplyDrawingAffine(turn, command.matrix) : turn
        }
      }
      if (glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom) continue
      if (glyph.run.underline || hyperlinkStyle) decorationCommands.push({ kind: 'line', x1: x(glyph.x), y1: y(baseline + 2), x2: x(glyph.x + glyph.width), y2: y(baseline + 2), color: hyperlinkColor, width: Math.max(0.7, scale), clip })
      if (glyph.run.strike) decorationCommands.push({ kind: 'line', x1: x(glyph.x), y1: y(baseline - glyph.run.fontSize * 0.4), x2: x(glyph.x + glyph.width), y2: y(baseline - glyph.run.fontSize * 0.4), color: textColor, width: Math.max(0.7, scale), clip })
      const composingRect = editor?.composing && sameTarget(line.target, editor.selection.focus)
        && (glyph.comb || glyph.end <= editor.selection.focus.offset)
        && documentGlyphSourceRangeRect(glyph, glyph.offset, editor.selection.focus.offset)
      if (composingRect) decorationCommands.push({ kind: 'line', x1: x(composingRect.x), y1: y(line.baseline + 3), x2: x(composingRect.x + composingRect.width), y2: y(line.baseline + 3), color: interaction?.composing ?? '#3478df', width: 1, pixelSnap: true, clip })
    }
    appendDocumentSpellingWaves(decorationCommands, spellingPieces, clip, scale, errorColor)
    painter.flush(); commands.push(...textCommands, ...decorationCommands)
    if (hasSelection && !line.glyphs.length && start <= line.start && end >= line.end) commands.push({ kind: 'rect', x: x(line.x), y: y(line.y), width: 5 * scale, height: line.height * scale, fill: selectionFill, clip })
    if (lineTurn) {
      for (let index = commandStart; index < commands.length; index++) {
        const command = commands[index]!
        command.matrix = command.matrix ? multiplyDrawingAffine(lineTurn, command.matrix) : lineTurn
      }
    }
  }
  const foregroundImages: LayoutImage[] = [...visiblePages].flatMap(page => [...(layout.pageContent[page]?.images ?? []),
    ...(auxiliaryByPage.get(page) ?? []).flatMap(content => content.images)])
    .map(projectedImage).filter(image => image.wrappingStyle === DocWrapStyle.InFrontOfText).sort((a, b) => (a.layer ?? 0) - (b.layer ?? 0))
  for (const image of foregroundImages) {
    if (!visible(image) || drawingProperties.get('image:'+image.blockId)?.visible===false) continue
    const source = options.images.get(image.src), page = layout.pages[image.page]
    if (!page) continue
    const clip = image.clip ? intersectRect(rect(documentTablePageBounds(page, image)), rect(image.clip)) : rect(page)
    if (appendOle(image, clip)) continue
    if (source?.complete && source.naturalWidth) appendImage(image, source, clip)
    else commands.push({ kind: 'rect', ...rect(image), fill: interaction?.placeholderBackground ?? '#f1f4f8', stroke: interaction?.placeholderBorder ?? '#ccd5e0', clip })
  }
  for (const page of visiblePages) appendShapes(page, true)
  for (const outline of tocHighlight?.outlines ?? []) {
    if (!visiblePages.has(outline.page) || !visible(outline)) continue
    commands.push({ kind: 'rect', ...rect(outline), fill: 'rgba(0, 0, 0, 0)', stroke: `rgba(${primary}, 0.8)`, strokeWidth: Math.max(1, scale), pixelSnap: true, clip: rect(layout.pages[outline.page]!) })
  }
  for (const pageIndex of visiblePages) {
    const page = layout.pages[pageIndex]!
    appendDocumentPageWatermarks(commands, page, rect(page), options.authorWatermarks, 'inFrontOfText')
  }
  if (editor?.remotePresence?.length) {
    appendDocumentPresence(commands, model, layout, editor.remotePresence, { rect, visible, visiblePages, visibleLines, permission: options.permission })
  }
  // Opt in at the stroke producer. The backend aligns screen ink, not the
  // layout/hit targets, and rotated outlines retain their vector endpoints.
  const appendEditorLine = (x1: number, y1: number, x2: number, y2: number, color: string, width: number) => {
    commands.push({ kind: 'line', x1: x(x1), y1: y(y1), x2: x(x2), y2: y(y2), color, width,
      ...(x1 === x2 || y1 === y2 ? { pixelSnap: true } : {}) })
  }
  const appendDrawingOutline = (geometry: DrawingAffineGeometry, handles: boolean, key: string) => {
    const transformer = editor?.drawingControls?.get(key) ?? documentShapeCanvasTransformer({geometry},viewport.zoom,
      {bounds:{left:0,top:0,right:viewport.width,bottom:viewport.height},offset:{x:pageOffsetX,y:pageOffsetY}},handles)
    commands.push(...editorOutlineCommands(transformer.outline.map(point => ({ x: x(point.x), y: y(point.y) })), primaryColor, 1))
    if (handles) for (const handle of transformer.controls) {
      if (handle.stem) appendEditorLine(handle.stem.x1,handle.stem.y1,handle.stem.x2,handle.stem.y2,primaryColor,1)
      const perimeter = documentShapeCanvasControlPolygon(handle).map(point => ({x:x(point.x),y:y(point.y)}))
      commands.push({kind:'polygon',fill:handleColor,points:perimeter})
      perimeter.forEach((point,index) => {const next=perimeter[(index+1)%perimeter.length]!;commands.push({kind:'line',x1:point.x,y1:point.y,x2:next.x,y2:next.y,color:primaryColor,width:handle.kind==='rotate'?1:1.5})})
      if (handle.kind !== 'rotate') continue
      // Fixed TransformerRotateIcon: 24-unit artwork in a 14px icon, with
      // 1.25px round strokes. Both Canvas backends consume the same segments.
      const artwork=handle.icon??handle,cx=x(artwork.x),cy=y(artwork.y),cosine=Math.cos(artwork.angle),sine=Math.sin(artwork.angle),
        icon=(px:number,py:number)=>({x:cx+((px-12)*cosine-(py-12)*sine)*14/24,y:cy+((px-12)*sine+(py-12)*cosine)*14/24}),
        arc=Array.from({length:25},(_,index)=>{const angle=index*Math.PI*1.5/24;return icon(12+9*Math.cos(angle),12+9*Math.sin(angle))})
      for (let index=1;index<=8;index++) {
        const t=index/8,u=1-t
        arc.push(icon(u*u*u*12+3*u*u*t*14.52+3*u*t*t*16.93+t*t*t*18.74,u*u*u*3+3*u*u*t*3+3*u*t*t*4+t*t*t*5.74))
      }
      arc.push(icon(21,8))
      const stroke=(from:{x:number;y:number},to:{x:number;y:number})=>commands.push({kind:'line',x1:from.x,y1:from.y,x2:to.x,y2:to.y,width:1.25,lineCap:'round',color:primaryColor})
      arc.forEach((point,index)=>{if(index)stroke(arc[index-1]!,point)})
      stroke(icon(21,3),icon(21,8));stroke(icon(21,8),icon(16,8))
    }
  }
  if (editor?.shapeSelection) {
    const selected = editor.shapeSelection
    appendDrawingOutline(shapePreview?.key === selected.key ? shapePreview.geometry : selected.geometry, editor.shapeHandles === true, 'shape:'+selected.shape.id)
  }
  if (structuralView) {
    const windowRect = { x: -pageOffsetX / scale, y: -pageOffsetY / scale, width: viewport.width / scale, height: viewport.height / scale }
    const mobileKey = editor?.mobileFocusedTableId === structuralView.tableId ? editor.mobileTableSliceKey : undefined
    const strips = selectionLayout.tableFragments ?? []
    const slices = mobileKey ? documentTableDisplayFragments(strips, mobileKey, structuralView)
      : documentTableDesktopSelectionSlices(strips, structuralView, editor?.desktopTableSliceKey)
    for (const fragment of slices) {
      if (fragment.tableId !== structuralView.tableId || !visiblePages.has(fragment.page) || !visible(fragment)) continue
      const bounds = intersectRect(windowRect, documentTablePageBounds(layout.pages[fragment.page]!, fragment))
      const frame = documentTableSelectionFrame(fragment, structuralView, bounds)
      if (!frame) continue
      commands.push({ kind: 'rect', ...rect(frame.bounds), fill: `rgba(${primary}, 0.07)`, stroke: primaryColor, strokeWidth: 1, pixelSnap: true })
      if (editor?.mobileFocusedTableId !== structuralView.tableId) continue
      // Both editor backends consume polygons. Keep the five-pixel radius in
      // screen space and the corner center at the original document point.
      for (const handle of frame.handles) {
        const cx = x(handle.x), cy = y(handle.y)
        commands.push({ kind: 'polygon', fill: primaryColor, points: Array.from({ length: 24 }, (_, i) => {
          const angle = i * Math.PI / 12
          return { x: cx + Math.cos(angle) * 5, y: cy + Math.sin(angle) * 5 }
        }) })
      }
    }
  }
  if (editor?.focused && !editor.objectFocus && editor.caretVisible && !listRanges && !story && !tableView && !editor.imageSelection && !editor.shapeSelection && !editor.drawingSelection?.length && selectionCollapsed(editor.selection)) {
    const caret = caretRect(selectionLayout, editor.selection.focus)
    if (caret && visible(caret)) {
      const vertical = lineForPoint(selectionLayout, editor.selection.focus)?.verticalBaseline != null
      const target = editor.caretCommands ?? commands
      target.push(documentCaretCommand(rect(caret), Math.max(1, scale), caretColor, vertical))
    }
  }
  const gesture = editor?.tableGesture, guideColor = gesture?.available ? `rgba(${primary}, 0.9)` : errorColor
  if (gesture?.rectangle) commands.push({ kind: 'rect', ...rect(gesture.rectangle), fill: `rgba(${primary}, 0.08)`, stroke: guideColor,
    ...(gesture.tableMove ? { strokeWidth: 2, dash: [6, 4] } : { strokeWidth: Math.max(1, scale) }), pixelSnap: true })
  if (gesture?.guide) {
    const { x1, y1, x2, y2 } = gesture.guide
    const shade = gesture.resize === 'hover' ? `rgba(${primary}, 0.5)` : guideColor
    const lineWidth = gesture.resize ? 2 * scale : gesture.tableMove || gesture.axisMove ? 2 : Math.max(1, scale)
    appendEditorLine(x1, y1, x2, y2, shade, lineWidth)
    if (gesture.tableMove) {
      for (const cx of [x(x1), x(x2)]) {
        const cy = y(y1)
        commands.push({ kind: 'polygon', fill: guideColor, points: Array.from({ length: 24 }, (_, i) => {
          const angle = i * Math.PI / 12
          return { x: cx + Math.cos(angle) * 3, y: cy + Math.sin(angle) * 3 }
        }) })
      }
    }
  }
  for (const header of editor?.tableDeleteHeaders ?? []) {
    commands.push({ kind: 'rect', ...rect(header), fill: 'rgba(217, 48, 37, 0.16)' })
  }
  function appendImageOutline(frame: DocumentImageFrame, handles: boolean, key: string) {
    if (!visible(frame)) return
    appendDrawingOutline(documentImageFrameGeometry(frame),handles,key)
  }
  for (const [index,frame] of (editor?.imageSelections ?? []).entries()) appendImageOutline(frame,false,'image-member:'+index)
  if (editor?.imageSelection) appendImageOutline(editor.imageSelection,editor.imageHandles!==false,editor.imageSelectionKey??'image-selection')
  const order=model.drawingState?drawingDescendants(indexDrawingState(readDrawingState(model.drawingState)),model.drawingState.rootOrder).map(drawingRefKey):[],rank=new Map(order.map((key,index)=>[key,index]))
  if (drawingLayers.size) for(const page of visiblePages)for(const front of [false,true]){const indexes=commands.map((command,index)=>({command,index})).filter(({command})=>drawingLayers.get(command)?.page===page&&drawingLayers.get(command)?.front===front),sorted=indexes.map(value=>value.command).sort((a,b)=>(rank.get(a.drawingRef?drawingRefKey(a.drawingRef):'')??Infinity)-(rank.get(b.drawingRef?drawingRefKey(b.drawingRef):'')??Infinity));indexes.forEach(({index},position)=>{commands[index]=sorted[position]!})}
  const drawingPreview = editor?.drawingPreview
  if(drawingPreview){const preview=drawingPreview,graph=model.drawingState&&indexDrawingState(readDrawingState(model.drawingState)),refs=new Set((graph?drawingDescendants(graph,preview.refs):preview.refs).map(drawingRefKey)),scene=multiplyDrawingAffine({a:scale,b:0,c:0,d:scale,e:pageOffsetX,f:pageOffsetY},multiplyDrawingAffine(preview.transform,{a:1/scale,b:0,c:0,d:1/scale,e:-pageOffsetX/scale,f:-pageOffsetY/scale}))
    for(let i=0;i<commands.length;i++){const command=commands[i]!;if(command.drawingRef&&refs.has(drawingRefKey(command.drawingRef)))commands[i]={...command,matrix:command.matrix?multiplyDrawingAffine(scene,command.matrix):scene}}}
  const drawingSelection = editor?.drawingSelection ?? []
  for (const selected of drawingSelection) {
    const geometry = drawingPreview
      ? { ...selected.geometry, matrix: multiplyDrawingAffine(drawingPreview.transform, selected.geometry.matrix) } : selected.geometry
    appendDrawingOutline(geometry, drawingSelection.length === 1 && editor?.drawingHandles !== false, drawingRefKey(selected.ref))
  }
  return { width: viewport.width, height: viewport.height, background: interaction?.background ?? '#eef1f5', commands }
}

function searchMatchRectangles(matches: readonly { start: number; end: number }[], glyph: LayoutGlyph): LayoutRect[] {
  let low = 0
  let high = matches.length
  while (low < high) {
    const middle = Math.floor((low + high) / 2)
    if (matches[middle]!.end <= glyph.offset) low = middle + 1
    else high = middle
  }
  const result: LayoutRect[] = []
  for (let index = low; index < matches.length && matches[index]!.start < glyph.end; index++) {
    const match = matches[index]!, rectangle = documentGlyphSourceRangeRect(glyph, match.start, match.end)
    if (rectangle) result.push(rectangle)
    if (!glyph.comb && rectangle) break
  }
  return result
}

function documentCodeTokenAt(tokens: readonly CodeToken[], offset: number): CodeToken | undefined {
  let first = 0, last = tokens.length
  while (first < last) {
    const middle = (first + last) >>> 1, token = tokens[middle]!
    if (offset < token.start) last = middle
    else if (offset >= token.end) first = middle + 1
    else return token
  }
}

function codeTokenColor(kind: CodeTokenKind): string {
  if (kind === 'keyword') return '#7c3aed'
  if (kind === 'string') return '#15803d'
  if (kind === 'number') return '#b45309'
  if (kind === 'comment') return '#718096'
  if (kind === 'operator') return '#2563eb'
  return '#263238'
}

export function sceneOffset(layout: DocumentLayout, viewport: DocumentViewport): { x: number; y: number } {
  return { x: documentHorizontalSceneOrigin(layout, viewport) - viewport.scrollLeft, y: -viewport.scrollTop }
}
