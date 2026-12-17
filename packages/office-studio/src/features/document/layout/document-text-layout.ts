import { DocDrawingKind, DocWrapStyle } from '../../../domain/document-kinds'
import { createDocumentDefaultStyle, type DocumentBlock } from '../../../domain/model'
import { hasEastAsianLetters } from '../model/document-font'
import type { DocumentRun, TextTarget } from '../model/document-model'
import { getLatexFormula, LatexFormulaError, layoutLatexFormula, type LatexLayout } from '../latex/latex-formula'
import { documentImageAtom } from '../images/document-image-atom'
import { documentImageGroupBox } from './document-image-layout';
import { documentCodeTabAdvance, type DocumentCodeTabGrid } from '../code-blocks/document-code-tabs'
import { documentCodeDecimalAnchor, type DocumentCodeDecimalFormat } from '../code-blocks/document-code-decimal'
import type { LayoutGlyph, LayoutLine, LayoutMeasurer, LayoutNoteGlyphDisplay, LayoutPositionedNoteGlyphDisplay, LayoutRightTabStop, LayoutTabGlyph, LayoutTabLeader } from './document-layout-types'
import { insertDocumentBodyMarkerGlyphs } from './document-body-marker-glyphs'
import { completeDocumentLayout, type DocumentPaginationProgress, type DocumentTextLayoutDisplay } from './document-layout-types'
import { documentShapeGlyph, documentShapeInlinePrimary } from './document-shape-layout'
import {documentChartGlyph} from './document-chart-layout'
import { documentBidiInvisible, documentBidiVisualOrder, documentRtlBidiText, type DocumentTextDirection } from './document-bidi-line'
import { documentShapingContext } from './document-shaped-text'
import { DocumentNativeShaping } from './document-native-shaping'
import { documentLineBreakForbidden, documentWordJoiningCharacter } from './document-line-breaking'
import { documentPositionedTab, type DocumentPositionedTabFrame } from './document-positioned-tab'
import { documentCombGlyphs } from './document-form-comb-layout'

export function paragraphLineHeight(fontHeight: number, style: DocumentBlock['style'], display?: DocumentTextLayoutDisplay, inTable = false,
  row?: { inline: boolean; list: boolean; continuation: boolean; followingText: boolean }): number {
  if (style.spacingRule === 'exact') return Math.max(1, style.lineHeight)
  if (style.spacingRule === 'atLeast') return Math.max(fontHeight, style.lineHeight)
  const grid = display?.gridMetrics, pitch = grid?.pitch
  if (pitch && (style.snapToGrid ?? (!inTable || grid?.adjustInTable))) {
    const multiple = style.lineHeight > 0 ? style.lineHeight : 1
    const requested = pitch * multiple
    const gridHeight = (minimum: number) => Math.max(1, fontHeight > minimum + 1e-6 ? Math.ceil((fontHeight - 1e-6) / pitch) * pitch : minimum)
    if (!row) return gridHeight(requested)
    const traditional = display?.paragraphBorderTraditional !== false
    const list = traditional && row.list
    const multiline = traditional && !row.inline && requested + Math.max(0, style.spaceAfter) >= (Math.floor(multiple + 1e-6) + 1) * pitch - 1e-6
    const fullPitch = Math.ceil(multiple - 1e-6) * pitch
    if (list && Math.round(fontHeight * 15) >= Math.round(pitch * 15) || multiline && row.continuation) return gridHeight(fullPitch)
    const height = list || row.inline ? Math.max(1, fontHeight, requested) : gridHeight(requested)
    // A following text line can lift its predecessor beyond the 2px tolerance.
    if (multiline && row.followingText && gridHeight(fullPitch) - height > 2) return gridHeight(fullPitch)
    return height
  }
  return Math.max(1, fontHeight * Math.max(0.01, style.lineHeight))
}

export function runFont(run: DocumentRun, scale = 1, family = run.fontFamily, minimumFontSize = 1): string {
  const verticalScale = run.verticalAlign === 'subscript' || run.verticalAlign === 'superscript' ? 0.65 : 1
  return `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${Math.max(minimumFontSize, run.fontSize) * 4 / 3 * verticalScale * scale}px ${family || 'Aptos'}, "Microsoft YaHei", sans-serif`
}

export function createTextMeasurer(hostDocument: Document = document, requireContext = false): LayoutMeasurer {
  const canvas = hostDocument.createElement('canvas')
  const context = canvas.getContext('2d')
  if (!context && requireContext) throw new Error('EXPORT_CANVAS_UNAVAILABLE: 无法获取真实 Canvas2D 字体度量。')
  const cache = new Map<string, number>()
  const native = new DocumentNativeShaping(hostDocument, context)
  return { nativeShape: (text, font, direction) => native.shape(text, font, direction), dispose: () => { cache.clear(); native.dispose() },
    measure(text, font, direction = 'ltr') {
    const key = `${direction}\u0000${font}\u0000${text}`
    const cached = cache.get(key)
    if (cached != null) return cached
    if (context) { context.font = font; context.direction = direction; context.textAlign = 'left' }
    const width = context?.measureText(text).width ?? text.length * 8
    if (cache.size > 40000) cache.clear()
    cache.set(key, width)
    return width
  } }
}

export type RawGlyph = Omit<LayoutGlyph, 'x' | 'y' | 'height'> & { bidiOverride?: true }
export const documentGlyphJoinsWord = (token: RawGlyph) => !token.note && (documentWordJoiningCharacter(token.text)
    || /^[\p{L}\p{M}\p{N}_]+$/u.test(token.text) && !/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Bopomofo}]/u.test(token.text))

export interface RawLine { suppressLineExpansion?: true; glyphs: RawGlyph[]; start: number; end: number; width: number; fontHeight: number; ascent?: number; tabBars?: number[]; tabDirection?: 'ltr' | 'rtl'; leadingAdvance?: number; bidiBaseLevel?: number; embedded?: true }
function hasInlineObject(line: RawLine): boolean {
  return line.glyphs.some(glyph => glyph.width > 0 && (glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom))
}

/** Use the same physical-line context during pagination, reflow and drawing. */
export function documentPhysicalLineHeight(lines: readonly RawLine[], index: number, lineIndex: number, markerHeight: number,
  style: DocumentBlock['style'], display?: DocumentTextLayoutDisplay, inTable = false): number {
  const line = lines[index]!, next = lines[index + 1]
  const marker = lineIndex === 0 && markerHeight > 0
  return paragraphLineHeight(marker ? Math.max(line.fontHeight, markerHeight) : line.fontHeight, style, display, inTable,
    display?.gridMetrics?.pitch ? { inline: hasInlineObject(line), list: marker, continuation: lineIndex > 0,
      followingText: !!next && !hasInlineObject(next) && line.glyphs.some(glyph => glyph.width > 0) } : undefined)
}

export interface TextWrappingOptions {
  gridMetrics?: DocumentTextLayoutDisplay['gridMetrics']
  softWrap?: boolean; tabSize?: number; maximumImageHeight?: number
  /** The normal Docs path uses 1pt. CSS-pixel author adapters can retain
   * smaller fonts while sharing the same shaping and paragraph engine. */
  minimumRunFontPoints?: number
  codeTabGrid?: DocumentCodeTabGrid
  /** Native paragraph grids reuse the same tab measurement as code containers. */
  paragraphTabGrid?: DocumentCodeTabGrid
  paragraphTabOffsets?: ReadonlySet<number>
  positionedTabFrame?: DocumentPositionedTabFrame
  tabOriginPx?: (line: number) => number
  direction?: DocumentTextDirection
  runRightToLeft?(run: DocumentRun): boolean | undefined
  /** Continuations use the entire paragraph's embeddings, including text
   * before the current physical page/column/wrap band. */
  paragraphRuns?: readonly DocumentRun[]
  sourceOffset?: number
  combControls?: readonly import('../../../domain/model').DocumentContentControl[]
}

/** Leader text is measured decoration; the original tab remains one UTF-16 glyph. */
function tabLeaderGlyph(width: number, leader: LayoutTabLeader, font: string, measurer: LayoutMeasurer): LayoutTabGlyph {
  const character = leader === 'dots' ? '.' : leader === 'dashes' ? '-' : leader === 'underline' ? '_' : leader === 'heavy' ? '•' : leader === 'middleDots' ? '·' : ''
  const advance = character ? measurer.measure(character, font) : 0
  let count = advance > 0 && Number.isFinite(advance) ? Math.floor(width / advance) : 0
  if (!Number.isSafeInteger(count) || count < 1) return { leader, leaderText: '', leaderWidth: 0 }
  let text = character.repeat(count), measured = measurer.measure(text, font)
  if (!Number.isFinite(measured) || measured > width) {
    let low = 0, high = count
    while (low < high) {
      const middle = Math.ceil((low + high) / 2), candidate = measurer.measure(character.repeat(middle), font)
      if (Number.isFinite(candidate) && candidate <= width) low = middle
      else high = middle - 1
    }
    count = low; text = character.repeat(count); measured = count ? measurer.measure(text, font) : 0
  }
  return { leader, leaderText: text, leaderWidth: Math.max(0, measured) }
}

function decimalAnchorWidth(glyphs: readonly RawGlyph[], format: DocumentCodeDecimalFormat, measurer: LayoutMeasurer): number {
  let remaining = documentCodeDecimalAnchor(glyphs.map(glyph => glyph.text).join(''), format), anchor = 0
  for (const glyph of glyphs) {
    if (remaining <= 0) break
    anchor += remaining >= glyph.text.length ? glyph.width : measurer.measure(glyph.text.slice(0, remaining), glyph.font)
    remaining -= glyph.text.length
  }
  return anchor
}

export function wrapRuns(runs: readonly DocumentRun[], width: number | ((line: number) => number), measurer: LayoutMeasurer, wordWrap = false, minimumFontHeight = 14.67,
  rightTabs?: readonly LayoutRightTabStop[] | ((line: number) => readonly LayoutRightTabStop[]),
  display?: Pick<DocumentTextLayoutDisplay, 'references' | 'shapes' | 'shapeGroups'|'drawingGroups'|'charts' | 'doNotExpandShiftReturn'> & { leading?: LayoutNoteGlyphDisplay; bodyLabels?: readonly LayoutPositionedNoteGlyphDisplay[] },
  options: TextWrappingOptions = {}): RawLine[] {
  return completeDocumentLayout(wrapRunSteps(runs, width, measurer, wordWrap, minimumFontHeight, rightTabs, display, options))
}

export function* wrapRunSteps(runs: readonly DocumentRun[], width: number | ((line: number) => number), measurer: LayoutMeasurer, wordWrap = false, minimumFontHeight = 14.67,
  rightTabs?: readonly LayoutRightTabStop[] | ((line: number) => readonly LayoutRightTabStop[]),
  display?: Pick<DocumentTextLayoutDisplay, 'references' | 'shapes' | 'shapeGroups' | 'drawingGroups' | 'charts' | 'doNotExpandShiftReturn'> & { leading?: LayoutNoteGlyphDisplay; bodyLabels?: readonly LayoutPositionedNoteGlyphDisplay[] },
  options: TextWrappingOptions = {}): Generator<DocumentPaginationProgress, RawLine[]> {
  let tokens: RawGlyph[] = []
  const resolvedFont = (run: DocumentRun, family?: string) => { const font = runFont(run, 1, family, options.minimumRunFontPoints); return measurer.font?.(font) ?? font }
  const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' })
  let offset = 0
  const textUnits = runs.reduce((size, run) => size + run.text.length, 0)
  const tracked = textUnits >= 4096
  let nextCheckpoint = 512
  if (tracked) yield { phase: 'paragraph-text', completed: 0, total: textUnits }
  if (display?.leading) {
    const label = display.leading, source = label.textStyle ? undefined : runs[0]
    const defaults = label.baseTextStyle ?? createDocumentDefaultStyle().text
    // A display label has a stable layout identity and only text marks. It must
    // neither allocate content IDs nor inherit reference/field/control metadata.
    const run: DocumentRun = { ...defaults, id: `layout:${label.noteKind}:${label.noteId}:label`, text: '',
      fontFamily: source?.fontFamily ?? defaults.fontFamily, eastAsiaFontFamily: source?.eastAsiaFontFamily ?? defaults.eastAsiaFontFamily,
      fontSize: source?.fontSize ?? defaults.fontSize, color: source?.color ?? defaults.color,
      bold: source?.bold ?? defaults.bold, italic: source?.italic ?? defaults.italic, underline: source?.underline ?? defaults.underline, strike: source?.strike ?? defaults.strike,
      verticalAlign: 'superscript', ...label.textStyle }
    // The implicit reference is one display glyph with zero source length.
    // Authored whitespace or tabs in the first run supply their own advance.
    const font = resolvedFont(run)
    tokens.push({ text: label.label, offset: 0, end: 0, width: measurer.measure(label.label, font), run, font,
      note: { noteKind: label.noteKind, noteId: label.noteId, role: 'bodyLabel' } })
  }
  for (const run of runs) {
    if (tracked && offset >= nextCheckpoint) {
      yield { phase: 'paragraph-text', completed: offset, total: textUnits }
      nextCheckpoint = offset + 512
    }
    const chartAtom=documentChartGlyph(run,display,typeof width==='number'?width:width(0),options.maximumImageHeight??Number.MAX_SAFE_INTEGER)
    if(chartAtom){tokens.push({text:run.text,offset,end:offset+run.text.length,width:chartAtom.chart.placement.wrappingStyle===DocWrapStyle.Inline&&(!chartAtom.group||chartAtom.group.primaryRef.kind===DocDrawingKind.Chart&&chartAtom.group.primaryId===chartAtom.chartId)?chartAtom.box.width:0,run,font:runFont(run),chartAtom});offset+=run.text.length;continue}
    const shapeAtom = documentShapeGlyph(run, display, typeof width === 'number' ? width : width(0), options.maximumImageHeight ?? Number.MAX_SAFE_INTEGER)
    if (shapeAtom) {
      tokens.push({ text: run.text, offset, end: offset + run.text.length, width: documentShapeInlinePrimary(shapeAtom) ? shapeAtom.box.width : 0,
        run, font: runFont(run), shapeAtom })
      offset += run.text.length
      continue
    }
    const atom = documentImageAtom(run)
    if (atom) {
      const group=display?.drawingGroups?.get('image:'+atom.imageId),image=group?{...atom.image,...group.placement}:atom.image,
        box = documentImageGroupBox(image, typeof width === 'number' ? width : width(0), options.maximumImageHeight ?? Number.MAX_SAFE_INTEGER,group),primary=!group||group.primaryRef.kind===DocDrawingKind.Image&&group.primaryId===atom.imageId
      tokens.push({ text: run.text, offset, end: offset + run.text.length, width: primary&&(image.wrappingStyle ?? 'inline') === 'inline' ? box.width : 0,
        run, font: runFont(run), imageAtom: { imageId: atom.imageId, image, box,...(group?{group}:{}) } })
      offset += run.text.length
      continue
    }
    const reference = display?.references?.get(run.id)
    if (reference) {
      const visualRun = { ...run, ...reference.textStyle }, font = resolvedFont(visualRun)
      tokens.push({ text: reference.label, offset, end: offset + run.text.length, width: measurer.measure(reference.label, font), run: visualRun, font,
        note: { noteKind: reference.noteKind, noteId: reference.noteId, role: 'reference' } })
      offset += run.text.length
      continue
    }
    const latinFont = resolvedFont(run)
    const eastAsianFont = run.eastAsiaFontFamily && resolvedFont(run, run.eastAsiaFontFamily)
    for (const part of segmenter.segment(run.text)) {
      const text = part.segment
      const font = eastAsianFont && hasEastAsianLetters(text) ? eastAsianFont : latinFont
      let latex: LatexLayout | undefined
      let latexError: LayoutGlyph['latexError']
      const formula = text === '\uFFFC' ? getLatexFormula(run) : undefined
      if (formula) {
        try {
          const size = Math.max(8, Math.min(96, run.fontSize * 4 / 3))
          if (!measurer.math) latex = layoutLatexFormula(formula.latex, { fontSize: size, display: formula.mode === 'block' })
          else {
            const vector = measurer.math(formula.latex, formula.mode === 'block'), factor = size / 16
            // A provisional discovery layout is discarded by the preparation
            // owner; it cannot be published until all math requests resolve.
            latex = vector ? { width: vector.width * factor, height: vector.height * factor, baseline: vector.baseline * factor,
              primitives: [], math: { vector, fontSize: size } } : { width: size, height: size, baseline: size * .8, primitives: [] }
          }
        }
        catch (cause) {
          if (!(cause instanceof LatexFormulaError)) throw cause
          latexError = { message: cause.message, offset: cause.offset }
          const preview = Array.from(formula.latex.replace(/\s+/g, ' ')).slice(0, 48).join('')
          const label = `⚠ ${preview}${Array.from(formula.latex).length > 48 ? '…' : ''} (${cause.offset + 1})`
          const size = Math.max(8, Math.min(96, run.fontSize * 4 / 3)), errorFont = `${size}px "Cambria Math", serif`
          latex = { width: measurer.measure(label, errorFont), height: size * 1.2, baseline: size * 0.9,
            primitives: [{ kind: 'text', x: 0, y: 0, text: label, font: errorFont }] }
        }
      }
      tokens.push({ text, offset: offset + part.index, end: offset + part.index + text.length, width: text === '\n' || text === '\u2028' ? 0 : latex?.width ?? measurer.measure(text === '\t' ? '    ' : text, font), run, font, latex, latexError })
      const completed = offset + part.index + text.length
      if (tracked && completed >= nextCheckpoint && completed < textUnits) {
        yield { phase: 'paragraph-text', completed, total: textUnits }
        nextCheckpoint = completed + 512
      }
    }
    offset += run.text.length
  }
  if (tracked) yield { phase: 'paragraph-text', completed: textUnits, total: textUnits }
  if (display?.bodyLabels?.length) {
    tokens = insertDocumentBodyMarkerGlyphs(tokens, display.bodyLabels, options.paragraphRuns ?? runs, options.sourceOffset ?? 0, textUnits, measurer, (label, source) => {
      const defaults = label.baseTextStyle ?? createDocumentDefaultStyle().text, offset = label.offset - (options.sourceOffset ?? 0)
      const run: DocumentRun = { ...defaults, id: `layout:${label.markerId}`, text: '',
        fontFamily: source?.fontFamily ?? defaults.fontFamily, eastAsiaFontFamily: source?.eastAsiaFontFamily ?? defaults.eastAsiaFontFamily,
        fontSize: source?.fontSize ?? defaults.fontSize, color: source?.color ?? defaults.color,
        bold: source?.bold ?? defaults.bold, italic: source?.italic ?? defaults.italic, underline: source?.underline ?? defaults.underline, strike: source?.strike ?? defaults.strike,
        verticalAlign: 'superscript', ...label.textStyle,
        ...(label.revision === 'insertion' ? { underline: true } : label.revision === 'deletion' ? { strike: true } : {}) }
      const font = resolvedFont(run)
      return { text: label.label, offset, end: offset, width: measurer.measure(label.label, font), run, font,
        note: { noteKind: label.noteKind, noteId: label.noteId, role: 'bodyLabel', markerId: label.markerId } }
    })
  }
  const fullRuns = options.paragraphRuns ?? runs, projection: Array<{ source: number; length: number; display: number; displayLength: number; replaced: boolean }> = []
  let sourceLength = 0, displayLength = 0
  const rtlSpans: Array<{ start: number; end: number }> = []
  const fullText = fullRuns.map(run => {
    const reference = display?.references?.get(run.id), value = reference?.label ?? run.text
    projection.push({ source: sourceLength, length: run.text.length, display: displayLength, displayLength: value.length, replaced: !!reference })
    if (value.length && options.runRightToLeft?.(run)) rtlSpans.push({ start: displayLength, end: displayLength + value.length })
    sourceLength += run.text.length; displayLength += value.length; return value
  }).join('')
  const bidiText = documentRtlBidiText(fullText, rtlSpans)
  const bidi = measurer.bidi?.(bidiText, options.direction ?? 'auto'), fallbackBase = options.direction === 'rtl' ? 1 : 0
  const projectedOffset = (source: number) => {
    let low = 0, high = projection.length
    while (low < high) { const middle = (low + high) >>> 1; if (projection[middle]!.source + projection[middle]!.length <= source) low = middle + 1; else high = middle }
    const span = projection[low]
    return span ? span.display + (span.replaced ? 0 : Math.min(span.displayLength, Math.max(0, source - span.source))) : fullText.length
  }
  for (const token of tokens) {
    const projected = projectedOffset((options.sourceOffset ?? 0) + token.offset), index = Math.min(projected, Math.max(0, fullText.length - 1))
    token.bidiLevel = bidi?.levels[index] ?? bidi?.paragraphLevel ?? fallbackBase
    token.bidiBaseLevel = bidi?.baseLevels[index] ?? bidi?.paragraphLevel ?? fallbackBase
    if (fullText.slice(index, index + token.text.length) !== bidiText.slice(index, index + token.text.length)) token.bidiOverride = true
    token.direction = token.bidiLevel % 2 ? 'rtl' : 'ltr'
    if (!token.note && !token.imageAtom && !token.shapeAtom && !token.chartAtom && !token.latex && documentBidiInvisible(token.text)) token.width = 0
    else if (!token.note && !token.imageAtom && !token.shapeAtom && !token.chartAtom && !token.latex && token.text !== '\t' && token.text !== '\n' && token.text !== '\u2028') token.width = measurer.measure(token.text, token.font, token.direction)
  }
  const grid = options.gridMetrics
  // Apply once in each measurement pass. A final shaped cluster replaces
  // the speculative grapheme advances and owns its own visual caret map.
  const gridGlyph = (glyph: RawGlyph, natural: number, count = 1): RawGlyph => {
    if (!grid?.spacing || !natural || glyph.text === '\u00ad') return glyph
    const advance = Math.max(0, natural + grid.spacing * count * (hasEastAsianLetters(glyph.text) ? 1 : 0.5))
    const shaped = glyph.shaped
    return { ...glyph, width: advance, gridInkWidth: natural, gridInkOffset: grid.centered ? (advance - natural) / 2 : 0,
      ...(shaped ? { shaped: { ...shaped, width: advance,
        carets: shaped.carets.map(caret => ({ ...caret, x: caret.x * advance / natural })) } } : {}) }
  }
  const prepareGlyphs = (input: readonly RawGlyph[], merge: boolean, physicalLine: boolean): RawGlyph[] => {
    const prepared: RawGlyph[] = [], plain = (token: RawGlyph) => !token.comb && !token.note && !token.imageAtom && !token.shapeAtom && !token.chartAtom && !token.latex
      && !['\t', '\n', '\u2028'].includes(token.text) && (token.text === '\u00ad' || !documentBidiInvisible(token.text))
    const physicalText = physicalLine ? input.map(token => token.displayText ?? token.text).join('') : undefined
    let displayOffset = 0
    for (let start = 0; start < input.length;) {
      const first = input[start]!
      if (!plain(first)) { prepared.push(first); displayOffset += first.text.length; start++; continue }
      let end = start + 1
      while (end < input.length && plain(input[end]!) && input[end]!.font === first.font && input[end]!.run.id === first.run.id
        && input[end]!.direction === first.direction && input[end]!.bidiOverride === first.bidiOverride && input[end]!.offset === input[end - 1]!.end) end++
      const group = input.slice(start, end), original = group.map(token => token.text).join(''),
        sample = group.some(token => token.displayText !== undefined) ? group.map(token => token.displayText ?? token.text).join('') : original,
        projected = projectedOffset((options.sourceOffset ?? 0) + first.offset),
        contextText = physicalText ?? fullText, contextStart = physicalLine ? displayOffset : projected,
        shaped = (bidi ? measurer.shape?.(sample, first.font, first.direction!, documentShapingContext(contextText, contextStart, contextStart + sample.length)) : undefined)
          ?? measurer.nativeShape?.(sample, first.font, first.direction!)
      if (!shaped) {
        if (!grid?.spacing || merge) prepared.push(...group)
        else for (const token of group) prepared.push(gridGlyph(token, token.width))
      } else if (merge) {
        let cursor = 0
        for (const cluster of shaped.clusters) {
        const text = original.slice(cluster.start, cluster.end), displayText = sample === original ? text : sample.slice(cluster.start, cluster.end)
        const start = cursor
        while (cursor < group.length && group[cursor]!.offset - first.offset < cluster.end) cursor++
        const glyph = { ...first, text, displayText: displayText === text ? undefined : displayText, offset: first.offset + cluster.start,
          end: first.offset + cluster.end, width: cluster.width, shaped: cluster }
          if (first.gridInkWidth !== undefined) { delete glyph.gridInkWidth; delete glyph.gridInkOffset }
        prepared.push(gridGlyph(glyph, cluster.width, Math.max(1, cursor - start)))
        }
      } else {
        let clusterIndex = 0
        for (const token of group) {
          const from = token.offset - first.offset, to = token.end - first.offset
          while (clusterIndex + 1 < shaped.clusters.length && shaped.clusters[clusterIndex]!.end <= from) clusterIndex++
          const cluster = shaped.clusters[clusterIndex], caret = (offset: number) => cluster?.carets.find(caret => caret.offset === offset - cluster.start)?.x
          const leading = caret(from), trailing = caret(to)
          const width = leading === undefined || trailing === undefined ? token.width : Math.abs(trailing - leading)
          prepared.push(gridGlyph({ ...token, width, shaped: undefined }, width))
        }
      }
      displayOffset += sample.length
      start = end
    }
    return prepared
  }
  // Wrapping keeps graphemes editable even when a font combines several of
  // them into a ligature. The completed physical line is reshaped below.
  tokens = prepareGlyphs(tokens, false, false)
  tokens = documentCombGlyphs(tokens, options.combControls, options.sourceOffset ?? 0, textUnits, runs[0], measurer, resolvedFont, bidi?.paragraphLevel ?? fallbackBase)
  const lines: RawLine[] = []
  let glyphs: RawGlyph[] = []
  let lineStart = 0
  let lineWidth = 0
  const tabGrid = options.codeTabGrid ?? options.paragraphTabGrid
  const implicit = options.codeTabGrid?.implicitDecimal && options.codeTabGrid.decimal && options.codeTabGrid.nativeStops?.find(stop => stop.alignment === 'decimal')
  const availableWidth = () => Math.max(1, typeof width === 'number' ? width : width(lines.length))
  const resolveTabPlacement = (glyph: RawGlyph, grid: DocumentCodeTabGrid, position: number, origin: number, following: readonly RawGlyph[], ordinal: number) => {
    const followingWidth = following.reduce((sum, glyph) => sum + glyph.width, 0)
    if (options.positionedTabFrame && grid === options.paragraphTabGrid) {
      const positioned = documentPositionedTab(glyph.run.metadata, options.positionedTabFrame, origin + position,
        followingWidth, grid.defaultStepPx ?? grid.stepPx)
      if (positioned) return positioned
    }
    const decimalWidth = grid.decimal ? decimalAnchorWidth(following, grid.decimal, measurer) : followingWidth
    const stop = grid.fixedTabStops ? grid.nativeStops?.[ordinal] : grid.nativeStops?.find(stop => stop.positionPx > position + origin + 1e-7)
    const rtl = grid.direction === 'rtl'
    const anchor = stop?.alignment === 'center' ? followingWidth / 2 : stop?.alignment === 'decimal' ? rtl ? followingWidth - decimalWidth : decimalWidth
      : stop?.alignment === (rtl ? 'left' : 'right') ? followingWidth : 0
    // A fixed stop belongs to this line's tab ordinal even after the preceding
    // text has overrun it. Its origin is the line start, without paragraph indent.
    const fixed = grid.fixedTabStops && stop !== undefined
    const target = stop && (fixed ? Math.min(stop.positionPx, availableWidth()) : stop.positionPx - origin)
    let advance = target === undefined ? documentCodeTabAdvance(grid, position, origin) : target - position - anchor
    if (fixed && stop) {
      if (stop.alignment === 'center') advance = Math.min(advance, availableWidth() - followingWidth - position)
      advance = Math.max(0, advance)
    }
    return { advance, leader: stop?.leader ?? 'none', aligned: anchor > 0 && (!fixed || advance > 0),
      positionPx: fixed && target !== undefined ? target : stop?.positionPx ?? position + origin + advance,
      alignment: stop?.alignment ?? (rtl ? 'right' : 'left') as NonNullable<LayoutTabGlyph['alignment']> }
  }
  const repositionParagraphTabs = (input: RawGlyph[]): RawGlyph[] => {
    const grid = options.paragraphTabGrid
    if (!grid || options.codeTabGrid) return input
    const origin = options.tabOriginPx?.(lines.length) ?? 0
    let position = 0, tabOrdinal = 0
    return input.map((glyph, index) => {
      let next = glyph
      if (glyph.text === '\t') {
        const ordinal = tabOrdinal++
        const following: RawGlyph[] = []
        for (let cursor = index + 1; cursor < input.length; cursor++) {
          const item = input[cursor]!
          if (['\t', '\n', '\u2028'].includes(item.text)) break
          following.push(item)
        }
        const explicit = currentRightTab(glyph.offset, position)
        if (explicit) {
          const target = Math.min(explicit.right ?? availableWidth(), availableWidth())
          const anchor = explicit.alignment === 'left' ? 0 : following.reduce((sum, item) => sum + item.width, 0)
          const advance = Math.max(0, target - position - anchor)
          next = { ...glyph, width: advance, tab: { ...tabLeaderGlyph(advance, explicit.leader, glyph.font, measurer),
            positionPx: origin + target, alignment: explicit.alignment ?? 'right' } }
        } else if (options.paragraphTabOffsets?.has(glyph.offset)) {
          const target = resolveTabPlacement(glyph, grid, position, origin, following, ordinal), advance = Math.max(0, target.advance)
          next = { ...glyph, width: advance, tab: { ...tabLeaderGlyph(advance, target.leader, glyph.font, measurer),
            positionPx: target.positionPx, alignment: target.alignment } }
        }
      }
      position += next.width
      return next
    })
  }
  const commit = (end: number, force = false, manualBreak = false) => {
    const requestedEnd = end
    do {
    const source = glyphs
    const prepareLine = (count: number) => {
      let input = count === source.length ? source : source.slice(0, count)
      const last = input.at(-1)
      // Hard/paragraph ends do not select the discretionary opportunity. Only
      // a physical wrap, including a re-shaping overflow cut, paints its dash.
      if (options.softWrap !== false && last?.text === '\u00ad' && (count < source.length || !force && requestedEnd < offset)) {
        const previous = input.at(-2), direction = previous?.direction ?? last.direction
        if (input === source) input = source.slice()
        input[count - 1] = { ...last, displayText: '-', width: measurer.measure('-', last.font, direction), shaped: undefined,
          direction, bidiLevel: previous?.bidiLevel ?? last.bidiLevel }
      }
      return repositionParagraphTabs(prepareGlyphs(input, true, true))
    }
    let cut = source.length, painted = prepareLine(cut), paintedWidth = painted.reduce((sum, glyph) => sum + glyph.width, 0)
    if (options.softWrap !== false) while (paintedWidth > availableWidth() && cut > 1 && source.slice(0, cut - 1).some(glyph => glyph.note?.role !== 'bodyLabel')) {
      let boundary = cut - 1
      while (boundary > 0 && source[boundary - 1]!.note?.role === 'bodyLabel') boundary--
      while (boundary > 0 && documentLineBreakForbidden(source[boundary - 1]!.text, source[boundary]!.text)) boundary--
      if (source[cut - 1]?.text === '\u00ad') {
        // If the added dash itself overflows, prefer an earlier discretionary
        // opportunity before falling back to an emergency grapheme split.
        for (let earlier = boundary; earlier > 0; earlier--) if (source[earlier - 1]?.text === '\u00ad'
          && !documentLineBreakForbidden(source[earlier - 1]!.text, source[earlier]!.text)) { boundary = earlier; break }
      }
      // A minimal glued span can be wider than the column. It must overflow as
      // one span rather than create a line break at its prohibited boundary.
      if (boundary === 0 || !source.slice(0, boundary).some(glyph => glyph.note?.role !== 'bodyLabel')) break
      cut = boundary
      painted = prepareLine(cut); paintedWidth = painted.reduce((sum, glyph) => sum + glyph.width, 0)
    }
    const overflow = source.slice(cut), lineEnd = overflow[0]?.offset ?? requestedEnd
    glyphs = painted; lineWidth = paintedWidth
    let leadingAdvance: number | undefined
    if (implicit && options.codeTabGrid?.decimal && glyphs.length) {
      // An automatic cell tab owns no source character. Finish the actual
      // physical line first, then place its own decimal/numeric anchor. A full
      // wrapped line can consume the gap, as in Word-compatible tab formatting.
      const anchor = decimalAnchorWidth(glyphs, options.codeTabGrid.decimal, measurer)
      leadingAdvance = Math.max(0, implicit.positionPx - (options.tabOriginPx?.(lines.length) ?? 0) - anchor)
      if (options.softWrap !== false) leadingAdvance = Math.min(leadingAdvance, Math.max(0, availableWidth() - lineWidth))
    }
    const textHeight = Math.max(minimumFontHeight, ...(glyphs.length ? glyphs.map(glyph => glyph.run.fontSize * 4 / 3)
      : [runs[0]?.fontSize ? runs[0].fontSize * 4 / 3 : minimumFontHeight]))
    let ascent = textHeight * 0.82, descent = textHeight * 0.18
    for (const glyph of glyphs) if (glyph.shaped) { ascent = Math.max(ascent, glyph.shaped.ascender); descent = Math.max(descent, glyph.shaped.descender) }
    const hasObject = glyphs.some(glyph => glyph.shaped || glyph.latex || glyph.chartAtom?.chart.placement.wrappingStyle===DocWrapStyle.Inline&&glyph.width>0 || glyph.shapeAtom && documentShapeInlinePrimary(glyph.shapeAtom) || glyph.imageAtom && glyph.width>0 && (glyph.imageAtom.image.wrappingStyle ?? 'inline') === 'inline')
    if (hasObject) for (const glyph of glyphs) {
      const offset = glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * 0.4 : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * 0.2 : 0
      const inlineImage = glyph.imageAtom && glyph.width>0 && (glyph.imageAtom.image.wrappingStyle ?? 'inline') === 'inline' ? glyph.imageAtom : undefined
      const inlineShape = glyph.shapeAtom && documentShapeInlinePrimary(glyph.shapeAtom) ? glyph.shapeAtom : undefined
      const inlineChart=glyph.chartAtom?.chart.placement.wrappingStyle===DocWrapStyle.Inline&&glyph.width>0?glyph.chartAtom:undefined
      ascent = Math.max(ascent,inlineChart?inlineChart.box.height: inlineShape ? inlineShape.box.height : inlineImage ? inlineImage.box.height : (glyph.latex?.baseline ?? glyph.run.fontSize * 4 / 3 * 0.82) - offset)
      descent = Math.max(descent,inlineChart|| inlineShape || inlineImage ? 0 : (glyph.latex ? glyph.latex.height - glyph.latex.baseline : glyph.run.fontSize * 4 / 3 * 0.18) + offset)
    }
    lines.push({ glyphs, start: lineStart, end: lineEnd, width: lineWidth + (leadingAdvance ?? 0), fontHeight: hasObject ? ascent + descent : textHeight,
      ...(manualBreak && !overflow.length && display?.doNotExpandShiftReturn ? { suppressLineExpansion: true as const } : {}),
      bidiBaseLevel: glyphs.find(glyph => glyph.note?.role !== 'bodyLabel')?.bidiBaseLevel ?? bidi?.paragraphLevel ?? fallbackBase,
      ...(hasObject ? { ascent } : {}), ...(tabGrid?.barsPx?.length ? {
        tabBars: tabGrid.barsPx.map(position => position - (options.tabOriginPx?.(lines.length) ?? 0)) } : {}),
      ...(tabGrid?.direction ? { tabDirection: tabGrid.direction } : {}), ...(leadingAdvance !== undefined ? { leadingAdvance } : {}) })
    glyphs = repositionParagraphTabs(overflow); lineWidth = glyphs.reduce((sum, glyph) => sum + glyph.width, 0); lineStart = lineEnd
    } while (force && glyphs.length)
  }
  const currentRightTab = (offset: number, position = lineWidth): LayoutRightTabStop | undefined => {
    const stops = (typeof rightTabs === 'function' ? rightTabs(lines.length) : rightTabs ?? [])
      .filter(stop => stop.offset === offset && (stop.right === undefined || Number.isFinite(stop.right) && stop.right >= 0))
      .sort((a, b) => (a.right ?? availableWidth()) - (b.right ?? availableWidth()))
    return stops.find(stop => Math.min(stop.right ?? availableWidth(), availableWidth()) > position) ?? stops.at(-1)
  }
  for (let index = 0; index < tokens.length;) {
    const token = tokens[index]!
    if (token.note?.markerId && token.offset === textUnits) { glyphs.push(token); lineWidth += token.width; index++; continue }
    if (token.text === '\n' || token.text === '\u2028') { commit(token.offset, true, token.text === '\u2028'); lineStart = token.end; index++; continue }
    if (token.text === '\t' && (options.tabSize !== undefined || options.paragraphTabGrid
      && options.paragraphTabOffsets?.has(token.offset) && !currentRightTab(token.offset))) {
      const grid: DocumentCodeTabGrid = tabGrid ?? { stepPx: Math.max(1, Math.round(measurer.measure(' '.repeat(options.tabSize!), runFont(runs[0] ?? token.run)) * 15)) / 15 }
      const followingGlyphs: RawGlyph[] = []
      for (let next = index + 1; next < tokens.length; next++) {
        const glyph = tokens[next]!
        if (glyph.text === '\t' || glyph.text === '\n' || glyph.text === '\u2028') break
        followingGlyphs.push(glyph)
      }
      const followingWidth = followingGlyphs.reduce((sum, glyph) => sum + glyph.width, 0)
      const placement = () => resolveTabPlacement(token, grid, lineWidth, options.tabOriginPx?.(lines.length) ?? 0, followingGlyphs,
        grid.fixedTabStops ? glyphs.reduce((count, glyph) => count + Number(glyph.text === '\t'), 0) : 0)
      let target = placement()
      if (options.softWrap !== false && lineWidth > 0 && (target.advance < -1e-7 || lineWidth + target.advance + (target.aligned ? followingWidth : 0) > availableWidth())) {
        commit(token.offset); target = placement()
      }
      const advance = Math.max(0, target.advance)
      glyphs.push({ ...token, width: advance, tab: { ...tabLeaderGlyph(advance, target.leader, token.font, measurer),
        ...(options.paragraphTabGrid ? { positionPx: target.positionPx, alignment: target.alignment } : {}) } })
      lineWidth += advance; index++; continue
    }
    let tab = token.text === '\t' ? currentRightTab(token.offset) : undefined
    if (tab) {
      let followingWidth = 0
      for (let following = index + 1; following < tokens.length; following++) {
        const glyph = tokens[following]!
        if (glyph.text === '\t' || glyph.text === '\n' || glyph.text === '\u2028') break
        followingWidth += glyph.width
      }
      const followingAnchor = tab.alignment === 'left' ? 0 : followingWidth
      let target = Math.min(tab.right ?? availableWidth(), availableWidth())
      if (lineWidth > 0 && target - lineWidth - followingAnchor < -1e-6) {
        commit(token.offset)
        tab = currentRightTab(token.offset) ?? tab
        target = Math.min(tab.right ?? availableWidth(), availableWidth())
      }
      const gap = Math.max(0, target - lineWidth - followingAnchor)
      glyphs.push({ ...token, width: gap, tab: tabLeaderGlyph(gap, tab.leader, token.font, measurer) })
      lineWidth += gap; index++
      continue
    }
    let end = index + 1
    while (end < tokens.length && (tokens[end - 1]!.note?.role === 'bodyLabel' && !['\t', '\n', '\u2028'].includes(tokens[end]!.text) || !wordWrap && documentGlyphJoinsWord(tokens[end - 1]!) && documentGlyphJoinsWord(tokens[end]!)
      || documentLineBreakForbidden(tokens[end - 1]!.text, tokens[end]!.text))) end++
    const word = tokens.slice(index, end)
    const wordWidth = word.reduce((sum, glyph) => sum + glyph.width, 0)
    if (options.softWrap !== false && lineWidth > 0 && lineWidth + wordWidth > availableWidth()
      && !documentLineBreakForbidden(glyphs.at(-1)?.text ?? '', token.text)) commit(token.offset)
    for (const glyph of word) {
      if (options.softWrap !== false && lineWidth > 0 && lineWidth + glyph.width > availableWidth()
        && glyphs.at(-1)?.note?.role !== 'bodyLabel'
        && !documentLineBreakForbidden(glyphs.at(-1)?.text ?? '', glyph.text)) commit(glyph.offset)
      glyphs.push(glyph); lineWidth += glyph.width
    }
    index = end
  }
  commit(offset, true)
  return lines
}

export function positionLine(raw: RawLine, target: TextTarget, x: number, y: number, width: number, lineHeight: number, page: number, align: DocumentBlock['style']['align'], justify: boolean, marker?: string): LayoutLine {
  const tabbed = raw.leadingAdvance !== undefined || raw.glyphs.some(glyph => glyph.tab !== undefined)
  const spare = Math.max(0, width - raw.width)
  const shift = tabbed && raw.tabDirection === 'rtl' ? spare : !tabbed && align === 'center' ? spare / 2 : !tabbed && align === 'right' ? spare : 0
  const spaces = raw.glyphs.filter(glyph => glyph.text === ' ' && !glyph.comb).length
  const gap = !tabbed && !raw.suppressLineExpansion && align === 'justify' && justify && spaces ? spare / spaces : 0
  const baseline = y + (lineHeight - raw.fontHeight) / 2 + (raw.ascent ?? raw.fontHeight * 0.82)
  let cursor = x + shift + (raw.leadingAdvance ?? 0)
  const positions = new Map<number, LayoutGlyph>()
  const visual = documentBidiVisualOrder(raw.glyphs.map((glyph, sourceIndex) => ({ ...glyph, sourceIndex })), raw.bidiBaseLevel ?? 0)
  for (const glyph of visual) {
    const value: LayoutGlyph = { ...glyph, x: cursor, y, height: lineHeight, naturalWidth: glyph.gridInkWidth ?? glyph.width, width: glyph.width + (glyph.text === ' ' && !glyph.comb ? gap : 0) }
    value.direction = glyph.bidiLevel! % 2 ? 'rtl' : 'ltr'
    if (glyph.latex) {
      const offset = glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * 0.4 : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * 0.2 : 0
      value.y = baseline + offset - glyph.latex.baseline; value.height = glyph.latex.height
    }
    if (glyph.imageAtom && glyph.width>0 && (glyph.imageAtom.image.wrappingStyle ?? 'inline') === 'inline') {
      value.y = baseline - glyph.imageAtom.box.height; value.height = glyph.imageAtom.box.height
    }
    if (glyph.shapeAtom && documentShapeInlinePrimary(glyph.shapeAtom)) {
      value.y = baseline - glyph.shapeAtom.box.height; value.height = glyph.shapeAtom.box.height
    }
    if(glyph.chartAtom?.chart.placement.wrappingStyle===DocWrapStyle.Inline&&glyph.width>0){value.y=baseline-glyph.chartAtom.box.height;value.height=glyph.chartAtom.box.height}
    cursor += value.width
    positions.set(glyph.sourceIndex, value)
  }
  // Existing source transformations consume logical order. Only x/direction
  // reflect the visual permutation; no source run or text string is reversed.
  const glyphs = raw.glyphs.map((_, index) => positions.get(index)!)
  return { x: raw.embedded ? x : x + shift, y, width: raw.embedded ? width : Math.max(2, cursor - x - shift), height: lineHeight, glyphLineHeight: raw.fontHeight, target, start: raw.start, end: raw.end, baseline, glyphs, page, marker,
    ...(raw.embedded ? { embedded: true as const } : {}),
    direction: (raw.bidiBaseLevel ?? 0) % 2 ? 'rtl' : 'ltr',
    ...(raw.tabBars?.length ? { tabBars: raw.tabBars.map(position => raw.tabDirection === 'rtl' ? x + width - position : x + position) } : {}) }
}
