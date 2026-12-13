import type { DocumentBlock, DocumentCodeConfig, InlineRun } from '../../../domain/model'
import { documentCodeDecimalFormat, type DocumentCodeDecimalFormat } from './document-code-decimal'

export interface DocumentCodeTabFont {
  family: string; sizePt: number; bold: boolean; italic: boolean
  verticalAlign: 'baseline' | 'subscript' | 'superscript'
}
export interface DocumentCodeNativeTabSource {
  version: 1; tabSize: number; font: DocumentCodeTabFont
  direction?: 'ltr' | 'rtl'
  /** Resolved Duke paragraph stops, including unsupported alignments. No XML or text copy. */
  stops: unknown[]; defaultStopTwips: number
}
export interface DocumentCodeTabMetric {
  paragraphId: string; tabSize: number; font: DocumentCodeTabFont
  advancePx: number; extentPx: number; textHash: string; textLength: number
  runFonts: Array<DocumentCodeTabFont & { eastAsiaFamily?: string; textLength: number }>
}
export interface DocumentCodeTabMetrics {
  version: 1; source: { kind: 'canvas2d' | 'native'; id: string }
  entries: DocumentCodeTabMetric[]
}
export interface DocumentCodeTabGrid {
  stepPx: number; stopsPx?: readonly number[]; defaultStepPx?: number
  /** Native stops are measured from this logical leading edge. */
  direction?: 'ltr' | 'rtl'
  nativeStops?: readonly DocumentCodeNativeTabStop[]
  /** Public paragraph stops indexed by tab ordinal on each physical line. */
  fixedTabStops?: true
  barsPx?: readonly number[]
  decimal?: DocumentCodeDecimalFormat
  /** Each physical cell line can align to one decimal stop without a source tab character. */
  implicitDecimal?: boolean
}
export interface DocumentCodeNativeTabStop {
  positionPx: number; alignment: 'left' | 'center' | 'right' | 'decimal'
  leader: 'none' | 'dots' | 'dashes' | 'underline' | 'heavy' | 'middleDots'
}

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

/** A bounded provenance check for the extent measurement, not a security digest. */
export function documentCodeTabTextIdentity(block: DocumentBlock): { textHash: string; textLength: number } {
  let hash = 2166136261, textLength = 0
  for (const run of block.runs) for (let index = 0; index < run.text.length; index++) {
    hash = Math.imul(hash ^ run.text.charCodeAt(index), 16777619) >>> 0; textLength++
  }
  return { textHash: hash.toString(16).padStart(8, '0'), textLength }
}

/** A Word paragraph owns one tab grid. Mixed runs retain their own text fonts. */
export function documentCodeTabFont(block: DocumentBlock): DocumentCodeTabFont {
  const run = block.runs[0]
  return { family: run?.fontFamily || (typeof block.metadata.documentCodeFontFamily === 'string' ? block.metadata.documentCodeFontFamily : 'Consolas'),
    sizePt: run?.fontSize ?? 10, bold: run?.bold === true, italic: run?.italic === true, verticalAlign: run?.verticalAlign ?? 'baseline' }
}

export function documentCodeTabRunFonts(block: DocumentBlock): DocumentCodeTabMetric['runFonts'] {
  return block.runs.map(run => ({ ...documentCodeTabFont({ ...block, runs: [run] }),
    ...(run.eastAsiaFontFamily === undefined ? {} : { eastAsiaFamily: run.eastAsiaFontFamily }), textLength: run.text.length }))
}

export function documentCodeTabRun(font: DocumentCodeTabFont): InlineRun {
  return { id: 'code-tab-font', text: '', fontFamily: font.family, fontSize: font.sizePt, bold: font.bold, italic: font.italic,
    verticalAlign: font.verticalAlign, underline: false, strike: false, color: '#000000' }
}

function sourceStops(block: DocumentBlock): unknown[] {
  const details = record(record(block.metadata.source).details), native = record(details.officeParagraphTabs)
  const stops = native.version === 1 && Array.isArray(native.stops) ? native.stops : record(details.style).tabStops
  return Array.isArray(stops) ? stops : []
}

export function documentCodeNativeDirection(block: DocumentBlock): 'ltr' | 'rtl' {
  const native = record(record(record(block.metadata.source).details).officeParagraphTabs)
  return native.version === 1 && native.direction === 'rtl' ? 'rtl' : 'ltr'
}

export function captureDocumentCodeTabSource(block: DocumentBlock, code: DocumentCodeConfig, defaultStopTwips = 720): void {
  const source = record(record(record(block.metadata.source).details).sourceFormat)
  if (source.version !== 1 || typeof source.propertiesXml !== 'string') return
  if (!Number.isSafeInteger(defaultStopTwips) || defaultStopTwips <= 0 || defaultStopTwips > 31680) throw new RangeError('文档默认 Tab 停站无效。')
  block.metadata.officeCodeTabSource = { version: 1, tabSize: code.tabSize, font: documentCodeTabFont(block),
    stops: structuredClone(sourceStops(block)), direction: documentCodeNativeDirection(block), defaultStopTwips } satisfies DocumentCodeNativeTabSource
}

export function documentCodeNativeTabSource(block: DocumentBlock, tabSize: number): DocumentCodeNativeTabSource | undefined {
  const source = record(block.metadata.officeCodeTabSource), font = documentCodeTabFont(block), before = record(source.font)
  const native = record(record(record(block.metadata.source).details).sourceFormat)
  if (source.version !== 1 || source.tabSize !== tabSize || Object.entries(font).some(([key, value]) => before[key] !== value)
    || native.version !== 1 || typeof native.propertiesXml !== 'string'
    || (source.direction ?? 'ltr') !== documentCodeNativeDirection(block)
    || !Array.isArray(source.stops) || JSON.stringify(source.stops) !== JSON.stringify(sourceStops(block))
    || typeof source.defaultStopTwips !== 'number' || !Number.isSafeInteger(source.defaultStopTwips) || source.defaultStopTwips <= 0 || source.defaultStopTwips > 31680) return undefined
  return { version: 1, tabSize, font, stops: source.stops, direction: documentCodeNativeDirection(block), defaultStopTwips: source.defaultStopTwips }
}

// Resolve declarations before interpreting leader support, decimal alignment or bars.
// Keep the raw sequence for the native baseline and lossless write-back.
function effectiveCodeStops(raw: readonly unknown[]): Record<string, unknown>[] {
  const byPosition = new Map<number, Record<string, unknown>>(), unresolved: Record<string, unknown>[] = []
  for (const value of raw) {
    const stop = record(value), position = stop.positionTwips
    if (typeof position === 'number' && Number.isSafeInteger(position)) byPosition.set(position, stop)
    else unresolved.push(stop)
  }
  return [...byPosition.values(), ...unresolved].filter(stop => stop.alignment !== 'clear' && stop.clear !== true)
}

export function documentCodeTabGrid(block: DocumentBlock, tabSize: number, measuredStepPx: number, locale?: string, nativeTable = false): DocumentCodeTabGrid {
  // A native bar is paragraph decoration, independent of the code font/grid.
  const baseline = record(block.metadata.officeCodeTabSource), raw = sourceStops(block)
  const sourceFormat = record(record(record(block.metadata.source).details).sourceFormat)
  const sameNative = baseline.version === 1 && sourceFormat.version === 1 && typeof sourceFormat.propertiesXml === 'string'
    && Array.isArray(baseline.stops) && JSON.stringify(baseline.stops) === JSON.stringify(raw)
    && (baseline.direction ?? 'ltr') === documentCodeNativeDirection(block)
  const active = effectiveCodeStops(raw)
  const rtl = documentCodeNativeDirection(block) === 'rtl'
  const bars = sameNative
    ? [...new Set(active.flatMap(stop => { return stop.alignment === 'bar' && typeof stop.positionTwips === 'number'
      && Number.isSafeInteger(stop.positionTwips) && stop.positionTwips >= 0 ? [stop.positionTwips / 15] : [] }))].sort((a, b) => a - b) : []
  const source = documentCodeNativeTabSource(block, tabSize)
  const positioned = active.filter(stop => stop.alignment !== 'bar'), text = block.runs.map(run => run.text).join('')
  const implicit = nativeTable && sameNative && positioned.length === 1 && record(positioned[0]).alignment === 'decimal'
    && (record(positioned[0]).leader === undefined || record(positioned[0]).leader === 'none')
    && text.length > 0 && !/[\t\r]/u.test(text)
  const current = source ?? (implicit && typeof baseline.defaultStopTwips === 'number' && Number.isSafeInteger(baseline.defaultStopTwips) && baseline.defaultStopTwips > 0
    && baseline.defaultStopTwips <= 31680 ? { stops: raw, direction: documentCodeNativeDirection(block), defaultStopTwips: baseline.defaultStopTwips } : undefined)
  if (current && (!rtl || !implicit)) {
    const stops: DocumentCodeNativeTabStop[] = []
    let supported = true
    for (const stop of positioned) {
      const alignment = stop.alignment === 'start' ? (rtl ? 'right' : 'left')
        : stop.alignment === 'end' ? (rtl ? 'left' : 'right') : stop.alignment
      const leader = stop.leader === undefined || stop.leader === 'none' ? 'none' : stop.leader === 'dot' ? 'dots'
        : stop.leader === 'hyphen' ? 'dashes' : stop.leader === 'underscore' ? 'underline' : stop.leader === 'heavy' ? 'heavy' : stop.leader === 'middleDot' ? 'middleDots' : undefined
      if (alignment !== 'left' && alignment !== 'center' && alignment !== 'right' && alignment !== 'decimal' || leader === undefined
        || typeof stop.positionTwips !== 'number' || !Number.isSafeInteger(stop.positionTwips) || stop.positionTwips < 0) { supported = false; break }
      stops.push({ positionPx: stop.positionTwips / 15, alignment, leader })
    }
    if (supported) {
      const resolved = stops.sort((a, b) => a.positionPx - b.positionPx)
      return { ...(rtl ? { direction: 'rtl' as const } : {}), stepPx: measuredStepPx, stopsPx: resolved.map(stop => stop.positionPx), nativeStops: resolved, defaultStepPx: current.defaultStopTwips / 15,
        ...(bars.length ? { barsPx: bars } : {}), ...(resolved.some(stop => stop.alignment === 'decimal') ? { decimal: documentCodeDecimalFormat(locale) } : {}),
        ...(implicit ? { implicitDecimal: true } : {}) }
    }
  }
  if (!Number.isFinite(measuredStepPx) || measuredStepPx <= 0) throw new RangeError('代码 Tab 字体度量无效。')
  // Quantize the same complete-space sample once for Canvas and w:pos.
  return { ...(rtl ? { direction: 'rtl' as const } : {}), stepPx: Math.max(1, Math.round(measuredStepPx * 15)) / 15, ...(bars.length ? { barsPx: bars } : {}) }
}

export function documentCodeTabAdvance(grid: DocumentCodeTabGrid, lineWidth: number, originPx = 0): number {
  const position = lineWidth + originPx
  const stop = grid.stopsPx?.find(stop => stop > position + 1e-7)
  if (stop !== undefined) return Math.max(0, stop - position)
  const step = grid.defaultStepPx ?? grid.stepPx
  if (step === 0) return 0
  return (Math.floor((position + 1e-7) / step) + 1) * step - position
}
