import type { DocumentBlock } from '../../../domain/model'
import type { DocumentCodeNativeTabStop, DocumentCodeTabGrid } from '../code-blocks/document-code-tabs'
import { documentCodeDecimalFormat } from '../code-blocks/document-code-decimal'
import { runText } from '../model/document-model'
import { documentParagraphDirection } from './document-bidi-line'

const record = (value: unknown): Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const publicAlignments = ['start', 'start', 'center', 'end']
const publicLeaders = ['none', 'none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot']

export interface DocumentParagraphTabs {
  grid: DocumentCodeTabGrid
  offsets: ReadonlySet<number>
}

export interface DocumentParagraphTabOptions {
  defaultStepPx?: number
  tabCharacterGrid?: number
  noTabHangIndent?: boolean
  locale?: string
  excludedOffsets?: ReadonlySet<number>
  /** Regenerated paragraphs can replace their old resolved native source. */
  sourceStops?: readonly unknown[]
}

/** Native and ordinary tabs share the physical column/cell grid and the existing
 * text engine. Unsupported active declarations remain unresolved author data. */
export function documentParagraphTabs(block: DocumentBlock, options: DocumentParagraphTabOptions = {}): DocumentParagraphTabs | undefined {
  const rtl = documentParagraphDirection(block) === 'rtl'
  const offsets = new Set([...runText(block.runs).matchAll(/\t/g)].map(match => match.index)
    .filter(offset => !options.excludedOffsets?.has(offset)))
  if (!offsets.size) return undefined
  const fallbackStepPx = options.defaultStepPx ?? 36
  if (!Number.isFinite(fallbackStepPx) || fallbackStepPx <= 0) throw new RangeError('段落的默认制表网格无效。')
  const details = record(record(block.metadata.source).details), native = record(details.officeParagraphTabs)
  // An explicit empty typed source has cleared inherited stops; legacy cached
  // properties must not restore them after the parser resolves the style chain.
  const raw = options.sourceStops ?? (native.version === 1 && Array.isArray(native.stops) ? native.stops : record(details.style).tabStops)
  const declarations = new Map<number, Record<string, unknown>>()
  for (const value of Array.isArray(raw) ? raw : []) {
    const stop = record(value)
    if (typeof stop.positionTwips !== 'number' || !Number.isInteger(stop.positionTwips) || stop.positionTwips < -0x80000000 || stop.positionTwips > 0x7fffffff) return undefined
    declarations.set(stop.positionTwips / 15, stop)
  }
  const source = record(block.metadata.univerBodyParagraphSource)
  const resolution = record(block.metadata.univerParagraphPaginationResolution)
  const styleIdentity = block.metadata.documentParagraphStyleIdentity
  const namedStyleDetached = typeof styleIdentity === 'string' && styleIdentity.startsWith('named:')
  const inherited = resolution.version === 1 && !namedStyleDetached ? record(resolution.inherited) : {}
  const authored = source.version === 1 ? record(record(source.paragraph).paragraphStyle) : {}
  const fixed = authored.fixedTabStops ?? inherited.fixedTabStops
  const authoredStep = authored.defaultTabStop ?? inherited.defaultTabStop
  if (authoredStep != null && (typeof authoredStep !== 'number' || !Number.isFinite(authoredStep) || authoredStep < 0)) return undefined
  // GridType.LINES_AND_CHARS and SNAP_TO_CHARS use character units for
  // automatic stops only. Explicit and native offsets stay in physical units.
  const snap = block.style.snapToGrid ?? authored.snapToGrid ?? inherited.snapToGrid ?? true
  const factor = (snap === true || snap === 1) ? options.tabCharacterGrid ?? 1 : 1
  const defaultStepPx = (authoredStep ?? fallbackStepPx) * factor
  if (!Number.isFinite(defaultStepPx) || !Number.isFinite(factor) || factor < 0) return undefined
  if (options.sourceStops === undefined) {
    for (const style of [inherited, authored]) for (const value of Array.isArray(style.tabStops) ? style.tabStops : []) {
      const stop = record(value), offset = stop.offset
      if (typeof offset !== 'number' || !Number.isFinite(offset)) return undefined
      // A declaration replaces the entire same-position stop, including its leader or clear.
      declarations.set(offset, { clear: stop.clear,
        alignment: typeof stop.alignment === 'number' ? publicAlignments[stop.alignment] ?? 'unsupported' : 'unsupported',
        leader: stop.leader === undefined ? 'none'
          : typeof stop.leader === 'number' ? publicLeaders[stop.leader] ?? 'unsupported' : 'unsupported' })
    }
  }
  const stops = new Map<number, DocumentCodeNativeTabStop>(), bars = new Set<number>()
  for (const [positionPx, stop] of declarations) {
    if (stop.clear === true || stop.alignment === 'clear') continue
    if (stop.alignment === 'bar') { bars.add(positionPx); continue }
    const alignment = stop.alignment === undefined || stop.alignment === 'start' ? (rtl ? 'right' : 'left')
      : stop.alignment === 'end' ? (rtl ? 'left' : 'right') : stop.alignment
    const leader = stop.leader === undefined || stop.leader === 'none' ? 'none' : stop.leader === 'dot' ? 'dots'
      : stop.leader === 'hyphen' ? 'dashes' : stop.leader === 'underscore' ? 'underline' : stop.leader === 'heavy' ? 'heavy' : stop.leader === 'middleDot' ? 'middleDots' : undefined
    if (!['left', 'center', 'right', 'decimal'].includes(String(alignment)) || leader === undefined) return undefined
    stops.set(positionPx, { positionPx, alignment: alignment as DocumentCodeNativeTabStop['alignment'], leader })
  }
  const start = block.style.indentStart ?? block.style.indent * 24
  // Fixed getParagraphTabStops adds a hanging stop without changing the model.
  if ((block.style.hanging ?? 0) > 0 && options.noTabHangIndent !== true && !stops.has(start))
    stops.set(start, { positionPx: start, alignment: rtl ? 'right' : 'left', leader: 'none' })
  const nativeStops = [...stops.values()].sort((a, b) => a.positionPx - b.positionPx)
  return { offsets, grid: { ...(fixed === true || fixed === 1 ? { fixedTabStops: true as const } : {}), stepPx: defaultStepPx, defaultStepPx, direction: rtl ? 'rtl' : 'ltr', nativeStops,
    ...(bars.size ? { barsPx: [...bars].sort((a, b) => a - b) } : {}),
    ...(nativeStops.some(stop => stop.alignment === 'decimal') ? { decimal: documentCodeDecimalFormat(options.locale) } : {}) } }
}
