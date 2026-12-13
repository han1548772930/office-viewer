import type { LayoutTabLeader } from './document-layout-types'

/** The width is the physical column/cell, not the current free wrap band. */
export interface DocumentPositionedTabFrame {
  width: number
  indentStart: number
  indentEnd: number
}

const leaders: readonly LayoutTabLeader[] = ['none', 'none', 'dots', 'dashes', 'underline', 'heavy', 'middleDots']
const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value)
  ? value as Record<string, unknown> : {}

/** ITextStyle.positionedTab belongs to one tab glyph, never to all stops in
 * the paragraph. Use the same expanded field extent for fitting and shaping. */
export function documentPositionedTab(metadata: unknown, frame: DocumentPositionedTabFrame, position: number,
  followingWidth: number, initialWidth: number) {
  const source = record(metadata), direct = record(source.univerTextStyle), resolution = record(source.univerTextStyleResolution)
  const inherited = resolution.version === 1 ? record(resolution.inherited) : {}
  const value = record(direct.positionedTab === undefined ? inherited.positionedTab : direct.positionedTab)
  if (value.relativeTo !== 'margin' && value.relativeTo !== 'indent') return
  const alignment = value.alignment
  if (alignment !== 0 && alignment !== 1 && alignment !== 2 && alignment !== 3) return
  const leader = value.leader === undefined ? 'none' : typeof value.leader === 'number' ? leaders[value.leader] : undefined
  if (!leader) return
  const start = value.relativeTo === 'indent' ? frame.indentStart : 0
  const end = frame.width - (value.relativeTo === 'indent' ? frame.indentEnd : 0)
  const positionPx = alignment === 3 ? end : alignment === 2 ? (start + end) / 2 : start
  const target = positionPx - (alignment === 3 ? followingWidth : alignment === 2 ? followingWidth / 2 : 0)
  const advance = target - position
  // The fixed renderer replaces the provisional tab only for a positive gap.
  if (advance <= 0) return { advance: initialWidth, leader: 'none' as const, aligned: false,
    positionPx: position + initialWidth, alignment: 'left' as const }
  return { advance, leader, aligned: alignment === 2 || alignment === 3, positionPx,
    alignment: alignment === 3 ? 'right' as const : alignment === 2 ? 'center' as const : 'left' as const }
}
