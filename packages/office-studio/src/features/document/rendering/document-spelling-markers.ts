import type { DrawCommand, RenderRect } from '../../../rendering/contracts'

export interface DocumentSpellingLinePiece { from: number; to: number; baseline: number }

/** Coalesce adjacent glyph pieces before drawing so a word gets one continuous wave, including shaped glyphs. */
export function appendDocumentSpellingWaves(commands: DrawCommand[], pieces: DocumentSpellingLinePiece[], clip: RenderRect, scale: number, color: string): void {
  if (!pieces.length) return
  const stroke = Math.max(0.75, scale * 0.8), amplitude = Math.max(0.65, scale), halfWave = Math.max(1.8, 2.2 * scale)
  pieces.sort((a, b) => a.baseline - b.baseline || a.from - b.from)
  let current: DocumentSpellingLinePiece | undefined
  const emit = (piece: DocumentSpellingLinePiece) => {
    const from = Math.max(piece.from, clip.x), to = Math.min(piece.to, clip.x + clip.width)
    if (to <= from || piece.baseline < clip.y || piece.baseline >= clip.y + clip.height) return
    const points: Array<{ x: number; y: number }> = [], lower: typeof points = []
    const start = Math.max(0, Math.floor((from - piece.from) / halfWave))
    const finish = Math.ceil((to - piece.from) / halfWave)
    for (let i = start; i <= finish; i++) {
      const x = Math.max(from, Math.min(to, piece.from + i * halfWave)), dy = i % 2 ? amplitude : 0
      points.push({ x, y: piece.baseline + dy }); lower.push({ x, y: piece.baseline + dy + stroke })
    }
    commands.push({ kind: 'polygon', points: [...points, ...lower.reverse()], fill: color, clip })
  }
  for (const piece of pieces) {
    if (current && Math.abs(piece.baseline - current.baseline) < 0.25 && piece.from <= current.to + 0.5) current.to = Math.max(current.to, piece.to)
    else { if (current) emit(current); current = { ...piece } }
  }
  if (current) emit(current)
}
