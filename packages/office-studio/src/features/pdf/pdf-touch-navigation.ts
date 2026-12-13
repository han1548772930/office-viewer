import { PDF_MIN_VIEW_PERCENT } from './pdf-view-input.ts'

export interface PdfContact { x: number; y: number }
export interface PdfPinch extends PdfContact { percent: number; distance: number }

/** Pinch scale is absolute from contact two. Moving both contacts also pans at either limit. */
export function pdfPinch(a: PdfContact, b: PdfContact, initial: number | PdfPinch): PdfPinch {
  const distance = Math.hypot(b.x - a.x, b.y - a.y)
  const percent = typeof initial === 'number' ? initial : initial.percent * distance / Math.max(1, initial.distance)
  return { distance, x: (a.x + b.x) / 2, y: (a.y + b.y) / 2,
    percent: Math.min(400, Math.max(PDF_MIN_VIEW_PERCENT, percent)) }
}

export interface PdfPanSample extends PdfContact { time: number }

export function pdfPanVelocity(samples: readonly PdfPanSample[]): PdfContact {
  let sum = 0, x = 0, y = 0, rank = 1
  const motion = samples.filter(sample => sample.x !== 0 || sample.y !== 0)
  const last = motion.at(-1)
  if (last) for (const sample of motion.slice(-5)) {
    if (last.time - sample.time > 80) continue
    const weight = rank++ ** 2
    sum += weight
    x += sample.x * weight
    y += sample.y * weight
  }
  const limit = (n: number) => Math.max(-4, Math.min(4, n / (sum || 1)))
  return { x: limit(x), y: limit(y) }
}

export function pdfPanStep(velocity: PdfContact, elapsed: number) {
  const decay = Math.exp(-.005 * Math.max(0, Math.min(32, elapsed)))
  const offset = (1 - decay) / .005
  return { dx: velocity.x * offset, dy: velocity.y * offset,
    velocity: { x: velocity.x * decay, y: velocity.y * decay } }
}
