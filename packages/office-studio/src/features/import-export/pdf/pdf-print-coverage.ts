import type { DrawCommand, RenderRect, RenderScene } from '../../../rendering/contracts.ts'

/** Page-space bounds shared by occlusion tests and semantic export. */
export function printedRunBounds(command: DrawCommand): RenderRect | undefined {
  const run = command.printedRun, m = command.matrix
  if (!run || command.localClip || m && (m.b !== 0 || m.c !== 0 || m.a <= 0 || m.d <= 0)) return
  const x = run.x * (m?.a ?? 1) + (m?.e ?? 0), y = run.y * (m?.d ?? 1) + (m?.f ?? 0)
  const width = run.width * (m?.a ?? 1), height = run.height * (m?.d ?? 1)
  if (width > 0 && height > 0 && Number.isFinite(x + width) && Number.isFinite(y + height)) return { x, y, width, height }
}

// Conservative projection. Even partially occluded runs lose their full text
// and URL. A bitmap or a transformed fill may also hide its transparent area.
function overlay(command: DrawCommand): RenderRect | undefined {
  let x: number, y: number, w: number, h: number
  if (command.kind === 'rect' || command.kind === 'polygon') {
    if (command.fill === 'transparent' || command.fill === 'rgba(0,0,0,0)') return
    if (command.kind === 'polygon') {
      x = y = Infinity
      let right = -Infinity, bottom = -Infinity
      for (const point of command.points) {
        x = Math.min(x, point.x); y = Math.min(y, point.y)
        right = Math.max(right, point.x); bottom = Math.max(bottom, point.y)
      }
      w = right - x; h = bottom - y
    } else { x = command.x; y = command.y; w = command.width; h = command.height }
  } else if (command.kind === 'image' && !command.printedGlyph && command.opacity !== 0) {
    x = command.x; y = command.y; w = command.width; h = command.height
    if (command.rotation) {
      const side = Math.hypot(w, h)
      x += (w - side) / 2; y += (h - side) / 2; w = h = side
    }
  } else return
  const m = command.matrix, clip = command.clip
  if (m) {
    const left = x * m.a + y * m.c + m.e, top = x * m.b + y * m.d + m.f
    x = left + Math.min(0, w * m.a) + Math.min(0, h * m.c)
    y = top + Math.min(0, w * m.b) + Math.min(0, h * m.d)
    const width = Math.abs(w * m.a) + Math.abs(h * m.c)
    h = Math.abs(w * m.b) + Math.abs(h * m.d); w = width
  }
  const right = Math.min(Math.max(x, x + w), clip ? clip.x + clip.width : Infinity)
  const bottom = Math.min(Math.max(y, y + h), clip ? clip.y + clip.height : Infinity)
  x = Math.max(Math.min(x, x + w), clip?.x ?? 0); y = Math.max(Math.min(y, y + h), clip?.y ?? 0)
  if (right > x && bottom > y) return { x, y, width: right - x, height: bottom - y }
}

export function coveredPrintRuns(scene: RenderScene, width: number, height: number): Set<DrawCommand> {
  if (![width, height].every(n => Number.isFinite(n) && n > 0)) throw new RangeError('Invalid PDF print area.')
  const covered = new Set<DrawCommand>(), rows = new Map<number, Map<DrawCommand, RenderRect>>()
  const row = (y: number) => Math.max(0, Math.min(127, Math.floor(y * 128 / height)))
  let visits = 0, entries = 0
  for (const commands of [scene.retainedBackground?.commands ?? [], scene.commands]) for (const command of commands) {
    const run = command.printedRun
    if (run) {
      const frame = printedRunBounds(command)
      if (!frame) continue
      for (let i = row(frame.y); i <= row(frame.y + frame.height); i++) {
        if (++entries > 262144) throw new RangeError('PDF page has too many print fragments.')
        let bucket = rows.get(i)
        if (!bucket) rows.set(i, bucket = new Map())
        bucket.set(command, frame)
      }
      continue
    }
    if (!rows.size) continue
    const box = overlay(command)
    if (!box) continue
    for (let i = row(box.y); i <= row(box.y + box.height); i++) {
      const bucket = rows.get(i)
      if (!bucket) continue
      for (const [other, text] of bucket) {
        if (++visits > 2000000) throw new RangeError('PDF print overlap budget exceeded.')
        const { x, y } = text
        if (x < box.x + box.width && y < box.y + box.height && x + text.width > box.x && y + text.height > box.y) covered.add(other)
        if (covered.has(other)) bucket.delete(other)
      }
    }
  }
  return covered
}
