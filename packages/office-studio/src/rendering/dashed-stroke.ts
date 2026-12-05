import type { LineCommand, RectCommand, RenderRect } from './contracts'

/** Clip geometry after measuring the full path, so adjacent frozen panes share
 * one phase. Both drivers consume these same dash segments. */
export function dashedStrokeLines(command: LineCommand | RectCommand): LineCommand[] | undefined {
  if (!command.dash?.length) return undefined
  if (command.dash.some(value => !Number.isFinite(value) || value < 0)
    || command.dashOffset !== undefined && !Number.isFinite(command.dashOffset)) throw new RangeError('虚线长度或相位无效。')
  const pattern = command.dash.length % 2 ? [...command.dash, ...command.dash] : [...command.dash]
  const period = pattern.reduce((sum, value) => sum + value, 0)
  if (!period) return undefined
  if (!Number.isFinite(period) || pattern.length > 1024) throw new RangeError('虚线图案超出绘制预算。')
  if ((!command.lineCap || command.lineCap === 'butt') && pattern.every((value, index) => index % 2 !== 0 || value === 0)) return []
  const width = (command.kind === 'line' ? command.width : command.strokeWidth) ?? 1
  const color = command.kind === 'line' ? command.color : command.stroke
  if (!color || !Number.isFinite(width) || width <= 0) return []
  const paths = command.kind === 'line' ? [[command.x1, command.y1, command.x2, command.y2]]
    : [[command.x, command.y, command.x + command.width, command.y],
      [command.x + command.width, command.y, command.x + command.width, command.y + command.height],
      [command.x + command.width, command.y + command.height, command.x, command.y + command.height],
      [command.x, command.y + command.height, command.x, command.y]]
  const result: LineCommand[] = []
  const append = (x1: number, y1: number, dx: number, dy: number, length: number, start: number, end: number) => {
    if (result.length >= 100_000) throw new RangeError('虚线路径超过绘制预算。')
    const unitX = dx / length, unitY = dy / length
    result.push({ kind: 'line', x1: x1 + unitX * start, y1: y1 + unitY * start,
      x2: x1 + unitX * end, y2: y1 + unitY * end, color, width, lineCap: command.lineCap,
      pixelSnap: command.pixelSnap, clip: command.clip, matrix: command.matrix, localClip: command.localClip,
      physicalPixelWidth: command.physicalPixelWidth,
      drawingRef: command.drawingRef, drawingOverlay: command.drawingOverlay })
  }
  let distance = 0, iterations = 0
  for (const path of paths) {
    const [x1, y1, x2, y2] = path as [number, number, number, number]
    const dx = x2 - x1, dy = y2 - y1, length = Math.hypot(dx, dy)
    if (!Number.isFinite(length)) throw new RangeError('虚线路径坐标无效。')
    if (!length) continue
    const visible = command.clip && !command.matrix ? clippedDistances(x1, y1, dx, dy, length, command.clip, width / 2) : [0, length]
    if (visible) {
      const [first, limit] = visible as [number, number]
      if (limit + period === limit) {
        // Cycle boundaries are closer than one representable coordinate unit.
        // Draw one clipped line instead of hanging or aborting the entire frame.
        if (first < limit) append(x1, y1, dx, dy, length, first, limit)
        distance += length
        continue
      }
      let start = first, phase = (((command.dashOffset ?? 0) + distance + start) % period + period) % period, index = 0
      while (index < pattern.length - 1 && (pattern[index] === 0 ? phase > 0 || index % 2 !== 0 : phase >= pattern[index]!)) {
        phase -= pattern[index]!; index++
      }
      let remaining = pattern[index]! - phase
      while (start < limit) {
        if (++iterations > 1_000_000) throw new RangeError('虚线路径超过分段计算预算。')
        if (remaining <= 0) {
          if (index % 2 === 0 && pattern[index] === 0 && command.lineCap && command.lineCap !== 'butt') append(x1, y1, dx, dy, length, start, start)
          index = (index + 1) % pattern.length; remaining = pattern[index]!; continue
        }
        const end = remaining >= limit - start ? limit : Math.min(limit, start + remaining)
        if (index % 2 === 0 && end > start) {
          append(x1, y1, dx, dy, length, start, end)
        }
        // The element is now consumed (or the path clipped). Subtracting the
        // rounded coordinate delta can leave an unrepresentable positive tail.
        remaining = 0; start = end
      }
    }
    distance += length
  }
  return result
}

function clippedDistances(x: number, y: number, dx: number, dy: number, length: number, clip: RenderRect, half: number): [number, number] | undefined {
  let first = 0, last = 1
  for (const [direction, offset] of [[-dx, x - clip.x + half], [dx, clip.x + clip.width + half - x],
    [-dy, y - clip.y + half], [dy, clip.y + clip.height + half - y]]) {
    if (direction === 0) { if (offset! < 0) return; continue }
    const ratio = offset! / direction!
    if (direction! < 0) first = Math.max(first, ratio)
    else last = Math.min(last, ratio)
    if (first >= last) return
  }
  return [first * length, last * length]
}
