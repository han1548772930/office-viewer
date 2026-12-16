import type { ImageCommand, ReadonlyRenderScene, RectCommand, RenderDriver, RenderRect, RetainedSceneBackground } from './contracts'
import { imageCommandGeometry, imageSourceDimensions } from './image-geometry.ts'
import { pixelAlignedStrokeRects } from './geometry.ts'
import { dashedStrokeLines } from './dashed-stroke'
import { SHEET_PATTERN_TILE_SIZE, sheetPatternTile } from './pattern-tile.ts'

/** Paint local image geometry inside the caller's saved context and scene transform. */
export function drawCanvasImage(context: CanvasRenderingContext2D, command: ImageCommand): void {
  const geometry = imageCommandGeometry(command)
  if (!geometry) return
  const dimensions = imageSourceDimensions(command.source), centerX = command.x + command.width / 2, centerY = command.y + command.height / 2
  context.globalAlpha = command.opacity ?? 1
  context.translate(centerX, centerY)
  context.rotate(((command.rotation ?? 0) % 360) * Math.PI / 180)
  context.scale(command.flipX ? -1 : 1, command.flipY ? -1 : 1)
  context.drawImage(command.source, geometry.sourceRect.x * dimensions.width, geometry.sourceRect.y * dimensions.height,
    geometry.sourceRect.width * dimensions.width, geometry.sourceRect.height * dimensions.height,
    geometry.rect.x - centerX, geometry.rect.y - centerY, geometry.rect.width, geometry.rect.height)
}

export function createCanvas2DDriver(canvas: HTMLCanvasElement): RenderDriver {
  const context = canvas.getContext('2d', { alpha: true })
  if (!context) throw new Error('无法创建 Canvas2D 绘图上下文')
  let scaleX = 1, scaleY = 1, backingRatio = 1
  let backgroundCanvas: HTMLCanvasElement | undefined, backgroundDriver: RenderDriver | undefined
  let backgroundOwner: RetainedSceneBackground | undefined, backgroundColor: string | undefined
  const clipRect = ({ x, y, width, height }: RenderRect) => {
    context.beginPath(); context.rect(x, y, width, height); context.clip()
  }
  const patternCache = new Map<string, CanvasPattern>()
  const paintRect = (command: RectCommand) => {
    const { x, y, width, height, pattern } = command
    if (command.fill !== 'transparent') { context.fillStyle = command.fill; context.fillRect(x, y, width, height) }
    if (!pattern || !Number.isFinite(pattern.unit) || pattern.unit <= 0) return
    const key = `${pattern.name}|${pattern.color}`
    let tile = patternCache.get(key)
    if (!tile) {
      const source = canvas.ownerDocument.createElement('canvas'), size = SHEET_PATTERN_TILE_SIZE
      source.width = source.height = size
      const paint = source.getContext('2d')
      if (!paint) return
      const mask = sheetPatternTile(pattern.name)
      paint.fillStyle = pattern.color
      for (let index = 0; index < mask.length; index++) if (mask[index]) paint.fillRect(index % size, Math.floor(index / size), 1, 1)
      tile = context.createPattern(source, 'repeat') ?? undefined
      if (!tile) return
      if (patternCache.size >= 128) patternCache.delete(patternCache.keys().next().value!)
      patternCache.set(key, tile)
    }
    tile.setTransform({ a: pattern.unit, d: pattern.unit, e: x, f: y })
    context.imageSmoothingEnabled = false
    context.fillStyle = tile
    context.fillRect(x, y, width, height)
  }
  const fontsChanged = () => { backgroundOwner = undefined }
  const fonts = globalThis.document?.fonts
  const effectiveWidth = (width: number, physical?: boolean) => physical ? width / Math.max(scaleX, scaleY) : width
  fonts?.addEventListener('loadingdone', fontsChanged)
  return {
    backend: 'canvas2d',
    resize(width, height, pixelRatio) {
      const safePixelRatio = Number.isFinite(pixelRatio) && pixelRatio > 0 ? pixelRatio : 1
      backingRatio = safePixelRatio
      const cssWidth = Math.max(0, width), cssHeight = Math.max(0, height)
      canvas.width = Math.max(1, Math.round(cssWidth * safePixelRatio))
      canvas.height = Math.max(1, Math.round(cssHeight * safePixelRatio))
      // Rounding the backing store makes the effective ratio differ slightly from
      // the requested DPR. Keep drawing coordinates aligned with its actual size.
      scaleX = cssWidth > 0 ? canvas.width / cssWidth : 1
      scaleY = cssHeight > 0 ? canvas.height / cssHeight : 1
      backgroundDriver?.resize(cssWidth, cssHeight, backingRatio)
      backgroundOwner = undefined
    },
    render(scene: ReadonlyRenderScene) {
      context.setTransform(1, 0, 0, 1, 0, 0)
      context.clearRect(0, 0, canvas.width, canvas.height)
      // One optional viewport cache is capped at 64 MiB of backing pixels.
      // Larger surfaces keep the complete command path and identical content.
      const retained = canvas.width * canvas.height * 4 <= 64 * 1024 * 1024 ? scene.retainedBackground : undefined
      if (retained) {
        if (!backgroundCanvas) {
          backgroundCanvas = canvas.ownerDocument.createElement('canvas')
          backgroundDriver = createCanvas2DDriver(backgroundCanvas)
          backgroundDriver.resize(canvas.width / scaleX, canvas.height / scaleY, backingRatio)
        }
        if (backgroundOwner !== retained || backgroundColor !== scene.background) {
          backgroundDriver!.render({ ...scene, retainedBackground: undefined, commands: retained.commands })
          backgroundOwner = retained; backgroundColor = scene.background
        }
        context.setTransform(1, 0, 0, 1, 0, 0)
        context.drawImage(backgroundCanvas, 0, 0, canvas.width, canvas.height)
        context.setTransform(scaleX, 0, 0, scaleY, 0, 0)
      } else {
        backgroundDriver?.dispose(); backgroundDriver = undefined; backgroundCanvas = undefined
        backgroundOwner = undefined
        context.setTransform(scaleX, 0, 0, scaleY, 0, 0)
        context.fillStyle = scene.background ?? '#ffffff'
        context.fillRect(0, 0, scene.width, scene.height)
      }
      const start = retained?.commands.length ?? 0
      for (let index = start; index < scene.commands.length; index++) {
        const command = scene.commands[index]!
        if (command.kind === 'rect' || command.kind === 'line') {
          const dashes = dashedStrokeLines(command)
          if (dashes) {
            context.save()
            if (command.clip) clipRect(command.clip)
            if (command.matrix) { const m = command.matrix; context.transform(m.a, m.b, m.c, m.d, m.e, m.f) }
            if (command.localClip) clipRect(command.localClip)
            if (command.kind === 'rect') paintRect(command)
            for (const line of dashes) {
              const width = effectiveWidth(line.width!, line.physicalPixelWidth)
              const pixels = pixelAlignedStrokeRects(line, scaleX, scaleY, backingRatio)
              context.fillStyle = line.color
              if (pixels) for (const rect of pixels) context.fillRect(rect.x, rect.y, rect.width, rect.height)
              else {
                context.strokeStyle = line.color; context.lineWidth = width; context.lineCap = line.lineCap ?? 'butt'
                if (line.x1 === line.x2 && line.y1 === line.y2 && line.lineCap === 'round') {
                  context.beginPath(); context.arc(line.x1, line.y1, width / 2, 0, Math.PI * 2); context.fill()
                } else if (line.x1 === line.x2 && line.y1 === line.y2 && line.lineCap === 'square') {
                  context.fillRect(line.x1 - width / 2, line.y1 - width / 2, width, width)
                } else { context.beginPath(); context.moveTo(line.x1, line.y1); context.lineTo(line.x2, line.y2); context.stroke() }
              }
            }
            context.restore(); continue
          }
        }
        if (command.kind === 'rect' || command.kind === 'line') {
          const strokes = pixelAlignedStrokeRects(command, scaleX, scaleY, backingRatio)
          if (strokes) {
            if (command.kind === 'rect') {
              context.save()
              if (command.clip) clipRect(command.clip)
              paintRect(command)
              context.restore()
            }
            context.fillStyle = command.kind === 'line' ? command.color : command.stroke!
            for (const rect of strokes) context.fillRect(rect.x, rect.y, rect.width, rect.height)
            continue
          }
        }
        context.save()
        if (command.clip) clipRect(command.clip)
        if (command.matrix) { const m = command.matrix; context.transform(m.a, m.b, m.c, m.d, m.e, m.f) }
        if (command.localClip) clipRect(command.localClip)
        switch (command.kind) {
          case 'rect': {
            const width = effectiveWidth(command.strokeWidth ?? 1, command.physicalPixelWidth)
            paintRect(command)
            // Canvas silently ignores zero/invalid lineWidth, leaving the old width set.
            if (command.stroke && Number.isFinite(width) && width > 0) { context.strokeStyle = command.stroke; context.lineWidth = width; context.strokeRect(command.x, command.y, command.width, command.height) }
            break
          }
          case 'line': {
            const width = effectiveWidth(command.width ?? 1, command.physicalPixelWidth)
            if (!Number.isFinite(width) || width <= 0) break
            context.strokeStyle = command.color; context.lineWidth = width; context.lineCap = command.lineCap ?? 'butt'
            if (command.x1 === command.x2 && command.y1 === command.y2 && command.lineCap === 'round') {
              context.fillStyle = command.color; context.beginPath(); context.arc(command.x1, command.y1, width / 2, 0, Math.PI * 2); context.fill(); break
            }
            if (command.x1 === command.x2 && command.y1 === command.y2 && command.lineCap === 'square') {
              context.fillStyle = command.color; context.fillRect(command.x1 - width / 2, command.y1 - width / 2, width, width); break
            }
            context.beginPath(); context.moveTo(command.x1, command.y1); context.lineTo(command.x2, command.y2); context.stroke()
            break
          }
          case 'polygon':
            if (command.points.length < 3) break
            context.fillStyle = command.fill; context.beginPath(); context.moveTo(command.points[0]!.x, command.points[0]!.y)
            for (const point of command.points.slice(1)) context.lineTo(point.x, point.y)
            context.closePath(); context.fill(); break
          case 'text': {
            context.font = command.font; context.direction = command.direction ?? 'ltr'; context.fillStyle = command.color; context.textAlign = command.align ?? 'left'; context.textBaseline = command.baseline ?? 'alphabetic'
            if (command.maxWidth !== undefined && !command.rotation) {
              const left = command.x - (command.align === 'center' ? command.maxWidth / 2 : command.align === 'right' ? command.maxWidth : 0)
              context.beginPath(); context.rect(left, -1e7, command.maxWidth, 2e7); context.clip()
            }
            if (command.rotation) {
              context.translate(command.x, command.y)
              context.rotate(command.rotation * Math.PI / 180)
              context.fillText(command.text, 0, 0, command.maxWidth)
            } else context.fillText(command.text, command.x, command.y, command.maxWidth)
            break
          }
          case 'image': drawCanvasImage(context, command); break
        }
        context.restore()
      }
    },
    dispose() {
      fonts?.removeEventListener('loadingdone', fontsChanged)
      patternCache.clear()
      backgroundDriver?.dispose(); backgroundDriver = undefined; backgroundCanvas = undefined; backgroundOwner = undefined
      canvas.width = 1; canvas.height = 1
    },
  }
}
