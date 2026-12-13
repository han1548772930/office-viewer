/// <reference types="@webgpu/types" />
import type { LineCommand, ReadonlyRenderScene, RenderDriver, RenderRect, RetainedSceneBackground, TextCommand } from './contracts'
import { intersectRect, parseColor, pixelAlignedStrokeRects } from './geometry'
import { SHEET_PATTERN_TILE_SIZE, sheetPatternTile } from './pattern-tile.ts'
import type { SheetCellPattern } from '../domain/sheet-cell-pattern-fill.ts'
import { dashedStrokeLines } from './dashed-stroke'
import { imageCommandGeometry } from './image-geometry.ts'
import { multiplyDrawingAffine, type DrawingAffineMatrix } from '../domain/drawing-affine.ts'
import { clipRenderTexturePolygon, renderLocalClipPolygon, renderLocalViewportBounds, renderProjectedVertices,
  type RenderPoint } from './affine-command-geometry.ts'
import { loadNativeWebGpuVertices, WebGpuFrameVertices, WebGpuVertexStorage } from './webgpu-vertices.ts'

interface TextureEntry { texture: GPUTexture; bindGroup: GPUBindGroup; used: number; bytes: number }
interface TextMetricsEntry { advance: number; left: number; top: number; right: number; bottom: number }
interface Batch { texture: TextureEntry; clip: RenderRect; start: number; count: number }
const RECT_UV = [[0, 0], [1, 0], [1, 1], [0, 1]]
const TRIANGLE_UV = [[0, 0], [0, 0], [0, 0]]
const SHADER = `
struct VertexOut { @builtin(position) position: vec4f, @location(0) uv: vec2f, @location(1) color: vec4f }
@vertex fn vs(@location(0) position: vec2f, @location(1) uv: vec2f, @location(2) color: vec4f) -> VertexOut {
  var out: VertexOut; out.position = vec4f(position, 0.0, 1.0); out.uv = uv; out.color = color; return out;
}
@group(0) @binding(0) var image: texture_2d<f32>;
@group(0) @binding(1) var imageSampler: sampler;
// Texture samples and the retained attachment are both premultiplied.
@fragment fn fs(input: VertexOut) -> @location(0) vec4f {
  let tint = vec4f(input.color.rgb * input.color.a, input.color.a);
  return textureSample(image, imageSampler, input.uv) * tint;
}
`

/** Text runs are shaped by the browser once, cached as small textures, and composited by GPU. */
export async function createWebGPUDriver(canvas: HTMLCanvasElement, onLost: (reason: string) => void): Promise<RenderDriver> {
  if (!navigator.gpu) throw new Error('浏览器未提供 WebGPU')
  const adapter = await navigator.gpu.requestAdapter({ powerPreference: 'low-power' })
  if (!adapter) throw new Error('没有可用的 WebGPU 适配器')
  const device = await adapter.requestDevice()
  let context: GPUCanvasContext | null = null
  try {
    context = canvas.getContext('webgpu')
    if (!context) throw new Error('无法创建 WebGPU Canvas 上下文')
    return await initializeWebGPUDriver(canvas, context, device, onLost)
  } catch (error) {
    try { context?.unconfigure() } finally { device.destroy() }
    throw error
  }
}

async function initializeWebGPUDriver(canvas: HTMLCanvasElement, context: GPUCanvasContext,
  device: GPUDevice, onLost: (reason: string) => void): Promise<RenderDriver> {
  const canvasContext = context
  const format = navigator.gpu.getPreferredCanvasFormat()
  const module = device.createShaderModule({ label: 'office-scene-shader', code: SHADER })
  const pipeline = await device.createRenderPipelineAsync({
    label: 'office-scene-pipeline', layout: 'auto',
    vertex: { module, entryPoint: 'vs', buffers: [{ arrayStride: 32, attributes: [{ shaderLocation: 0, offset: 0, format: 'float32x2' }, { shaderLocation: 1, offset: 8, format: 'float32x2' }, { shaderLocation: 2, offset: 16, format: 'float32x4' }] }] },
    fragment: { module, entryPoint: 'fs', targets: [{ format, blend: { color: { srcFactor: 'one', dstFactor: 'one-minus-src-alpha', operation: 'add' }, alpha: { srcFactor: 'one', dstFactor: 'one-minus-src-alpha', operation: 'add' } } }] },
    primitive: { topology: 'triangle-list' },
  })
  const sampler = device.createSampler({ magFilter: 'linear', minFilter: 'linear' })
  const repeatSampler = device.createSampler({ addressModeU: 'repeat', addressModeV: 'repeat' })
  const patternCache = new Map<SheetCellPattern, TextureEntry>()
  let width = 1, height = 1, scaleX = 1, scaleY = 1, strokeRatio = 1, frame = 0, disposed = false
  let buffer: GPUBuffer | undefined, bufferSize = 0
  let nativeVertices: Awaited<ReturnType<typeof loadNativeWebGpuVertices>>
  const vertexStorage = new WebGpuVertexStorage()
  const textCache = new Map<string, TextureEntry>()
  const textMetrics = new Map<string, TextMetricsEntry>()
  const imageCache = new Map<CanvasImageSource, TextureEntry>()
  const imageVersions = new Map<CanvasImageSource, number>()
  // An earlier batch may still refer to a previous version of the same source.
  const retired = new Set<GPUTexture>()
  let backgroundOwner: RetainedSceneBackground | undefined, backgroundColor: string | undefined
  let backgroundTexture: TextureEntry | undefined, backgroundView: GPUTextureView | undefined, renderTarget: GPUTextureView | undefined
  const releaseBackground = () => {
    backgroundTexture?.texture.destroy()
    backgroundTexture = undefined; backgroundView = undefined; backgroundOwner = undefined
  }
  const scratch = document.createElement('canvas')
  const measure = scratch.getContext('2d')!
  measure.textAlign = 'left'
  const makeEntry = (texture: GPUTexture, pixelWidth: number, pixelHeight: number, textureSampler = sampler): TextureEntry => ({ texture, used: frame, bytes: pixelWidth * pixelHeight * 4, bindGroup: device.createBindGroup({ layout: pipeline.getBindGroupLayout(0), entries: [{ binding: 0, resource: texture.createView() }, { binding: 1, resource: textureSampler }] }) })
  const patternTexture = (name: SheetCellPattern): TextureEntry => {
    const existing = patternCache.get(name)
    if (existing) return existing
    const size = SHEET_PATTERN_TILE_SIZE, mask = sheetPatternTile(name)
    const rgba = new Uint8Array(mask.length * 4)
    for (let index = 0; index < mask.length; index++) rgba.fill(mask[index]!, index * 4, index * 4 + 4)
    const texture = device.createTexture({ label: 'office-cell-pattern', size: [size, size], format: 'rgba8unorm',
      usage: GPUTextureUsage.TEXTURE_BINDING | GPUTextureUsage.COPY_DST })
    device.queue.writeTexture({ texture }, rgba, { bytesPerRow: size * 4 }, [size, size])
    const entry = makeEntry(texture, size, size, repeatSampler)
    patternCache.set(name, entry)
    return entry
  }
  const textureFromCanvas = (source: HTMLCanvasElement): TextureEntry => {
    const texture = device.createTexture({ label: 'office-raster-texture', size: [source.width, source.height], format: 'rgba8unorm', usage: GPUTextureUsage.TEXTURE_BINDING | GPUTextureUsage.COPY_DST | GPUTextureUsage.RENDER_ATTACHMENT })
    try {
      device.queue.copyExternalImageToTexture({ source }, { texture, premultipliedAlpha: true }, [source.width, source.height])
      return makeEntry(texture, source.width, source.height)
    } catch (error) { texture.destroy(); throw error }
  }
  const whiteTexture = device.createTexture({ size: [1, 1], format: 'rgba8unorm', usage: GPUTextureUsage.TEXTURE_BINDING | GPUTextureUsage.COPY_DST })
  device.queue.writeTexture({ texture: whiteTexture }, new Uint8Array([255, 255, 255, 255]), { bytesPerRow: 4 }, [1, 1])
  const white = makeEntry(whiteTexture, 1, 1)
  const clearTextTiles = () => { textCache.forEach(entry => entry.texture.destroy()); textCache.clear() }
  const measureText = (command: TextCommand): TextMetricsEntry => {
    const key = `${command.direction ?? 'ltr'}\u0000${command.baseline ?? 'alphabetic'}\u0000${command.font}\u0000${command.text}`
    const cached = textMetrics.get(key)
    if (cached) return cached
    measure.font = command.font
    measure.direction = command.direction ?? 'ltr'
    measure.textBaseline = command.baseline ?? 'alphabetic'
    const metrics = measure.measureText(command.text)
    const entry = { advance: metrics.width, left: Math.floor(-metrics.actualBoundingBoxLeft) - 2, top: Math.floor(-metrics.actualBoundingBoxAscent) - 2, right: Math.ceil(metrics.actualBoundingBoxRight) + 2, bottom: Math.ceil(metrics.actualBoundingBoxDescent) + 2 }
    if (textMetrics.size >= 4096) textMetrics.delete(textMetrics.keys().next().value!)
    textMetrics.set(key, entry); return entry
  }
  const getTextTile = (command: TextCommand, x: number, y: number, width: number, height: number, phaseX: number): TextureEntry => {
    const key = `${command.direction ?? 'ltr'}\u0000${command.font}\u0000${command.color}\u0000${command.baseline ?? 'alphabetic'}\u0000${command.maxWidth ?? ''}\u0000${x},${y},${width},${height},${phaseX}\u0000${command.text}`
    const cached = textCache.get(key)
    if (cached) { cached.used = frame; return cached }
    const raster = document.createElement('canvas')
    raster.width = width
    raster.height = height
    const rasterContext = raster.getContext('2d')!
    rasterContext.setTransform(scaleX, 0, 0, scaleY, phaseX - x, -y)
    rasterContext.font = command.font
    rasterContext.direction = command.direction ?? 'ltr'
    rasterContext.fillStyle = command.color
    rasterContext.textAlign = 'left'
    rasterContext.textBaseline = command.baseline ?? 'alphabetic'
    rasterContext.fillText(command.text, 0, 0, command.maxWidth)
    const entry = textureFromCanvas(raster); textCache.set(key, entry); return entry
  }
  const getImage = (source: CanvasImageSource, sourceVersion = 0): TextureEntry => {
    const cached = imageCache.get(source)
    if (cached && imageVersions.get(source) === sourceVersion) { cached.used = frame; return cached }
    if (cached) {
      if (cached.used === frame) retired.add(cached.texture)
      else cached.texture.destroy()
      imageCache.delete(source)
      imageVersions.delete(source)
    }
    const raster = document.createElement('canvas')
    const sourceWidth = 'naturalWidth' in source ? source.naturalWidth : 'videoWidth' in source ? source.videoWidth : 'width' in source ? Number(source.width) : 'displayWidth' in source ? source.displayWidth : 1
    const sourceHeight = 'naturalHeight' in source ? source.naturalHeight : 'videoHeight' in source ? source.videoHeight : 'height' in source ? Number(source.height) : 'displayHeight' in source ? source.displayHeight : 1
    raster.width = Math.min(device.limits.maxTextureDimension2D, Math.max(1, sourceWidth)); raster.height = Math.min(device.limits.maxTextureDimension2D, Math.max(1, sourceHeight))
    raster.getContext('2d')!.drawImage(source, 0, 0, raster.width, raster.height)
    const entry = textureFromCanvas(raster); imageCache.set(source, entry); imageVersions.set(source, sourceVersion); return entry
  }
  const fontsChanged = () => { backgroundOwner = undefined; clearTextTiles(); textMetrics.clear() }
  void device.lost.then(info => { if (!disposed) onLost(`WebGPU 设备丢失：${info.message || info.reason}`) })
  const uncaptured = (event: GPUUncapturedErrorEvent) => { if (!disposed) onLost(`WebGPU 绘制失败：${event.error.message}`) }
  device.addEventListener('uncapturederror', uncaptured)
  document.fonts?.addEventListener('loadingdone', fontsChanged)
  void loadNativeWebGpuVertices().then(vertices => {
    if (disposed) vertices?.buffer.free()
    else { if (vertices) vertexStorage.release(); nativeVertices = vertices }
  }).catch(error => { if (!disposed) onLost(`WebGPU WASM 初始化失败：${String(error)}`) })


  const driver: RenderDriver = {
    backend: 'webgpu',
    resize(cssWidth, cssHeight, pixelRatio) {
      releaseBackground()
      const requestedWidth = Math.max(1, Math.round(cssWidth * pixelRatio))
      const requestedHeight = Math.max(1, Math.round(cssHeight * pixelRatio))
      const backingWidth = Math.min(device.limits.maxTextureDimension2D, requestedWidth)
      const backingHeight = Math.min(device.limits.maxTextureDimension2D, requestedHeight)
      const nextScaleX = cssWidth > 0 ? backingWidth / cssWidth : 1
      const nextScaleY = cssHeight > 0 ? backingHeight / cssHeight : 1
      if (scaleX !== nextScaleX || scaleY !== nextScaleY) clearTextTiles()
      width = cssWidth; height = cssHeight; scaleX = nextScaleX; scaleY = nextScaleY
      strokeRatio = backingWidth < requestedWidth || backingHeight < requestedHeight ? Math.min(pixelRatio, scaleX, scaleY) : pixelRatio
      canvas.width = backingWidth; canvas.height = backingHeight
      context.configure({ device, format, alphaMode: 'premultiplied' })
    },
    // Surface recovery releases the GPU/WASM owners and redraws with Canvas2D.
    // Do not retry a failed allocation by rebuilding a second complete frame.
    render(scene) {
      try { renderFrame(scene) }
      finally {
        for (const texture of retired) texture.destroy()
        retired.clear()
      }
    },
    dispose() {
      if (disposed) return
      disposed = true
      device.removeEventListener?.('uncapturederror', uncaptured)
      document.fonts?.removeEventListener('loadingdone', fontsChanged)
      releaseBackground()
      fontsChanged()
      for (const entry of imageCache.values()) entry.texture.destroy()
      imageCache.clear()
      imageVersions.clear()
      for (const entry of patternCache.values()) entry.texture.destroy()
      patternCache.clear()
      whiteTexture.destroy()
      nativeVertices?.buffer.free(); nativeVertices = undefined
      vertexStorage.release()
      buffer?.destroy()
      try { context.unconfigure() } finally { device.destroy() }
    },
  }

  function renderFrame(scene: ReadonlyRenderScene) {
      if (disposed || !width || !height) return
      // Retention is optional; never allocate an unbounded extra viewport texture.
      const retained = canvas.width * canvas.height * 4 <= 64 * 1024 * 1024 ? scene.retainedBackground : undefined
      if (retained && (backgroundOwner !== retained || backgroundColor !== scene.background)) {
        if (!backgroundTexture) {
          const texture = device.createTexture({ label: 'office-retained-cells', size: [canvas.width, canvas.height], format,
            usage: GPUTextureUsage.TEXTURE_BINDING | GPUTextureUsage.RENDER_ATTACHMENT })
          try {
            backgroundView = texture.createView()
            backgroundTexture = makeEntry(texture, canvas.width, canvas.height)
          } catch (error) { texture.destroy(); backgroundView = undefined; throw error }
        }
        try {
          renderTarget = backgroundView
          renderFrame({ ...scene, retainedBackground: undefined, commands: retained.commands })
          backgroundOwner = retained; backgroundColor = scene.background
        } catch (error) { releaseBackground(); throw error }
        finally { renderTarget = undefined }
      }
      if (!retained && !renderTarget) releaseBackground()
      frame += 1
      const vertices = new WebGpuFrameVertices(width, height, nativeVertices, vertexStorage), batches: Batch[] = []
      const viewport: RenderRect = { x: 0, y: 0, width, height }
      let commandMatrix: DrawingAffineMatrix | undefined, localClip: RenderPoint[] | undefined
      const appendBatch = (texture: TextureEntry, clip: RenderRect, start: number, count: number) => {
        if (!count) return
        const previous = batches[batches.length - 1]
        if (previous && previous.texture === texture && previous.clip.x === clip.x && previous.clip.y === clip.y
          && previous.clip.width === clip.width && previous.clip.height === clip.height) previous.count += count
        else batches.push({ texture, clip, start, count })
      }
      const affinePolygon = (points: number[], uv: readonly (readonly number[])[], color: string, texture: TextureEntry, clip: RenderRect, opacity: number) => {
        const projected = renderProjectedVertices(points, uv, commandMatrix), polygon = localClip ? clipRenderTexturePolygon(projected, localClip) : projected
        if (polygon.length < 3) return
        const rgba = parseColor(color); rgba[3] *= opacity
        const start = vertices.count, first = polygon[0]!
        for (let index = 1; index < polygon.length - 1; index++) {
          const second = polygon[index]!, third = polygon[index + 1]!
          vertices.append([first.x, first.y, second.x, second.y, third.x, third.y],
            [[first.u, first.v], [second.u, second.v], [third.u, third.v]], rgba)
        }
        appendBatch(texture, clip, start, vertices.count - start)
      }
      const quad = (points: number[], color: string, texture: TextureEntry, clip: RenderRect, opacity = 1, uv = RECT_UV) => {
        if (clip.width <= 0 || clip.height <= 0) return
        if (commandMatrix || localClip) { affinePolygon(points, uv, color, texture, clip, opacity); return }
        const rgba = parseColor(color); rgba[3] *= opacity
        const start = vertices.count
        vertices.append(points, uv, rgba)
        appendBatch(texture, clip, start, 6)
      }
      const triangle = (points: number[], color: string, clip: RenderRect) => {
        if (clip.width <= 0 || clip.height <= 0) return
        if (commandMatrix || localClip) { affinePolygon(points, TRIANGLE_UV, color, white, clip, 1); return }
        const rgba = parseColor(color)
        const start = vertices.count
        vertices.append(points, TRIANGLE_UV, rgba)
        appendBatch(white, clip, start, 3)
      }
      const rect = (r: RenderRect, fill: string, clip: RenderRect, texture = white, opacity = 1) => quad([r.x, r.y, r.x + r.width, r.y, r.x + r.width, r.y + r.height, r.x, r.y + r.height], fill, texture, clip, opacity)
      const strokeLine = (line: LineCommand, clip: RenderRect) => {
        const pixels = pixelAlignedStrokeRects(line, scaleX, scaleY, strokeRatio)
        if (pixels) { for (const pixel of pixels) rect(pixel, line.color, clip); return }
        const size = line.physicalPixelWidth ? (line.width ?? 1) / Math.max(scaleX, scaleY) : line.width ?? 1
        if (!Number.isFinite(size) || size <= 0) return
        const dx = line.x2 - line.x1, dy = line.y2 - line.y1, length = Math.hypot(dx, dy), radius = size / 2
        const arc = (x: number, y: number, from: number, span: number) => {
          const steps = span === Math.PI * 2 ? 32 : 16
          for (let step = 0; step < steps; step++) {
            const first = from + span * step / steps, last = from + span * (step + 1) / steps
            triangle([x, y, x + Math.cos(first) * radius, y + Math.sin(first) * radius,
              x + Math.cos(last) * radius, y + Math.sin(last) * radius], line.color, clip)
          }
        }
        if (!length) {
          if (line.lineCap === 'round') arc(line.x1, line.y1, 0, Math.PI * 2)
          else if (line.lineCap === 'square') rect({ x: line.x1 - radius, y: line.y1 - radius, width: size, height: size }, line.color, clip)
          return
        }
        const ox = -dy / length * radius, oy = dx / length * radius, extension = line.lineCap === 'square' ? radius / length : 0,
          firstX = line.x1 - dx * extension, firstY = line.y1 - dy * extension, lastX = line.x2 + dx * extension, lastY = line.y2 + dy * extension
        quad([firstX + ox, firstY + oy, lastX + ox, lastY + oy, lastX - ox, lastY - oy, firstX - ox, firstY - oy], line.color, white, clip)
        if (line.lineCap === 'round') {
          const angle = Math.atan2(dy, dx)
          arc(line.x1, line.y1, angle + Math.PI / 2, Math.PI); arc(line.x2, line.y2, angle - Math.PI / 2, Math.PI)
        }
      }
      if (retained && backgroundTexture) rect(viewport, '#ffffff', viewport, backgroundTexture)
      const start = retained?.commands.length ?? 0
      for (let index = start; index < scene.commands.length; index++) {
        const command = scene.commands[index]!
        commandMatrix = command.kind === 'image' ? undefined : command.matrix
        localClip = renderLocalClipPolygon(command)
        if (localClip && !localClip.length) continue
        let clip = intersectRect(viewport, command.clip ?? viewport)
        if (clip.width <= 0 || clip.height <= 0) continue
        switch (command.kind) {
          case 'rect': {
            if (command.fill !== 'transparent') rect(command, command.fill, clip)
            if (command.pattern && Number.isFinite(command.pattern.unit) && command.pattern.unit > 0) {
              const { x, y, width, height } = command, tile = SHEET_PATTERN_TILE_SIZE * command.pattern.unit
              const u = width / tile, v = height / tile
              quad([x, y, x + width, y, x + width, y + height, x, y + height], command.pattern.color,
                patternTexture(command.pattern.name), clip, 1, [[0, 0], [u, 0], [u, v], [0, v]])
            }
            if (command.stroke) {
              const dashes = dashedStrokeLines(command)
              if (dashes) { for (const line of dashes) strokeLine(line, clip); break }
              const strokes = pixelAlignedStrokeRects(command, scaleX, scaleY, strokeRatio)
              if (strokes) { for (const side of strokes) rect(side, command.stroke, clip); break }
              const s = command.physicalPixelWidth ? (command.strokeWidth ?? 1) / Math.max(scaleX, scaleY) : command.strokeWidth ?? 1, half = s / 2
              if (!Number.isFinite(s) || s <= 0) break
              for (const side of [{ x: command.x - half, y: command.y - half, width: command.width + s, height: s }, { x: command.x - half, y: command.y + command.height - half, width: command.width + s, height: s }, { x: command.x - half, y: command.y + half, width: s, height: command.height - s }, { x: command.x + command.width - half, y: command.y + half, width: s, height: command.height - s }]) rect(side, command.stroke, clip)
            }
            break
          }
          case 'line': {
            const dashes = dashedStrokeLines(command)
            if (dashes) { for (const line of dashes) strokeLine(line, clip); break }
            strokeLine(command, clip)
            break
          }
          case 'polygon': {
            if (command.points.length < 3) break
            const origin = command.points[0]!
            for (let index = 1; index < command.points.length - 1; index += 1) {
              const second = command.points[index]!, third = command.points[index + 1]!
              triangle([origin.x, origin.y, second.x, second.y, third.x, third.y], command.fill, clip)
            }
            break
          }
          case 'text': {
            if (!command.text) break
            const metrics = measureText(command)
            const textWidth = command.maxWidth === undefined ? metrics.advance : Math.min(metrics.advance, command.maxWidth)
            const left = command.x - (command.align === 'center' ? textWidth / 2 : command.align === 'right' ? textWidth : 0)
            if (command.maxWidth !== undefined && !command.rotation && !command.matrix) {
              const x = command.x - (command.align === 'center' ? command.maxWidth / 2 : command.align === 'right' ? command.maxWidth : 0)
              clip = intersectRect(clip, { x, y: 0, width: command.maxWidth, height })
            }
            if (clip.width <= 0 || clip.height <= 0) break
            // Keep texture edges on device pixels so the GPU doesn't filter already
            // antialiased text. Quarter-pixel horizontal offsets preserve glyph spacing and cache reuse.
            const subpixelX = Math.round(left * scaleX * 4) / 4
            const originX = Math.floor(subpixelX), originY = Math.round(command.y * scaleY)
            const phaseX = subpixelX - originX
            const radians = (command.rotation ?? 0) * Math.PI / 180
            const cosine = Math.cos(radians), sine = Math.sin(radians)
            const rotation = { a: cosine, b: sine, c: -sine, d: cosine,
              e: command.x - command.x * cosine + command.y * sine, f: command.y - command.x * sine - command.y * cosine },
              transform = command.matrix ? multiplyDrawingAffine(command.matrix, rotation) : command.rotation ? rotation : undefined,
              tileClip = transform ? renderLocalViewportBounds(clip, transform) : clip
            const rotate = (x: number, y: number): [number, number] => [
              command.x + (x - command.x) * cosine - (y - command.y) * sine,
              command.y + (x - command.x) * sine + (y - command.y) * cosine,
            ]
            const fitScale = metrics.advance > 0 ? textWidth / metrics.advance : 1
            const inkLeft = Math.floor(metrics.left * fitScale * scaleX + phaseX), inkRight = Math.ceil(metrics.right * fitScale * scaleX + phaseX)
            const inkTop = Math.floor(metrics.top * scaleY), inkBottom = Math.ceil(metrics.bottom * scaleY)
            const tileSize = Math.min(2048, device.limits.maxTextureDimension2D)
            const firstX = Math.max(0, Math.floor((Math.floor(tileClip.x * scaleX) - originX - inkLeft) / tileSize))
            const lastX = Math.ceil((Math.min(inkRight, Math.ceil((tileClip.x + tileClip.width) * scaleX) - originX) - inkLeft) / tileSize)
            const firstY = Math.max(0, Math.floor((Math.floor(tileClip.y * scaleY) - originY - inkTop) / tileSize))
            const lastY = Math.ceil((Math.min(inkBottom, Math.ceil((tileClip.y + tileClip.height) * scaleY) - originY) - inkTop) / tileSize)
            for (let ty = firstY; ty < lastY; ty += 1) for (let tx = firstX; tx < lastX; tx += 1) {
              const x = inkLeft + tx * tileSize, y = inkTop + ty * tileSize
              const tileWidth = Math.min(tileSize, inkRight - x), tileHeight = Math.min(tileSize, inkBottom - y)
              const texture = getTextTile(command, x, y, tileWidth, tileHeight, phaseX)
              const tileLeft = (originX + x) / scaleX, tileTop = (originY + y) / scaleY
              const tileRight = tileLeft + tileWidth / scaleX, tileBottom = tileTop + tileHeight / scaleY
              const points = [
                ...rotate(tileLeft, tileTop), ...rotate(tileRight, tileTop),
                ...rotate(tileRight, tileBottom), ...rotate(tileLeft, tileBottom),
              ]
              quad(points, '#ffffff', texture, clip)
            }
            break
          }
          case 'image': {
            const geometry = imageCommandGeometry(command)
            if (geometry) quad(geometry.points, '#ffffff', getImage(command.source, command.sourceVersion), clip, command.opacity ?? 1, geometry.uv)
            break
          }
        }
      }
      const byteLength = vertices.byteLength
      if (byteLength > bufferSize) { buffer?.destroy(); bufferSize = Math.max(4096, 2 ** Math.ceil(Math.log2(byteLength))); buffer = device.createBuffer({ size: bufferSize, usage: GPUBufferUsage.VERTEX | GPUBufferUsage.COPY_DST }) }
      if (byteLength) vertices.upload(device.queue, buffer!)
      const encoder = device.createCommandEncoder({ label: 'office-scene-frame' })
      // The retained pass already includes the scene background.
      const bg = parseColor(retained ? 'transparent' : scene.background ?? '#ffffff')
      const pass = encoder.beginRenderPass({ colorAttachments: [{ view: renderTarget ?? canvasContext.getCurrentTexture().createView(),
        clearValue: { r: bg[0] * bg[3], g: bg[1] * bg[3], b: bg[2] * bg[3], a: bg[3] }, loadOp: 'clear', storeOp: 'store' }] })
      if (byteLength) {
        pass.setPipeline(pipeline); pass.setVertexBuffer(0, buffer!)
        for (const batch of batches) {
          const x = Math.max(0, Math.floor(batch.clip.x * scaleX)), y = Math.max(0, Math.floor(batch.clip.y * scaleY))
          const right = Math.min(canvas.width, Math.ceil((batch.clip.x + batch.clip.width) * scaleX)), bottom = Math.min(canvas.height, Math.ceil((batch.clip.y + batch.clip.height) * scaleY))
          if (right <= x || bottom <= y) continue
          pass.setScissorRect(x, y, right - x, bottom - y); pass.setBindGroup(0, batch.texture.bindGroup); pass.draw(batch.count, 1, batch.start)
        }
      }
      pass.end(); device.queue.submit([encoder.finish()])
      const evict = <K>(cache: Map<K, TextureEntry>, onEvict?: (key: K) => void) => {
        let bytes = [...cache.values()].reduce((total, entry) => total + entry.bytes, 0)
        for (const [key, entry] of cache.entries()) if (entry.used < frame - 120 || cache.size > 1024 || bytes > 64 * 1024 * 1024) { entry.texture.destroy(); cache.delete(key); onEvict?.(key); bytes -= entry.bytes }
      }
      evict(textCache); evict(imageCache, source => imageVersions.delete(source))
  }
  return driver
}
