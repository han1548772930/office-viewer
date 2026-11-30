import { mathjax } from '@mathjax/src/js/mathjax.js'
import { TeX } from '@mathjax/src/js/input/tex.js'
import { SVG } from '@mathjax/src/js/output/svg.js'
import { liteAdaptor } from '@mathjax/src/js/adaptors/liteAdaptor.js'
import { RegisterHTMLHandler } from '@mathjax/src/js/handlers/html.js'
import { HTMLMathItem } from '@mathjax/src/js/handlers/html/HTMLMathItem.js'
import { LiteElement } from '@mathjax/src/js/adaptors/lite/Element.js'
import type { LiteText } from '@mathjax/src/js/adaptors/lite/Text.js'
import type { LiteDocument } from '@mathjax/src/js/adaptors/lite/Document.js'
import { SerializedMmlVisitor } from '@mathjax/src/js/core/MmlTree/SerializedMmlVisitor.js'
import type TexError from '@mathjax/src/js/input/tex/TexError.js'
import { MathJaxNewcmFont } from '@mathjax/mathjax-newcm-font/js/svg.js'
import { DOCUMENT_MATHJAX_PACKAGES } from './latex-mathjax-packages'
import './latex-mathjax-fonts'
import { assertLatexFormulaSource, LatexFormulaError } from './latex-parser'
import type { DocumentMathClip, DocumentMathMatrix, DocumentMathPaint, DocumentMathVector } from './latex-mathjax-types'

const adaptor = liteAdaptor(), visitor = new SerializedMmlVisitor()
RegisterHTMLHandler(adaptor)
const font = new MathJaxNewcmFont()
// Registration modules supply every local range. Calling setup installs real
// data; no Promise/CDN loader is used by the synchronous editor layout path.
for (const range of Object.values(MathJaxNewcmFont.dynamicFiles)) {
  range.setup(font)
  if (range.failed) throw new Error(`DOC_MATH_FONT_RANGE: 数学字体范围未注册：${range.file}`)
  range.promise = Promise.resolve()
}
const output = new SVG<LiteElement, LiteText, LiteDocument>({ fontData: font, fontCache: 'none',
  mtextInheritFont: false, merrorInheritFont: false, displayOverflow: 'overflow', linebreaks: { inline: false } })
const cache = new Map<string, DocumentMathVector>()
let residentBytes = 0
export const DOCUMENT_MATH_CACHE_BYTES = 64 * 1024 * 1024
const MAX_CACHE = DOCUMENT_MATH_CACHE_BYTES, MAX_VECTOR = 4 * 1024 * 1024
const identity: DocumentMathMatrix = [1, 0, 0, 1, 0, 0]
function multiply(a: DocumentMathMatrix, b: DocumentMathMatrix): DocumentMathMatrix {
  return [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3],
    a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]]
}
function numbers(value: string): number[] {
  const values = value.trim().split(/[\s,]+/u).filter(Boolean).map(Number)
  if (values.some(value => !Number.isFinite(value))) throw new Error('DOC_MATH_VECTOR: 数学图形包含无效坐标。')
  return values
}
function transform(source: string): DocumentMathMatrix {
  let result = identity, end = 0
  for (const match of source.matchAll(/([A-Za-z]+)\s*\(([^)]*)\)/gu)) {
    if (source.slice(end, match.index).trim()) throw new Error('DOC_MATH_VECTOR: 数学图形变换无效。')
    const v = numbers(match[2]!), kind = match[1]!, angle = (v[0] ?? 0) * Math.PI / 180
    let next: DocumentMathMatrix
    if (kind === 'matrix' && v.length === 6) next = [v[0]!, v[1]!, v[2]!, v[3]!, v[4]!, v[5]!]
    else if (kind === 'translate' && v.length >= 1 && v.length <= 2) next = [1, 0, 0, 1, v[0]!, v[1] ?? 0]
    else if (kind === 'scale' && v.length >= 1 && v.length <= 2) next = [v[0]!, 0, 0, v[1] ?? v[0]!, 0, 0]
    else if (kind === 'rotate' && (v.length === 1 || v.length === 3)) {
      next = [Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0]
      if (v.length === 3) next = multiply(multiply([1, 0, 0, 1, v[1]!, v[2]!], next), [1, 0, 0, 1, -v[1]!, -v[2]!])
    } else if (kind === 'skewX' && v.length === 1) next = [1, 0, Math.tan(angle), 1, 0, 0]
    else if (kind === 'skewY' && v.length === 1) next = [1, Math.tan(angle), 0, 1, 0, 0]
    else throw new Error(`DOC_MATH_VECTOR: 不支持数学图形变换 ${kind}。`)
    result = multiply(result, next); end = match.index! + match[0].length
  }
  if (source.slice(end).trim()) throw new Error('DOC_MATH_VECTOR: 数学图形变换未闭合。')
  return result
}
interface PaintStyle { fill: string; stroke: string; strokeWidth: number; linecap: CanvasLineCap; linejoin: CanvasLineJoin }
function vector(svg: LiteElement, source: string, mathml: string): DocumentMathVector {
  const box = numbers(adaptor.getAttribute(svg, 'viewBox'))
  if (box.length !== 4 || box[2]! < 0 || box[3]! < 0) throw new Error('DOC_MATH_VECTOR: 公式视口无效。')
  const paints: DocumentMathPaint[] = [], unit = 16 / 1000
  let bytes = source.length * 2 + mathml.length * 2, nodes = 0
  const walk = (node: LiteElement, parent: DocumentMathMatrix, inherited: PaintStyle, parentClips: readonly DocumentMathClip[], viewport: readonly [number, number]): void => {
    if (++nodes > 100_000) throw new LatexFormulaError('公式向量节点超过排版预算。', 0)
    let matrix = multiply(parent, transform(adaptor.getAttribute(node, 'transform') ?? '')), clips = parentClips, childViewport = viewport
    if (node.kind === 'svg' && node !== svg) {
      const length = (name: string, fallback: number): number => {
        const raw = adaptor.getAttribute(node, name)
        return !raw ? fallback : raw.endsWith('%') ? Number.parseFloat(raw) * fallback / 100 : Number(raw)
      }
      const x = length('x', 0), y = length('y', 0), width = length('width', viewport[0]), height = length('height', viewport[1]), view = numbers(adaptor.getAttribute(node, 'viewBox') || `0 0 ${width} ${height}`)
      if (![x, y, width, height].every(Number.isFinite) || width < 0 || height < 0 || view.length !== 4 || view[2]! <= 0 || view[3]! <= 0) throw new Error('DOC_MATH_VECTOR: 公式子视口无效。')
      clips = [...parentClips, { matrix, x, y, width, height }]
      let sx = width / view[2]!, sy = height / view[3]!, dx = 0, dy = 0
      const preserve = adaptor.getAttribute(node, 'preserveAspectRatio') || 'xMidYMid meet'
      if (!preserve.startsWith('none')) {
        sx = sy = preserve.includes('slice') ? Math.max(sx, sy) : Math.min(sx, sy)
        dx = (width - view[2]! * sx) * (preserve.includes('xMax') ? 1 : preserve.includes('xMid') ? .5 : 0)
        dy = (height - view[3]! * sy) * (preserve.includes('YMax') ? 1 : preserve.includes('YMid') ? .5 : 0)
      }
      matrix = multiply(matrix, [sx, 0, 0, sy, x + dx - view[0]! * sx, y + dy - view[1]! * sy]); childViewport = [view[2]!, view[3]!]
    }
    const property = (key: string): string => adaptor.getStyle(node, key) || adaptor.getAttribute(node, key) || ''
    const style: PaintStyle = { ...inherited,
      fill: property('fill') || inherited.fill,
      stroke: property('stroke') || inherited.stroke,
      strokeWidth: property('stroke-width') ? Number(property('stroke-width')) : inherited.strokeWidth,
      linecap: property('stroke-linecap') === 'round' ? 'round' : property('stroke-linecap') === 'square' ? 'square' : inherited.linecap,
      linejoin: property('stroke-linejoin') === 'round' ? 'round' : property('stroke-linejoin') === 'bevel' ? 'bevel' : inherited.linejoin }
    if (!Number.isFinite(style.strokeWidth)) throw new Error('DOC_MATH_VECTOR: 公式描边宽度无效。')
    let path: string | undefined
    if (node.kind === 'path') path = adaptor.getAttribute(node, 'd')
    else if (node.kind === 'rect') {
      const x = Number(adaptor.getAttribute(node, 'x') || 0), y = Number(adaptor.getAttribute(node, 'y') || 0),
        width = Number(adaptor.getAttribute(node, 'width')), height = Number(adaptor.getAttribute(node, 'height'))
      if (![x, y, width, height].every(Number.isFinite)) throw new Error('DOC_MATH_VECTOR: 公式矩形坐标无效。')
      const radius = Math.min(width / 2, height / 2, Number(property('rx') || property('ry') || 0))
      if (!Number.isFinite(radius) || radius < 0) throw new Error('DOC_MATH_VECTOR: 公式矩形圆角无效。')
      path = radius ? `M${x + radius} ${y}h${width - 2 * radius}a${radius} ${radius} 0 0 1 ${radius} ${radius}v${height - 2 * radius}a${radius} ${radius} 0 0 1 ${-radius} ${radius}h${-width + 2 * radius}a${radius} ${radius} 0 0 1 ${-radius} ${-radius}v${-height + 2 * radius}a${radius} ${radius} 0 0 1 ${radius} ${-radius}Z` : `M${x} ${y}h${width}v${height}h${-width}Z`
    } else if (node.kind === 'ellipse' || node.kind === 'circle') {
      const cx = Number(property('cx') || 0), cy = Number(property('cy') || 0), rx = Number(property('rx') || property('r')), ry = Number(property('ry') || property('r'))
      if (![cx, cy, rx, ry].every(Number.isFinite) || rx < 0 || ry < 0) throw new Error('DOC_MATH_VECTOR: 公式椭圆坐标无效。')
      path = `M${cx - rx} ${cy}a${rx} ${ry} 0 1 0 ${2 * rx} 0a${rx} ${ry} 0 1 0 ${-2 * rx} 0Z`
    } else if (node.kind === 'line') {
      const x1 = Number(adaptor.getAttribute(node, 'x1') || 0), y1 = Number(adaptor.getAttribute(node, 'y1') || 0),
        x2 = Number(adaptor.getAttribute(node, 'x2') || 0), y2 = Number(adaptor.getAttribute(node, 'y2') || 0)
      if (![x1, y1, x2, y2].every(Number.isFinite)) throw new Error('DOC_MATH_VECTOR: 公式线段坐标无效。')
      path = `M${x1} ${y1}L${x2} ${y2}`; style.fill = 'none'
    } else if (node.kind === 'polygon' || node.kind === 'polyline') {
      const points = numbers(adaptor.getAttribute(node, 'points'))
      if (points.length % 2) throw new Error('DOC_MATH_VECTOR: 公式多边形坐标无效。')
      path = points.map((value, index) => index % 2 ? ` ${value}` : `${index ? 'L' : 'M'}${value}`).join('') + (node.kind === 'polygon' ? 'Z' : '')
    } else if (node.kind === 'text') {
      const text = adaptor.textContent(node), x = Number(adaptor.getAttribute(node, 'x') || 0), y = Number(adaptor.getAttribute(node, 'y') || 0)
      const size = Number.parseFloat(adaptor.getAttribute(node, 'font-size') || '884'), family = adaptor.getAttribute(node, 'font-family') || 'serif'
      if (![x, y, size].every(Number.isFinite)) throw new Error('DOC_MATH_VECTOR: 公式文本坐标无效。')
      const weight = adaptor.getAttribute(node, 'font-weight') || 'normal', italic = adaptor.getAttribute(node, 'font-style') || 'normal'
      paints.push({ kind: 'text', text, matrix: multiply(matrix, [1, 0, 0, 1, x, y]), clips, font: `${italic} ${weight} ${size}px ${family}`, fill: style.fill })
      bytes += text.length * 2 + family.length * 2 + 128
      return
    } else if (!['svg', 'g', 'a', 'title', 'desc'].includes(node.kind)) {
      // Font caching is disabled. Foreign HTML/images/use cannot silently
      // disappear from a retained formula or become an external request.
      throw new Error(`DOC_MATH_VECTOR: 数学输出元素无效：${node.kind}`)
    }
    if (path) { paints.push({ kind: 'path', path, matrix, clips, fill: style.fill, stroke: style.stroke, strokeWidth: style.strokeWidth, linecap: style.linecap, linejoin: style.linejoin }); bytes += path.length * 2 + 160 + clips.length * 80 }
    if (bytes > MAX_VECTOR) throw new LatexFormulaError('公式向量超过内存预算。', 0)
    for (const child of adaptor.childNodes(node)) if (child instanceof LiteElement) walk(child, matrix, style, clips, childViewport)
  }
  walk(svg, [unit, 0, 0, unit, 0, 0], { fill: 'currentColor', stroke: 'none', strokeWidth: 1, linecap: 'butt', linejoin: 'miter' }, [], [box[2]!, box[3]!])
  return { width: box[2]! * unit, height: box[3]! * unit, baseline: -box[1]! * unit, mathml, paints, byteLength: bytes }
}

/** Compile each source in a fresh TeX scope, so definitions do not leak across
 * documents, undo states or copied equations. Cache only immutable output. */
export function compileDocumentMath(source: string, display = false): DocumentMathVector {
  assertLatexFormulaSource(source)
  if (source.length > 65_536) throw new LatexFormulaError('公式超过单次排版文本预算。', 65_536)
  const key = `${display ? 1 : 0}\0${source}`, cached = cache.get(key)
  if (cached) { cache.delete(key); cache.set(key, cached); return cached }
  const input = new TeX<LiteElement, LiteText, LiteDocument>({ packages: ['base', ...DOCUMENT_MATHJAX_PACKAGES.filter(name => name !== 'base')], maxBuffer: 65_536,
    maxMacros: 10_000, maxTemplateSubtitutions: 10_000, tags: 'none', formatError: (jax: TeX<LiteElement, LiteText, LiteDocument>, error: TexError) => {
      const parser = jax.parseOptions.parsers[0], command = parser?.currentCS ?? ''
      const offset = parser?.string === source ? Math.max(0, Math.min(source.length, parser.i - command.length)) : 0
      throw new LatexFormulaError(error.message, offset)
    } })
  const doc = mathjax.document('', { InputJax: input, OutputJax: output }), item = new HTMLMathItem(source, input, display)
  item.start.node = adaptor.body(doc.document)
  item.setMetrics(16, font.params.x_height * 16, 100_000, 1)
  try {
    item.compile(doc)
    if (!item.root) throw new Error('DOC_MATH_COMPILE: 公式没有生成 MathML。')
    const mathml = visitor.visitTree(item.root)
    item.typeset(doc)
    if (!item.typesetRoot) throw new Error('DOC_MATH_LAYOUT: 公式没有生成向量场景。')
    const svg = adaptor.tags(item.typesetRoot, 'svg')[0]
    if (!svg) throw new Error('DOC_MATH_LAYOUT: 公式没有生成 SVG 视口。')
    const result = vector(svg, source, mathml), size = result.byteLength + key.length * 2
    while (residentBytes + size > MAX_CACHE && cache.size) {
      const [oldKey, previous] = cache.entries().next().value!; residentBytes -= previous.byteLength + oldKey.length * 2; cache.delete(oldKey)
    }
    if (size <= MAX_CACHE) { cache.set(key, result); residentBytes += size }
    return result
  } catch (error) {
    if (error instanceof LatexFormulaError) throw error
    throw new LatexFormulaError(error instanceof Error ? error.message : String(error), 0)
  } finally { item.clear(); doc.clear() }
}

export function cachedDocumentMath(source: string, display = false): DocumentMathVector | undefined {
  const key = `${display ? 1 : 0}\0${source}`, cached = cache.get(key)
  if (cached) { cache.delete(key); cache.set(key, cached) }
  return cached
}

/** Worker results pass a versioned structural boundary before use. */
export function retainDocumentMath(source: string, display: boolean, vector: DocumentMathVector): void {
  if (!vector || ![vector.width, vector.height, vector.baseline, vector.byteLength].every(Number.isFinite) || vector.width < 0 || vector.height <= 0
    || typeof vector.mathml !== 'string' || !Array.isArray(vector.paints) || vector.paints.length > 100_000 || vector.byteLength < 0 || vector.byteLength > MAX_VECTOR) {
    throw new Error('DOC_MATH_PROTOCOL: 数学布局结果无效。')
  }
  let measured = source.length * 2 + vector.mathml.length * 2
  for (const paint of vector.paints) {
    if (!paint || !Array.isArray(paint.matrix) || paint.matrix.length !== 6 || !paint.matrix.every(Number.isFinite) || !Array.isArray(paint.clips)
      || paint.clips.length > 64 || typeof paint.fill !== 'string') throw new Error('DOC_MATH_PROTOCOL: 数学绘制数据无效。')
    for (const clip of paint.clips) if (!Array.isArray(clip.matrix) || clip.matrix.length !== 6 || !clip.matrix.every(Number.isFinite)
      || ![clip.x, clip.y, clip.width, clip.height].every(Number.isFinite) || clip.width < 0 || clip.height < 0) throw new Error('DOC_MATH_PROTOCOL: 数学裁剪数据无效。')
    if (paint.kind === 'path') {
      if (typeof paint.path !== 'string' || typeof paint.stroke !== 'string' || !Number.isFinite(paint.strokeWidth)
        || !['butt', 'round', 'square'].includes(paint.linecap) || !['miter', 'round', 'bevel'].includes(paint.linejoin)) throw new Error('DOC_MATH_PROTOCOL: 数学轮廓数据无效。')
      measured += paint.path.length * 2 + 160 + paint.clips.length * 80
    } else if (paint.kind === 'text') {
      if (typeof paint.text !== 'string' || typeof paint.font !== 'string') throw new Error('DOC_MATH_PROTOCOL: 数学文本数据无效。')
      measured += paint.text.length * 2 + paint.font.length * 2 + 128 + paint.clips.length * 80
    } else throw new Error('DOC_MATH_PROTOCOL: 未知数学绘制数据。')
  }
  if (measured > MAX_VECTOR) throw new Error('DOC_MATH_MEMORY_LIMIT: 数学布局结果超过预算。')
  const key = `${display ? 1 : 0}\0${source}`, previous = cache.get(key)
  if (previous) { residentBytes -= previous.byteLength + key.length * 2; cache.delete(key) }
  const entry = { ...vector, byteLength: Math.max(vector.byteLength, measured) }, bytes = entry.byteLength + key.length * 2
  while (residentBytes + bytes > MAX_CACHE && cache.size) {
    const [oldKey, old] = cache.entries().next().value!; residentBytes -= old.byteLength + oldKey.length * 2; cache.delete(oldKey)
  }
  cache.set(key, entry); residentBytes += bytes
}
