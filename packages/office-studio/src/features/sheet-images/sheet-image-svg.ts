/** Inspect an SVG's real intrinsic viewport without a DOM or raster copy. */
export function inspectSheetSvgBytes(bytes: Uint8Array): { mimeType: 'image/svg+xml'; width: number; height: number } | undefined {
  let source: string
  try { source = new TextDecoder('utf-8', { fatal: true }).decode(bytes) } catch { return undefined }
  source = source.replace(/^\uFEFF/, '').trimStart()
  let offset = 0
  while (offset < source.length) {
    const rest = source.slice(offset)
    if (/^\s/.test(rest)) { offset += /^\s+/.exec(rest)![0].length; continue }
    if (rest.startsWith('<?')) { const end = source.indexOf('?>', offset + 2); if (end < 0) return undefined; offset = end + 2; continue }
    if (rest.startsWith('<!--')) { const end = source.indexOf('-->', offset + 4); if (end < 0) return undefined; offset = end + 3; continue }
    if (/^<!DOCTYPE\s/i.test(rest)) {
      let quote = '', depth = 0, end = offset + 9
      for (; end < source.length; end++) {
        const char = source[end]!
        if (quote) { if (char === quote) quote = ''; continue }
        if (char === '"' || char === "'") quote = char
        else if (char === '[') depth++
        else if (char === ']') depth--
        else if (char === '>' && depth === 0) break
      }
      if (end === source.length) return undefined
      offset = end + 1; continue
    }
    break
  }
  const root = /^<((?:[A-Za-z_][\w.-]*:)?svg)(?=\s|\/?>)/.exec(source.slice(offset))
  if (!root) return undefined
  let quote = '', end = offset + root[0].length
  for (; end < source.length; end++) {
    const char = source[end]!
    if (quote) { if (char === quote) quote = ''; continue }
    if (char === '"' || char === "'") quote = char
    else if (char === '>') break
  }
  if (end === source.length) throw new TypeError('SVG 根元素不完整。')
  const attributes = new Map<string, string>()
  const head = source.slice(offset + root[0].length, end)
  for (const match of head.matchAll(/([A-Za-z_][\w.:-]*)\s*=\s*(["'])(.*?)\2/gs)) {
    if (attributes.has(match[1]!)) throw new TypeError('SVG 根元素含重复属性。')
    attributes.set(match[1]!, match[3]!)
  }
  const prefix = root[1]!.includes(':') ? `:${root[1]!.split(':')[0]}` : ''
  if (attributes.get(`xmlns${prefix}`) !== 'http://www.w3.org/2000/svg') throw new TypeError('SVG 根命名空间无效。')
  for (const declaration of (attributes.get('style') ?? '').split(';')) {
    const match = /^\s*(width|height)\s*:\s*(.*?)\s*(?:!important)?\s*$/i.exec(declaration)
    if (match) attributes.set(match[1]!.toLowerCase(), match[2]!.replace(/\s*!important\s*$/i, ''))
  }
  const length = (value: string | undefined): number | undefined => {
    if (value === undefined || /%\s*$/.test(value) || value === 'auto') return undefined
    const match = /^\s*([+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\s*(px|pt|pc|in|cm|mm|q)?\s*$/i.exec(value)
    if (!match) throw new TypeError('SVG 固有尺寸无效。')
    const unit = (match[2] ?? 'px').toLowerCase(), scale: Record<string, number> = { px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, q: 96 / 101.6 }
    return Number(match[1]) * scale[unit]!
  }
  const view = attributes.get('viewBox')?.trim().split(/[\s,]+/).map(Number)
  if (view && (view.length !== 4 || view.some(value => !Number.isFinite(value)) || view[2]! <= 0 || view[3]! <= 0)) throw new TypeError('SVG viewBox 无效。')
  const ratio = view ? view[2]! / view[3]! : undefined
  let width = length(attributes.get('width')), height = length(attributes.get('height'))
  if (width === undefined && height !== undefined && ratio) width = height * ratio
  if (height === undefined && width !== undefined && ratio) height = width / ratio
  if (width === undefined && height === undefined && view) { width = view[2]; height = view[3] }
  width ??= 300; height ??= 150
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) throw new RangeError('SVG 固有尺寸必须为正数。')
  return { mimeType: 'image/svg+xml', width, height }
}
