import type { SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'
import { DRAWINGML_DEFAULT_SCHEME, resolveDrawingmlColor } from './drawingml-color-program.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'
import { sheetSmartArtStableId } from './sheet-smart-art-id.ts'

const DRAWING_NS = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main'])
const XML_NS = 'http://www.w3.org/XML/1998/namespace'
const MAX_THEME_BYTES = 16 * 1024 * 1024
const themeCache = new Map<string, { source: string; bytes: number; theme: SheetSmartArtTheme }>()
let cachedThemeBytes = 0
export interface SheetSmartArtThemeFont { latin?: string; eastAsian?: string; complexScript?: string; supplemental: Record<string, string> }
export interface SheetSmartArtTheme {
  version: 1; sourceSignature: string; colors: Record<string, string>
  fonts: { major: SheetSmartArtThemeFont; minor: SheetSmartArtThemeFont }
  styleMatrix: { fills: SheetSmartArtInstruction[]; backgroundFills: SheetSmartArtInstruction[]; lines: SheetSmartArtInstruction[]; effects: SheetSmartArtInstruction[] }
}
interface ThemeElement { name: string; namespace: string; qualifiedName: string; attributes: Record<string, string>; attributeNamespaces: Record<string, string>; children: ThemeElement[] }
interface ThemeFrame { node: ThemeElement; namespaces: Record<string, string> }
const fail = (message: string): never => { throw new SheetShapeError('SHEET_SHAPE_SMARTART_THEME', message) }
function freeze<T>(value:T):T { if(value&&typeof value==='object'&&!Object.isFrozen(value)){for(const nested of Object.values(value))freeze(nested);Object.freeze(value)}return value }
export function assertSheetSmartArtTheme(value:unknown):asserts value is SheetSmartArtTheme|undefined {
  if(value===undefined)return
  assertSheetShapeJson(value)
  const record=(input:unknown):Record<string,unknown>=>{if(!input||typeof input!=='object'||Array.isArray(input))fail('SmartArt主题上下文必须使用普通数据。');return input as Record<string,unknown>},
    text=(input:unknown,maximum=4096)=>typeof input==='string'&&input.length<=maximum,
    root=record(value)
  if(root.version!==1||!text(root.sourceSignature,256))fail('SmartArt主题上下文版本或签名无效。')
  const colors=record(root.colors);if(Object.keys(colors).length>64||Object.entries(colors).some(([key,value])=>!Object.hasOwn(DRAWINGML_DEFAULT_SCHEME,key)||typeof value!=='string'||!/^#[\da-f]{6}$/i.test(value)))fail('SmartArt主题颜色上下文无效。')
  const fonts=record(root.fonts)
  for(const kind of ['major','minor']){const font=record(fonts[kind]),extra=record(font.supplemental);if(['latin','eastAsian','complexScript'].some(key=>font[key]!==undefined&&!text(font[key]))||Object.entries(extra).some(([key,value])=>key.length>32||!text(value))||Object.keys(extra).length>256)fail('SmartArt主题字体上下文无效。')}
  const matrix=record(root.styleMatrix);let count=0
  const instruction=(value:unknown,depth:number)=>{const node=record(value);if(++count>100000||depth>128||!text(node.operation,256)||!text(node.scope,4096)||!Array.isArray(node.children))fail('SmartArt主题样式指令无效。');const attributes=record(node.attributes);if(Object.entries(attributes).some(([key,value])=>key.length>4096||!text(value,MAX_THEME_BYTES)))fail('SmartArt主题样式属性无效。');for(const child of node.children)instruction(child,depth+1)}
  for(const key of ['fills','backgroundFills','lines','effects']){const list=matrix[key];if(!Array.isArray(list)||list.length>100000)fail('SmartArt主题样式目录无效。');for(const node of list)instruction(node,0)}
}
function entity(value: string): string {
  return value.replace(/&([^;]*);|&/g, (source, name: string | undefined) => {
    if (name === 'amp') return '&'; if (name === 'lt') return '<'; if (name === 'gt') return '>'; if (name === 'quot') return '"'; if (name === 'apos') return "'"
    const hex = name?.startsWith('#x'), decimal = name?.startsWith('#'), raw = name?.slice(hex ? 2 : 1), number = raw && (hex ? /^[\da-f]+$/i : /^\d+$/).test(raw) ? Number.parseInt(raw, hex ? 16 : 10) : Number.NaN
    if (!decimal || !Number.isSafeInteger(number) || !(number === 9 || number === 10 || number === 13 || number >= 32 && number <= 0xD7FF || number >= 0xE000 && number <= 0xFFFD || number >= 0x10000 && number <= 0x10FFFF)) fail(`SmartArt主题包含无效XML实体：${source}。`)
    return String.fromCodePoint(number)
  })
}
/** Bounded namespace-aware theme reader shared by Window/Worker/headless code.
 * It reads data declarations only; DTD/entity declarations are never executed. */
function parseTheme(source: string): ThemeElement {
  if (source.length > MAX_THEME_BYTES || new TextEncoder().encode(source).byteLength > MAX_THEME_BYTES) fail('SmartArt主题超过16MiB来源预算。')
  const stack: ThemeFrame[] = []; let root: ThemeElement | undefined, cursor = source.charCodeAt(0) === 0xFEFF ? 1 : 0, count = 0
  const qualified = (name: string, namespaces: Record<string, string>, attribute = false) => {
    const separator = name.indexOf(':'), prefix = separator < 0 ? '' : name.slice(0, separator), local = separator < 0 ? name : name.slice(separator + 1)
    if (!/^[A-Za-z_][\w.-]*$/.test(local) || prefix && !/^[A-Za-z_][\w.-]*$/.test(prefix) || name.indexOf(':', separator + 1) >= 0 && separator >= 0) fail('SmartArt主题XML名称无效。')
    const namespace = prefix ? namespaces[prefix] : attribute ? '' : namespaces[''] ?? ''
    if (prefix && namespace === undefined) fail('SmartArt主题包含未声明的namespace。')
    return { name: local, namespace: namespace ?? '' }
  }
  while (cursor < source.length) {
    if (source[cursor] !== '<') { const end = source.indexOf('<', cursor), text = source.slice(cursor, end < 0 ? source.length : end); if (!stack.length && text.trim()) fail('SmartArt主题根外存在文本。'); entity(text); cursor = end < 0 ? source.length : end; continue }
    if (source.startsWith('<!--', cursor)) { const end = source.indexOf('-->', cursor + 4); if (end < 0 || source.slice(cursor + 4, end).includes('--')) fail('SmartArt主题XML注释无效。'); cursor = end + 3; continue }
    if (source.startsWith('<?', cursor)) { const end = source.indexOf('?>', cursor + 2); if (end < 0) fail('SmartArt主题XML声明未结束。'); cursor = end + 2; continue }
    if (source.startsWith('<![CDATA[', cursor)) { const end = source.indexOf(']]>', cursor + 9); if (end < 0 || !stack.length) fail('SmartArt主题CDATA无效。'); cursor = end + 3; continue }
    if (source.startsWith('<!', cursor)) fail('SmartArt主题不接受DTD或实体声明。')
    let end = cursor + 1, quote = ''
    for (; end < source.length; end++) { const c = source[end]!; if (quote) { if (c === quote) quote = '' } else if (c === '"' || c === "'") quote = c; else if (c === '>') break }
    if (end >= source.length) fail('SmartArt主题XML标签未结束。')
    const tag = source.slice(cursor + 1, end); cursor = end + 1
    if (tag.startsWith('/')) { const name = tag.slice(1).trim(), frame = stack.pop(); if (!frame || frame.node.qualifiedName !== name) fail('SmartArt主题XML标签不匹配。'); continue }
    const empty = /\/\s*$/.test(tag), content = empty ? tag.replace(/\/\s*$/, '') : tag, match = /^([^\s]+)([\s\S]*)$/.exec(content)
    if (!match) fail('SmartArt主题XML空标签无效。')
    const attributes: Record<string, string> = Object.create(null), attributeNamespaces: Record<string, string> = Object.create(null), namespaces = { ...(stack.at(-1)?.namespaces ?? { xml: XML_NS }) }, raw: Array<[string, string]> = []
    let rest = match[2]!
    while (rest.trim()) { const attribute = /^\s+([^\s=]+)\s*=\s*(["'])([\s\S]*?)\2/.exec(rest); if (!attribute || attribute[3]!.includes('<')) fail('SmartArt主题XML属性无效。'); const name = attribute[1]!, value = entity(attribute[3]!); if (raw.some(([key]) => key === name)) fail('SmartArt主题XML属性重复。'); raw.push([name, value]); rest = rest.slice(attribute[0].length) }
    for (const [name, value] of raw) if (name === 'xmlns') namespaces[''] = value; else if (name.startsWith('xmlns:')) { const prefix = name.slice(6); if (!prefix || prefix === 'xmlns' || prefix === 'xml' && value !== XML_NS) fail('SmartArt主题namespace绑定无效。'); namespaces[prefix] = value }
    const resolved = qualified(match[1]!, namespaces), node: ThemeElement = { ...resolved, qualifiedName: match[1]!, attributes, attributeNamespaces, children: [] }, expanded = new Set<string>()
    for (const [name, value] of raw) if (name !== 'xmlns' && !name.startsWith('xmlns:')) { const attribute = qualified(name, namespaces, true), key = `${attribute.namespace}\u0000${attribute.name}`; if (expanded.has(key)) fail('SmartArt主题XML扩展属性重复。'); expanded.add(key); attributes[name] = value; attributeNamespaces[name] = attribute.namespace }
    if (++count > 100000 || stack.length >= 128) fail('SmartArt主题XML超过节点或深度预算。')
    if (stack.length) stack.at(-1)!.node.children.push(node); else { if (root) fail('SmartArt主题XML存在多个根。'); root = node }
    if (!empty) stack.push({ node, namespaces })
  }
  if (stack.length || !root || !DRAWING_NS.has(root.namespace) || !['theme', 'themeOverride'].includes(root.name)) fail('SmartArt主题XML根或结构无效。')
  return root
}
const child = (node: ThemeElement | undefined, name: string) => node?.children.find(value => DRAWING_NS.has(value.namespace) && value.name === name)
function instruction(node: ThemeElement): SheetSmartArtInstruction {
  const parameters = Object.entries(node.attributes).map(([name, value]) => ({ name: name.includes(':') ? name.slice(name.indexOf(':') + 1) : name, ...(node.attributeNamespaces[name] ? { scope: node.attributeNamespaces[name] } : {}), value }))
  return { operation: node.name, scope: DRAWING_NS.has(node.namespace) ? 'drawing' : node.namespace, attributes: Object.fromEntries(parameters.map(value => [value.name, value.value])), parameters, children: node.children.map(instruction) }
}
function font(node: ThemeElement | undefined): SheetSmartArtThemeFont {
  const supplemental: Record<string, string> = Object.create(null)
  for (const value of node?.children ?? []) if (DRAWING_NS.has(value.namespace) && value.name === 'font' && value.attributes.script && value.attributes.typeface) supplemental[value.attributes.script] = value.attributes.typeface
  const value = (name: string) => child(node, name)?.attributes.typeface || undefined
  return { ...(value('latin') ? { latin: value('latin') } : {}), ...(value('ea') ? { eastAsian: value('ea') } : {}), ...(value('cs') ? { complexScript: value('cs') } : {}), supplemental }
}
export function sheetSmartArtThemeFromXml(source: string): SheetSmartArtTheme {
  const signature=sheetSmartArtStableId('smart-art-theme',source),cached=themeCache.get(signature)
  if(cached?.source===source){themeCache.delete(signature);themeCache.set(signature,cached);return cached.theme}
  const root = parseTheme(source), elements = child(root, 'themeElements') ?? root, scheme = child(elements, 'clrScheme'), colors: Record<string, string> = { ...DRAWINGML_DEFAULT_SCHEME }
  if (scheme) for (const value of scheme.children) if (DRAWING_NS.has(value.namespace) && Object.hasOwn(DRAWINGML_DEFAULT_SCHEME,value.name)) { const color = value.children.find(value => DRAWING_NS.has(value.namespace)); if (color) colors[value.name] = resolveDrawingmlColor(instruction(color), colors[value.name] ?? '#000000', colors).color }
  colors.tx1 = colors.dk1!; colors.tx2 = colors.dk2!; colors.bg1 = colors.lt1!; colors.bg2 = colors.lt2!
  const fonts = child(elements, 'fontScheme'), matrix = child(elements, 'fmtScheme'), list = (name: string) => child(matrix, name)?.children.filter(value => DRAWING_NS.has(value.namespace)).map(instruction) ?? []
  const theme:SheetSmartArtTheme={ version: 1, sourceSignature: signature, colors, fonts: { major: font(child(fonts, 'majorFont')), minor: font(child(fonts, 'minorFont')) }, styleMatrix: { fills: list('fillStyleLst'), backgroundFills: list('bgFillStyleLst'), lines: list('lnStyleLst'), effects: list('effectStyleLst') } },bytes=new TextEncoder().encode(source).byteLength+new TextEncoder().encode(JSON.stringify(theme)).byteLength
  if(themeCache.has(signature)){cachedThemeBytes-=themeCache.get(signature)!.bytes;themeCache.delete(signature)}
  while(themeCache.size&&(themeCache.size>=8||cachedThemeBytes+bytes>32*1024*1024)){const[first,entry]=themeCache.entries().next().value!;themeCache.delete(first);cachedThemeBytes-=entry.bytes}
  freeze(theme)
  if(bytes<=32*1024*1024){themeCache.set(signature,{source,bytes,theme});cachedThemeBytes+=bytes}
  return theme
}
/** Source stays on its real drawing owner. The parsed context is derived and
 * passed explicitly to calculation; native definitions are never rewritten. */
export function sheetSmartArtThemeFromShape(shape: { metadata?: Record<string, unknown> }): SheetSmartArtTheme | undefined {
  for (const name of ['officeSmartArtSource', 'officeShapeSource']) {
    const source = shape.metadata?.[name]; if (!source || typeof source !== 'object' || Array.isArray(source)) continue
    const descriptor = Object.getOwnPropertyDescriptor(source, 'themeXml')
    if (descriptor && !('value' in descriptor)) fail('SmartArt主题来源必须使用普通数据。')
    if (descriptor?.value !== undefined) { if (typeof descriptor.value !== 'string') fail('SmartArt主题XML来源无效。'); return sheetSmartArtThemeFromXml(descriptor.value) }
  }
}
export function sheetSmartArtThemeFont(theme: SheetSmartArtTheme | undefined, kind: string | undefined, text = ''): string | undefined {
  const value = kind === 'major' ? theme?.fonts.major : kind === 'minor' ? theme?.fonts.minor : undefined; if (!value) return
  if (/[\u3040-\u30ff]/.test(text)) return value.supplemental.Jpan ?? value.eastAsian ?? value.latin
  if (/[\uac00-\ud7af]/.test(text)) return value.supplemental.Hang ?? value.eastAsian ?? value.latin
  if (/[\u3400-\u9fff]/.test(text)) return value.supplemental.Hans ?? value.eastAsian ?? value.latin
  if (/[\u0600-\u06ff]/.test(text)) return value.supplemental.Arab ?? value.complexScript ?? value.latin
  if (/[\u0590-\u05ff]/.test(text)) return value.supplemental.Hebr ?? value.complexScript ?? value.latin
  return value.latin
}
