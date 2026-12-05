import { browserDocumentCustomXmlPackageRuntime } from './custom-xml-runtime'

export interface OfficeNativeFieldCode { parts: Array<string | OfficeNativeFieldCode>; locked?: boolean; cachedResult?: string }
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const strictWord = 'http://purl.oclc.org/ooxml/wordprocessingml/main'

/** Browser XML handles stay inside the platform adapter. The returned tree is
 * a bounded, serializable field instruction with cached nested text separated. */
export function readOfficeNativeFieldCode(xml: string, namespaces: Record<string, unknown> = {}): OfficeNativeFieldCode {
  if (xml.length > 262144) throw new RangeError('字段指令 XML 超过预算。')
  const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;')
  const bindings = { ...namespaces, w: typeof namespaces.w === 'string' ? namespaces.w : word }
  const declaration = Object.entries(bindings).map(([prefix, uri]) => {
    if (prefix && !/^[A-Za-z_][\w.-]*$/.test(prefix) || typeof uri !== 'string') throw new TypeError('字段指令命名空间无效。')
    return `xmlns${prefix ? ':' + prefix : ''}="${escape(uri as string)}"`
  }).join(' ')
  const wrapped = `<fieldCode ${declaration}>${xml}</fieldCode>`
  browserDocumentCustomXmlPackageRuntime.validate(wrapped)
  const root = new DOMParser().parseFromString(wrapped, 'application/xml').documentElement
  type Frame = OfficeNativeFieldCode & { result: boolean }
  const stack: Frame[] = [{ parts: [], result: false }]
  const append = (text: string) => {
    const frame = stack.at(-1)!
    if (frame.result) frame.cachedResult = (frame.cachedResult ?? '') + text
    else if (typeof frame.parts.at(-1) === 'string') frame.parts[frame.parts.length - 1] = String(frame.parts.at(-1)) + text
    else frame.parts.push(text)
  }
  const visit = (element: Element, depth: number) => {
    if (depth > 128 || stack.length > 33) throw new RangeError('字段指令嵌套超过预算。')
    const isWord = element.namespaceURI === word || element.namespaceURI === strictWord
    const attribute = (name: string) => element.getAttributeNS(element.namespaceURI, name)
    if (isWord && ['rPr', 'pPr', 'sdtPr'].includes(element.localName)) return
    if (isWord && element.localName === 'fldSimple') {
      const instruction = attribute('instr')
      if (!instruction) throw new TypeError('嵌套字段缺少指令。')
      // textContent includes nested instrText and misses tabs/line breaks.
      // Collect the same visible cache tokens as a complex field result.
      const frame: Frame = { parts: [instruction], result: true, locked: ['1', 'true', 'on'].includes(attribute('fldLock') ?? '') }
      stack.push(frame)
      for (const child of Array.from(element.children)) visit(child, depth + 1)
      if (stack.at(-1) !== frame) throw new TypeError('简单字段缓存中的嵌套分隔符不完整。')
      stack.pop()
      const { result: _result, ...field } = frame
      if (stack.at(-1)!.result) append(field.cachedResult ?? '')
      else stack.at(-1)!.parts.push(field)
      return
    }
    if (isWord && element.localName === 'fldChar') {
      const type = attribute('fldCharType')
      if (type === 'begin') stack.push({ parts: [], result: false, locked: ['1', 'true', 'on'].includes(attribute('fldLock') ?? '') })
      else if (type === 'separate' && stack.length > 1 && !stack.at(-1)!.result) stack.at(-1)!.result = true
      else if (type === 'end' && stack.length > 1) {
        const { result: _result, ...field } = stack.pop()!
        if (stack.at(-1)!.result) append(field.cachedResult ?? '')
        else stack.at(-1)!.parts.push(field)
      } else throw new TypeError('嵌套字段分隔符不完整。')
      return
    }
    if (isWord && element.localName === 'instrText') { if (!stack.at(-1)!.result) append(element.textContent ?? ''); return }
    if (isWord && ['t', 'tab', 'br', 'cr'].includes(element.localName)) {
      append(element.localName === 't' ? element.textContent ?? '' : element.localName === 'tab' ? '\t' : '\n'); return
    }
    for (const child of Array.from(element.children)) visit(child, depth + 1)
  }
  visit(root, 0)
  if (stack.length !== 1) throw new TypeError('嵌套字段缺少结束分隔符。')
  return { parts: stack[0]!.parts }
}
