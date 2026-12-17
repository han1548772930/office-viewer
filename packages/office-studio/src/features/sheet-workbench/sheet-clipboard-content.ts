import { SheetCopyTypes } from '../../domain/sheet-clipboard-modes.ts'
import { createCell, defaultCellStyle, type CellScalar, type SpreadsheetCell } from '../../domain/model.ts'
import { applyExcelCellView, toExcelCellView, type ExcelCellView } from '../../services/excelViewAdapter.ts'
import { assertSheetClipboardArea, assertSheetClipboardBytes, assertSheetClipboardSnapshot, sheetClipboardCellAt } from './sheet-clipboard-data.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import { sheetImageResourceFromDataUrl } from '../sheet-images/sheet-image-source.ts'
import { normalizeSheetCellImage } from '../sheet-images/sheet-image-model.ts'
import { applySheetPublicCellBody, SheetImageSourceNeedsPreparationError, type UniverSheetImageDrawing } from '../sheet-images/sheet-image-public.ts'
import { synchronizeSheetCellBodyTextStyles } from '../sheet-images/sheet-cell-body-style.ts'
import { isSheetCellImageVisible, sheetCellBodyContent } from '../sheet-images/sheet-cell-body-content.ts'
import { effectiveFormulaHyperlink, effectiveFormulaImage, readFormulaPresentation } from '../formula/formula-presentation.ts'
import { parsePortableSheetClipboard, serializePortableSheetClipboard } from './sheet-clipboard-portable.ts'
import { drainSheetRangePlan, sheetRangePositions } from './sheet-range-execution.ts'
import { sheetCellRichTextFontValue } from './sheet-cell-rich-text-style.ts'
import { setSheetCellStyleProperties } from './sheet-style-inheritance.ts'
import { isSheetTextNumberFormat } from './sheet-number-format.ts'
import { parseNumber } from './number-format-engine/number-input.ts'

const HTML_ESCAPES: Readonly<Record<string, string>> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }
const CSS_UNIT_FACTORS: Readonly<Record<string, number>> = { px: 1, pt: 4 / 3, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }
const escapeHtml = (text: string): string => text.replace(/[&<>"']/g, character => HTML_ESCAPES[character]!)
const cellKey = (row: number, col: number): string => `${row}:${col}`

/** Quoted TSV carries tabs, quotes and line breaks inside one cell; a final record delimiter is not another row. */
export function parseSheetClipboardText(text: string): SheetClipboardSnapshot | undefined {
  return drainSheetRangePlan(iterateSheetClipboardText(text))
}
export function* iterateSheetClipboardText(text: string): Generator<number, SheetClipboardSnapshot | undefined> {
  if (text === '') return undefined
  assertSheetClipboardBytes(text)
  const rows: string[][] = [], row: string[] = []
  let field = '', quoted = false, closedQuote = false, lastWasRecord = false, widestRow = 1
  const appendField = (): void => {
    row.push(field); field = ''; closedQuote = false; widestRow = Math.max(widestRow, row.length)
    assertSheetClipboardArea(Math.max(1, rows.length + 1), widestRow)
  }
  const appendRow = (): void => {
    appendField(); rows.push(row.splice(0))
    assertSheetClipboardArea(rows.length, widestRow)
  }
  for (let index = 0; index < text.length; index++) {
    if (index % 16_384 === 0) yield index
    const character = text[index]!
    lastWasRecord = false
    if (quoted) {
      if (character === '"' && text[index + 1] === '"') { field += '"'; index++; continue }
      if (character === '"') { quoted = false; closedQuote = true; continue }
      if (character === '\r') { field += '\n'; if (text[index + 1] === '\n') index++; continue }
      field += character
      continue
    }
    if (character === '"' && field === '' && !closedQuote) { quoted = true; continue }
    if (closedQuote && character !== '\t' && character !== '\r' && character !== '\n') {
      throw new TypeError('剪贴板 TSV 的引号字段后包含无效字符。')
    }
    if (character === '\t') appendField()
    else if (character === '\r' || character === '\n') {
      appendRow(); lastWasRecord = true
      if (character === '\r' && text[index + 1] === '\n') index++
    } else field += character
  }
  if (quoted) throw new TypeError('剪贴板 TSV 的引号未闭合。')
  if (!lastWasRecord || row.length || field || closedQuote) appendRow()
  const columns = rows.reduce((width, current) => Math.max(width, current.length), 1)
  assertSheetClipboardArea(rows.length, columns)
  const cells: Record<string, SpreadsheetCell> = Object.create(null)
  let processed = 0
  for (const [rowIndex, values] of rows.entries()) for (const [col, value] of values.entries()) {
    const id = cellKey(rowIndex, col)
    cells[id] = { id, row: rowIndex, col, value, formula: null, display: value, dataType: value === '' ? 'blank' : 'text',
      cachedDataType: null, style: defaultCellStyle() }
    if (++processed % 1024 === 0) yield processed
  }
  return { version: 1, id: crypto.randomUUID(), copyType: SheetCopyTypes.Copy, formulaOnly: false,
    rows: rows.map((_, index) => index), columns: Array.from({ length: columns }, (_, index) => index),
    cells, merges: [], columnWidths: Array.from({ length: columns }, () => 96), externalFormat: 'text' }
}

function quoteTsv(text: string): string { return /[\t\r\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text }
function displayText(cell: SpreadsheetCell | undefined, formulaOnly: boolean): string {
  if (!cell) return ''
  return formulaOnly ? cell.formula ?? '' : cell.display || (cell.value === null ? '' : String(cell.value))
}
function fontCss(cell: SpreadsheetCell, run?: Record<string, unknown>): string {
  const font = cell.style.font
  const mark = (key: keyof typeof font, fallback: unknown): unknown => run ? sheetCellRichTextFontValue(run, key) ?? fallback : fallback
  return [`font-family:${String(mark('family', font.family))}`, `font-size:${Number(mark('size', font.size))}pt`,
    `font-weight:${mark('bold', font.bold) ? 'bold' : 'normal'}`, `font-style:${mark('italic', font.italic) ? 'italic' : 'normal'}`,
    `color:${String(mark('color', font.color) ?? 'inherit')}`,
    `text-decoration:${[mark('underline', font.underline) ? 'underline' : '', mark('strike', font.strike) ? 'line-through' : ''].filter(Boolean).join(' ') || 'none'}`].join(';')
}
function fontHtml(cell: SpreadsheetCell, html: string, run?: Record<string, unknown>): string {
  const script = (run ? sheetCellRichTextFontValue(run, 'script') : undefined) ?? cell.style.font.script ?? 'baseline'
  const tag = script === 'superscript' ? 'sup' : script === 'subscript' ? 'sub' : undefined
  // Keep the authored point size on the parent and use relative script scaling.
  // Importing this semantic HTML recovers the origin size without scaling it twice.
  const content = tag ? `<${tag} style="font-size:60%">${html}</${tag}>` : html
  return `<span style="${escapeHtml(fontCss(cell, run))}">${content}</span>`
}
function numberFormatCss(value: string): string {
  return '"' + value.replace(/["\\\r\n\f]/g, character => '\\'
    + (character === '"' || character === '\\' ? character : character.charCodeAt(0).toString(16) + ' ')) + '"'
}
function cellCss(cell: SpreadsheetCell): string {
  const style = cell.style
  return [fontCss(cell), `background-color:${style.fill ?? 'transparent'}`, `text-align:${style.horizontal === 'general' ? 'initial' : style.horizontal}`,
    `vertical-align:${style.vertical === 'middle' ? 'middle' : style.vertical}`, `white-space:${style.wrap ? 'pre-wrap' : 'pre'}`,
    `mso-number-format:${numberFormatCss(style.numberFormat)}`,
    ...Object.entries(style.border ?? {}).flatMap(([side, border]) => {
      if (!['top', 'right', 'bottom', 'left'].includes(side) || !border || typeof border !== 'object') return []
      const value = border as Record<string, unknown>
      const cssStyle = value.style === 'medium-dashed' ? 'dashed'
        : ['double', 'dashed', 'dotted'].includes(String(value.style)) ? String(value.style) : 'solid'
      return [`border-${side}:${value.style === 'double' ? 3 : value.style === 'thick' ? 3 : value.style === 'medium' || value.style === 'medium-dashed' ? 2 : 1}px ${cssStyle} ${String(value.color ?? '#000000')}`]
    })].join(';')
}
function cellTextHtml(value: string): string {
  return escapeHtml(value).replace(/\r\n?|\n/g, '<br style="mso-data-placement:same-cell">')
}

function cellHtml(cell: SpreadsheetCell | undefined, formulaOnly: boolean): string {
  if (!cell) return ''
  if (formulaOnly || cell.formula && !readFormulaPresentation(cell)) {
    const html = cellTextHtml(displayText(cell, formulaOnly))
    return !formulaOnly && cell.style.font.script && cell.style.font.script !== 'baseline' ? fontHtml(cell, html) : html
  }
  const hyperlink = effectiveFormulaHyperlink(cell)
  const body = sheetCellBodyContent(cell)
  const picture = body ? undefined : effectiveFormulaImage(cell, `clipboard-image:${cell.id}`)
  const image = isSheetCellImageVisible(picture) ? picture : undefined
  // Style runs and image slots inheriting one hyperlink share a range id.
  const inheritedId = hyperlink && ((body?.atoms.length ?? 0) > 1 || (cell.richText?.length ?? 0) > 1 || image)
    ? crypto.randomUUID() : undefined
  const linkText = (html: string, run?: Record<string, unknown>): string => {
    const target = run?.hyperlink ?? hyperlink
    const href = typeof target === 'string' ? safeHref(target) : null
    if (!href || !html) return html
    const tooltip = run?.hyperlinkTooltip ?? (target === hyperlink && hyperlink === cell.hyperlink ? cell.metadata?.hyperlinkTooltip : undefined)
    const id = run?.hyperlinkId ?? (run?.hyperlink == null ? inheritedId : undefined)
    const title = typeof tooltip === 'string' && tooltip ? ` title="${escapeHtml(tooltip)}"` : ''
    const range = typeof id === 'string' && id ? ` data-rangeid="${escapeHtml(id)}"` : ''
    return `<a href="${escapeHtml(href)}"${range}${title}>${html}</a>`
  }
  if (body) {
    const runs = cell.richText, styled = runs?.length && runs.map(run => String(run.text ?? '')).join('') === body.text
    const textHtml = (text: string, offset: number): string => {
      if (!styled || !runs) {
        const html = cellTextHtml(text)
        return linkText(cell.style.font.script && cell.style.font.script !== 'baseline' ? fontHtml(cell, html) : html)
      }
      let cursor = 0
      return runs.flatMap(run => {
        const value = String(run.text), first = Math.max(offset, cursor), last = Math.min(offset + text.length, cursor + value.length)
        const start = cursor; cursor += value.length
        if (first >= last) return []
        const span = fontHtml(cell, cellTextHtml(value.slice(first - start, last - start)), run)
        return [linkText(span, run)]
      }).join('')
    }
    return body.atoms.map(atom => atom.kind === 'text' ? textHtml(atom.text, atom.textOffset)
      : !isSheetCellImageVisible(atom.image) ? '' : linkText(`<img src="${escapeHtml(atom.image.resource.source)}" width="${atom.width}" height="${atom.height}" alt="${escapeHtml(atom.image.altText)}" title="${escapeHtml(atom.image.title)}">`, atom.link)).join('')
  }
  const runs = cell.richText
  const linked = runs?.length && runs.every(run => typeof run.text === 'string')
    ? runs.map(run => linkText(fontHtml(cell, cellTextHtml(String(run.text)), run), run)).join('')
    : linkText(fontHtml(cell, cellTextHtml(displayText(cell, false))))
  const calculated = readFormulaPresentation(cell)
  const dimensions = calculated?.kind === 'image'
    ? calculated.sizing === 3 ? `${calculated.width && calculated.width > 0 ? ` width="${calculated.width}"` : ''}${calculated.height && calculated.height > 0 ? ` height="${calculated.height}"` : ''}` : ''
    : image ? ` width="${image.resource.width}" height="${image.resource.height}"` : ''
  return image ? linked + linkText(`<img src="${escapeHtml(image.resource.source)}"${dimensions} alt="${escapeHtml(image.altText)}" title="${escapeHtml(image.title)}">`) : linked
}

/** Plain text carries evaluated values; HTML carries a store token and a validated portable author snapshot. */
export function sheetClipboardContent(snapshot: SheetClipboardSnapshot): { plain: string; html: string } {
  return drainSheetRangePlan(iterateSheetClipboardContent(snapshot))
}
export function* iterateSheetClipboardContent(snapshot: SheetClipboardSnapshot): Generator<number, { plain: string; html: string }> {
  assertSheetClipboardSnapshot(snapshot)
  const covered = new Set<string>(), anchors = new Map(snapshot.merges.map(merge => [cellKey(merge.startRow, merge.startCol), merge]))
  for (const merge of snapshot.merges) for (let row = merge.startRow; row <= merge.endRow; row++) for (let col = merge.startCol; col <= merge.endCol; col++) {
    if (row !== merge.startRow || col !== merge.startCol) covered.add(cellKey(row, col))
  }
  const plainRows: string[] = [], htmlRows: string[] = []
  let plainRow: string[] = [], htmlRow: string[] = [], processed = 0
  for (const { row, col } of sheetRangePositions(Array.from({ length: snapshot.rows.length }, (_, index) => index),
    Array.from({ length: snapshot.columns.length }, (_, index) => index), { sourceRows: 1, sourceColumns: 1, direction: 'copy' })) {
      const key = cellKey(row, col), cell = sheetClipboardCellAt(snapshot, row, col), merge = anchors.get(key)
      plainRow.push(quoteTsv(displayText(covered.has(key) ? undefined : cell, snapshot.formulaOnly)))
      if (!covered.has(key)) {
      const formula = cell?.formula ? ` data-office-formula="${escapeHtml(cell.formula)}"` : ''
      const value = cell ? ` data-office-value="${escapeHtml(JSON.stringify(cell.value))}" data-office-value-type="${escapeHtml(cell.dataType ?? '')}"` : ''
      const officeValue = snapshot.formulaOnly || !cell ? ''
        : typeof cell.value === 'number' && Number.isFinite(cell.value) ? ` x:num="${cell.value}"`
          : typeof cell.value === 'string' && !cell.formula ? ' x:str' : ''
      htmlRow.push(`<td${merge ? ` rowspan="${merge.endRow - merge.startRow + 1}" colspan="${merge.endCol - merge.startCol + 1}"` : ''}${formula}${value}${officeValue}${cell ? ` style="${escapeHtml(cellCss(cell))}"` : ''}>${cellHtml(cell, snapshot.formulaOnly)}</td>`)
      }
    if (col === snapshot.columns.length - 1) { plainRows.push(plainRow.join('\t')); htmlRows.push(`<tr>${htmlRow.join('')}</tr>`); plainRow = []; htmlRow = [] }
    if (++processed % 1024 === 0) yield processed
  }
  yield processed
  const plain = plainRows.join('\r\n'), html = `<table data-office-clipboard-id="${escapeHtml(snapshot.id)}" data-office-clipboard-model="${escapeHtml(serializePortableSheetClipboard(snapshot))}" xmlns:x="urn:schemas-microsoft-com:office:excel"><colgroup>${snapshot.columnWidths.map(width => `<col style="width:${width}px">`).join('')}</colgroup><tbody>${htmlRows.join('')}</tbody></table>`
  assertSheetClipboardBytes(plain); assertSheetClipboardBytes(html)
  return { plain, html }
}

export function sheetClipboardIdFromHtml(html: string): string | undefined {
  const matched = /\bdata-office-clipboard-id\s*=\s*(?:"([A-Za-z0-9._:-]+)"|'([A-Za-z0-9._:-]+)')/i.exec(html)
  return matched?.[1] ?? matched?.[2]
}

function cssDeclarations(text: string, important = new Set<string>()): Record<string, string> {
  const values: Record<string, string> = Object.create(null)
  let property = '', quote = '', depth = 0
  const append = (): void => {
    const separator = property.indexOf(':')
    if (separator > 0) {
      const key = property.slice(0, separator).trim().toLowerCase()
      const raw = property.slice(separator + 1).trim(), value = raw.replace(/\s*!important\s*$/i, '')
      const parts: Record<string, string> = Object.create(null)
      const field = key === 'background' ? 'background-color' : key === 'text-decoration-line' ? 'text-decoration' : key
      if (!key.startsWith('border') || !expandClipboardBorder(parts, key, value)) parts[field] = value
      for (const [name, content] of Object.entries(parts)) {
        if (value !== raw) important.add(name)
        else if (important.has(name)) continue
        values[name] = content
      }
    }
    property = ''
  }
  for (let index = 0; index < text.length; index++) {
    const character = text[index]!
    if (character === '\\' && index + 1 < text.length) { property += character + text[++index]!; continue }
    if (quote) { property += character; if (character === quote) quote = ''; continue }
    if (character === '"' || character === "'") quote = character
    else if (character === '(') depth++
    else if (character === ')') depth = Math.max(0, depth - 1)
    else if (character === ';' && depth === 0) { append(); continue }
    property += character
  }
  append()
  return values
}
function cssPixels(value: string | null | undefined): number | undefined {
  if (!value) return undefined
  const match = /^\s*(\d+(?:\.\d+)?|\.\d+)(px|pt|in|cm|mm)?\s*$/i.exec(value)
  if (!match) return undefined
  return Number(match[1]) * (CSS_UNIT_FACTORS[match[2]?.toLowerCase() ?? 'px'] ?? 1)
}
function unquoteCss(text: string): string {
  const raw = /^(["']).*\1$/.test(text) ? text.slice(1, -1) : text
  return raw.replace(/\\(["'\\;])/g, '$1')
}
function readNumberFormatCss(text: string): string {
  const quote = text[0]
  const raw = (quote === '"' || quote === "'") && text.endsWith(quote) ? text.slice(1, -1) : text
  return raw.replace(/\\(?:([0-9a-f]{1,6})(?:\r\n|[\t\n\f\r ])?|(\r\n|[\n\f\r])|(.))/gi,
    (_, hex: string | undefined, continuation: string | undefined, character: string | undefined) => {
      if (hex === undefined) return continuation ? '' : character ?? ''
      const code = Number.parseInt(hex, 16)
      return code === 0 || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff) ? '\ufffd' : String.fromCodePoint(code)
    })
}
function safeHref(value: string): string | null { return /^(?:https?:|mailto:|tel:|#)/i.test(value.trim()) ? value.trim() : null }
const clipboardEdges = ['top', 'right', 'bottom', 'left'] as const
const borderLine = /^(?:solid|double|dotted|dashed|none|hidden)$/i
const borderColor = /^(?:[a-z]+|#[a-f\d]{3,8}|(?:rgb|hsl)a?\([^()]*\))$/i
/** Resolve shorthands in declaration order before combining class and inline styles. */
function expandClipboardBorder(values: Record<string, string>, key: string, value: string): boolean {
  const match = /^border(?:-(top|right|bottom|left))?(?:-(style|width|color))?$/.exec(key)
  if (!match) return false
  const tokens = value.match(/(?:rgb|hsl)a?\([^()]*\)|\S+/gi) ?? []
  const [, edge, field] = match
  if (field) {
    if (!tokens.length || tokens.length > (edge ? 1 : 4)) return true
    if (tokens.some(token => field === 'width' ? cssPixels(token) === undefined
      : field === 'style' ? !borderLine.test(token) : !borderColor.test(token))) return true
    const [top, right = top, bottom = top, left = right] = tokens
    const sides = [top, right, bottom, left]
    clipboardEdges.forEach((side, index) => {
      if (!edge || edge === side) values[`border-${side}-${field}`] = sides[index]!
    })
    return true
  }
  let width = '', style = '', color = ''
  for (const token of tokens) {
    if (!width && cssPixels(token) !== undefined) width = token
    else if (!style && borderLine.test(token)) style = token
    else if (!color && borderColor.test(token)) color = token
    else return true
  }
  if (!tokens.length) return true
  for (const side of edge ? [edge] : clipboardEdges) {
    values[`border-${side}-style`] = style || 'none'
    values[`border-${side}-width`] = width
    values[`border-${side}-color`] = color
  }
  return true
}
function clipboardBorder(properties: Record<string, string>, edge: string): Record<string, unknown> | null | undefined {
  const style = properties[`border-${edge}-style`]?.toLowerCase()
  const size = cssPixels(properties[`border-${edge}-width`]) ?? 1, color = properties[`border-${edge}-color`]
  if (style === 'none' || style === 'hidden' || size === 0) return null
  if (!style) return undefined
  return { style: style === 'solid' ? size > 2 ? 'thick' : size > 1 ? 'medium' : 'thin'
    : style === 'dashed' && size > 1 ? 'medium-dashed' : style, ...(color ? { color } : {}) }
}
function styleView(properties: Record<string, string>, inherited: ExcelCellView = { value: '' }): ExcelCellView {
  const result = { ...inherited }
  const fontSize = cssPixels(properties['font-size'])
  if (fontSize !== undefined) result.fontSize = fontSize * .75
  if (properties['font-family']) result.fontFamily = unquoteCss(properties['font-family'])
  if (properties['font-weight']) result.bold = ['bold', 'bolder'].includes(properties['font-weight'].toLowerCase()) || Number(properties['font-weight']) > 400
  if (properties['font-style']) result.italic = properties['font-style'].toLowerCase() === 'italic'
  if (properties.color) result.color = properties.color
  const background = properties['background-color'] ?? properties.background
  if (background && /^(?:[a-z]+|#[a-f\d]{3,8}|(?:rgb|hsl)a?\([^()]*\))$/i.test(background)) {
    result.background = background.toLowerCase() === 'transparent' ? null : background
  }
  if (properties['text-decoration'] || properties['text-decoration-line']) {
    const decoration = (properties['text-decoration'] ?? properties['text-decoration-line']!).toLowerCase()
    result.underline = decoration.includes('underline'); result.strike = decoration.includes('line-through')
  }
  const align = properties['text-align']?.toLowerCase(), vertical = properties['vertical-align']?.toLowerCase()
  if (vertical === 'super' || vertical === 'superscript') result.fontScript = 'superscript'
  else if (vertical === 'sub' || vertical === 'subscript') result.fontScript = 'subscript'
  else if (vertical === 'baseline') result.fontScript = 'baseline'
  if (align === 'left' || align === 'center' || align === 'right' || align === 'justify') result.align = align
  if (vertical === 'top' || vertical === 'middle' || vertical === 'bottom') result.vertical = vertical
  if (properties['white-space']) {
    result.wrap = ['normal', 'pre-wrap', 'pre-line', 'break-spaces'].includes(properties['white-space'].toLowerCase())
    result.wrapStrategy = result.wrap ? 'wrap' : 'overflow'
  }
  if (properties['mso-number-format']) result.rawNumberFormat = readNumberFormatCss(properties['mso-number-format'])
  for (const edge of clipboardEdges) {
    const border = clipboardBorder(properties, edge)
    if (border === undefined) continue
    if (result.border === inherited.border) result.border = { ...inherited.border }
    result.border![edge] = border
  }
  return result
}
/** Excel literals can contain CSS comment tokens inside the quoted format. */
function clipboardRuleText(source: string): string {
  let text = '', from = 0, quote = ''
  for (let i = 0; i < source.length; i++) {
    const ch = source[i]!
    if (ch === '\\') { i++; continue }
    if (quote) { if (ch === quote) quote = ''; continue }
    if (ch === '"' || ch === "'") { quote = ch; continue }
    if (source.startsWith('/*', i)) {
      const end = source.indexOf('*/', i + 2)
      text += source.slice(from, i)
      if (end === -1) return text
      from = end + 2; i = from - 1
    } else if (source.startsWith('<!--', i) || source.startsWith('-->', i)) {
      text += source.slice(from, i)
      from = i + (ch === '<' ? 4 : 3); i = from - 1
    }
  }
  return text + source.slice(from)
}

type ClipboardStyles = Map<string, Record<string, string>>

/** Read detached style text so Office number formats survive CSSOM filtering. */
function clipboardStyles(document: Document): ClipboardStyles {
  const rules: ClipboardStyles = new Map()
  const priorities = new Map<string, Set<string>>()
  for (const node of Array.from(document.querySelectorAll('style'))) {
    const text = clipboardRuleText(node.textContent ?? '')
    let start = 0, opening = 0, depth = 0, quote = ''
    for (let index = 0; index < text.length; index++) {
      const ch = text[index]!
      if (ch === '\\') { index++; continue }
      if (quote) { if (ch === quote) quote = ''; continue }
      if (ch === '"' || ch === "'") { quote = ch; continue }
      if (ch === ';' && !depth) { start = index + 1; continue }
      if (ch === '{') { if (!depth++) opening = index; continue }
      if (ch !== '}' || !depth || --depth) continue
      const important = new Set<string>()
      const declarations = cssDeclarations(text.slice(opening + 1, index), important)
      for (const item of text.slice(start, opening).split(',')) {
        const name = item.trim()
        if (!/^(?:[.#][\w-]+|[a-z][a-z0-9-]*)$/i.test(name)) continue
        const selector = /^[.#]/.test(name) ? name : name.toLowerCase()
        // Preserve priority per expanded property across repeated selectors.
        // The converter still resolves inline, ID, class and tag separately.
        const prior = priorities.get(selector) ?? new Set<string>()
        const values = rules.get(selector) ?? Object.create(null) as Record<string, string>
        for (const [key, value] of Object.entries(declarations)) {
          if (important.has(key)) prior.add(key)
          else if (prior.has(key)) continue
          values[key] = value
        }
        if (prior.size) priorities.set(selector, prior)
        rules.set(selector, values)
      }
      start = index + 1
    }
  }
  return rules
}

/** The fixed converter gives number formats, decoration and background their own precedence. */
function clipboardElementStyle(styles: ClipboardStyles, element: Element, inherited?: Record<string, string>): Record<string, string> {
  const tag = styles.get(element.tagName.toLowerCase()), id = element.id ? styles.get(`#${element.id}`) : undefined
  const classes: Record<string, string> = Object.create(null)
  let format: string | undefined
  for (const name of element.getAttribute('class')?.split(/\s+/) ?? []) {
    const rule = styles.get(`.${name}`)
    if (!rule) continue
    format ??= rule['mso-number-format']
    Object.assign(classes, rule)
  }
  const resolved = Object.assign(Object.create(null), inherited, tag, classes, id)
  if (format) resolved['mso-number-format'] = format
  for (const key of ['background-color', 'text-decoration']) if (classes[key]) resolved[key] = classes[key]
  return Object.assign(resolved, cssDeclarations(clipboardRuleText(element.getAttribute('style') ?? '')))
}

interface ClipboardPicture { image: Element; startIndex: number; link?: { hyperlink: string; hyperlinkId: string; hyperlinkTooltip?: string } }
function inlineHtmlRuns(root: Element, base: ExcelCellView, styles: Map<string, Record<string, string>>): {
  text: string; runs: Record<string, unknown>[]; hyperlink: string | null; stream: string; images: ClipboardPicture[]
} {
  const runs: Record<string, unknown>[] = []
  const images: ClipboardPicture[] = []
  let stream = ''
  const append = (run: Record<string, unknown> & { text: string }) => { runs.push(run); stream += run.text }
  type InlineLink = { hyperlink: string; hyperlinkId: string; hyperlinkTooltip?: string }
  const walk = (node: Node, inherited: ExcelCellView, parentLink?: InlineLink): void => {
    if (node.nodeType === 3) {
      const text = node.nodeValue?.replace(/\r\n?/g, '\n') ?? ''
      if (text) append({ text, fontFamily: inherited.fontFamily, fontSize: inherited.fontSize, fontScript: inherited.fontScript, bold: inherited.bold, italic: inherited.italic,
        underline: inherited.underline, strike: inherited.strike, color: inherited.color, ...parentLink })
      return
    }
    if (node.nodeType !== 1) return
    const element = node as Element, tag = element.tagName.toLowerCase()
    if (['script', 'style', 'iframe', 'object', 'embed', 'meta', 'link', 'title', 'base'].includes(tag)) return
    if (tag === 'img') { images.push({ image: element, startIndex: stream.length, link: parentLink }); stream += '\u0008'; return }
    if (tag === 'br') { append({ text: '\n', ...parentLink }); return }
    let marks = styleView(clipboardElementStyle(styles, element), inherited)
    if (tag === 'b' || tag === 'strong' || tag === 'em') marks = { ...marks, bold: true }
    if (tag === 'i') marks = { ...marks, italic: true }
    if (tag === 'u') marks = { ...marks, underline: true }
    if (tag === 's' || tag === 'strike' || tag === 'del') marks = { ...marks, strike: true }
    if (tag === 'sup' || tag === 'sub') marks = { ...marks, fontScript: tag === 'sup' ? 'superscript' : 'subscript' }
    let link = parentLink
    if (tag === 'a') {
      const href = safeHref(element.getAttribute('href') ?? ''), title = element.getAttribute('title')
      link = href ? { hyperlink: href, hyperlinkId: element.getAttribute('data-rangeid') || crypto.randomUUID(),
        ...(title ? { hyperlinkTooltip: title } : {}) } : undefined
    }
    if (['p', 'div'].includes(tag) && stream && !/[\r\n]$/.test(stream)) append({ text: '\n', ...link })
    for (const child of Array.from(element.childNodes)) walk(child, marks, link)
  }
  walk(root, base)
  // Only a single destination covering every character can also describe the whole cell.
  const first = runs[0] ?? images[0]?.link
  const hyperlink = typeof first?.hyperlink === 'string'
    && runs.every(run => run.hyperlink === first.hyperlink && run.hyperlinkId === first.hyperlinkId && run.hyperlinkTooltip === first.hyperlinkTooltip)
    && images.every(({ link }) => link && link.hyperlink === first.hyperlink && link.hyperlinkId === first.hyperlinkId
      && link.hyperlinkTooltip === first.hyperlinkTooltip) ? first.hyperlink : null
  return { text: runs.map(run => String(run.text)).join(''), runs, hyperlink, stream, images }
}
// Excel alignment padding can split one formatted number into multiple
// text runs. Only collapse it after the locale parser recognizes the format.
function spacedExcelNumber(element: Element, text: string, region: string) {
  if (!text.includes('\u00a0') || element.hasAttribute('x:str') || element.hasAttribute('data-office-value')
    || element.hasAttribute('data-office-formula') || element.querySelector('a,img,br')) return
  const padded = Array.from(element.querySelectorAll('span[style]')).some(span =>
    cssDeclarations(span.getAttribute('style') ?? '')['mso-spacerun']?.trim().toLowerCase() === 'yes')
  if (!padded) return
  const cleaned = text.replace(/\u00a0/g, '').trim()
  const locale = element.closest('[lang]')?.getAttribute('lang') || region
  const parsed = parseNumber(cleaned, { locale })
  if (parsed?.z && Number.isFinite(parsed.v)) return { text: cleaned, value: parsed.v, format: parsed.z }
}

function htmlTypedValue(element: Element, text: string, region: string): { value?: CellScalar; dataType?: string; formula?: string } {
  const ownValue = element.getAttribute('data-office-value'), numeric = element.getAttribute('x:num')
  if (ownValue !== null) {
    let parsed: unknown
    try { parsed = JSON.parse(ownValue) } catch { throw new TypeError('剪贴板 HTML 的单元格原始值无效。') }
    if (parsed !== null && typeof parsed !== 'string' && typeof parsed !== 'number' && typeof parsed !== 'boolean'
      || typeof parsed === 'number' && !Number.isFinite(parsed)) throw new TypeError('剪贴板 HTML 的单元格类型无效。')
    return { value: parsed, dataType: element.getAttribute('data-office-value-type') ?? undefined,
      formula: element.getAttribute('data-office-formula') ?? undefined }
  }
  const forcedText = element.getAttribute('x:str')
  if (forcedText !== null) return { value: forcedText || text, dataType: 'force_string' }
  if (numeric !== null) {
    const raw = numeric.trim()
    const locale = element.closest('[lang]')?.getAttribute('lang') || region
    const value = raw ? /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(raw) ? Number(raw) : NaN
      : parseNumber(text, { locale })?.v
    if (value !== undefined && Number.isFinite(value)) return { value, dataType: 'number' }
  }
  return { formula: element.getAttribute('data-office-formula') ?? undefined }
}

/** HTML is parsed in an inert document. The returned cells, runs, merges and widths are the model input. */
export function parseSheetClipboardHtml(html: string, expectedClipboardId?: string, region = 'zh-CN'): SheetClipboardSnapshot | undefined {
  if (!html.trim()) return undefined
  assertSheetClipboardBytes(html)
  if (typeof DOMParser === 'undefined') throw new Error('当前环境缺少 HTML 剪贴板解析器。')
  const parsed = new DOMParser().parseFromString(html, 'text/html'), table = parsed.querySelector('table')
  if (parsed.querySelector('svg,canvas,video,audio,object,embed')) throw new Error('剪贴板包含尚未接入的绘图或附件资源，未修改目标区域。')
  if (table && Array.from(parsed.querySelectorAll('img')).some(image => !table.contains(image))) throw new Error('剪贴板图片位于表格区域外，无法确定其单元格位置。')
  const portable = table?.getAttribute('data-office-clipboard-model')
  if (table && portable !== null && portable !== undefined
    && (expectedClipboardId === undefined || expectedClipboardId === table.getAttribute('data-office-clipboard-id'))) {
    return parsePortableSheetClipboard(portable, table.getAttribute('data-office-clipboard-id'))
  }
  const styles = clipboardStyles(parsed)
  const rows = table ? Array.from((table as HTMLTableElement).rows) : []
  const sectionEnds = new Map<Element, number>()
  rows.forEach((row, index) => { if (row.parentElement) sectionEnds.set(row.parentElement, index + 1) })
  const cells: Record<string, SpreadsheetCell> = Object.create(null), merges: SheetClipboardSnapshot['merges'] = [], occupied = new Map<string, SpreadsheetCell>()
  let rowCount = Math.max(1, rows.length), columnCount = 1
  const pendingLeftEdges: Array<() => void> = []
  const elementStyle = (element: Element, parent?: Record<string, string>) => clipboardElementStyle(styles, element, parent)
  const tableStyle = table ? elementStyle(table) : undefined
  const append = (element: Element, row: number, col: number, rowStyle?: Record<string, string>, rowSpan = 1, colSpan = 1): SpreadsheetCell => {
    const initial = toExcelCellView({ id: cellKey(row, col), row, col, value: null, formula: null, display: '', style: defaultCellStyle() })
    const sourceView = styleView(elementStyle(element, rowStyle), initial)
    // Keep only the segments not already drawn by the upper or left neighbour.
    // The Canvas falls back to the master for unspecified merged edges. An
    // explicit null on a follower suppresses that fallback for one segment.
    const border = sourceView.border
    const resolveSegments = (side: 'top' | 'left', length: number) => {
      const edge = border?.[side]
      if (!border || !edge) return
      const horizontal = side === 'top'
      const covered = (index: number) => horizontal
        ? !!occupied.get(cellKey(row - 1, col + index))?.style.border?.bottom
        : !!occupied.get(cellKey(row + index, col - 1))?.style.border?.right
      const first = covered(0)
      if (first) delete border[side]
      if (length < 2) return
      const finish = () => {
        for (let index = 1; index < length; index++) {
          if (covered(index) === first) continue
          const r = horizontal ? row : row + index, c = horizontal ? col + index : col
          const follower = cells[cellKey(r, c)] ??= createCell(r, c, null)
          setSheetCellStyleProperties(follower, { border: { ...follower.style.border, [side]: first ? edge : null } })
        }
      }
      // A later row can supply the right border of the adjoining cell.
      if (horizontal) finish()
      else pendingLeftEdges.push(finish)
    }
    if (row > 0) resolveSegments('top', colSpan)
    if (col > 0) resolveSegments('left', rowSpan)
    const inline = inlineHtmlRuns(element, sourceView, styles)
    const textFormat = !!sourceView.rawNumberFormat && isSheetTextNumberFormat(sourceView.rawNumberFormat)
    const spaced = textFormat ? undefined : spacedExcelNumber(element, inline.text, region)
    if (spaced) {
      inline.text = spaced.text
      if (!sourceView.rawNumberFormat || sourceView.rawNumberFormat === 'General') sourceView.rawNumberFormat = spaced.format
    }
    const typed = htmlTypedValue(element, inline.text, region)
    if (textFormat && typed.value === undefined && !typed.formula) {
      typed.value = inline.text
      typed.dataType = 'force_string'
    }
    if (spaced && typed.value === undefined && !element.hasAttribute('x:num')) {
      typed.value = spaced.value
      typed.dataType = 'number'
    }
    sourceView.value = typed.value === undefined ? inline.text : typed.value === null ? '' : String(typed.value)
    sourceView.rawValue = typed.value === undefined ? inline.text : typed.value
    sourceView.dataType = typed.dataType ?? 'text'; sourceView.formula = typed.formula
    sourceView.richText = !typed.formula && typeof typed.value !== 'number'
      && (inline.runs.length > 1 || inline.hyperlink || element.querySelector('b,strong,i,em,u,s,strike,del,sup,sub,span,a,[style],[class],[id]')) ? inline.runs : null
    sourceView.hyperlink = inline.hyperlink
    sourceView.displayValue = inline.text
    const cell = applyExcelCellView({ row, col }, sourceView)
    if (inline.images.length) {
      const drawings: Record<string, UniverSheetImageDrawing> = {}, customBlocks: Array<{ startIndex: number; blockId: string; blockType: number }> = []
      for (const { image, startIndex } of inline.images) {
        const source = image.getAttribute('src') ?? ''
        if (!/^data:/i.test(source)) throw new SheetImageSourceNeedsPreparationError()
        const id = crypto.randomUUID(), resource = sheetImageResourceFromDataUrl(source, image.getAttribute('title') || 'clipboard-image')
        const picture = normalizeSheetCellImage({ id, resource, title: image.getAttribute('title') ?? '', altText: image.getAttribute('alt') ?? '',
          metadata: { clipboardHtmlImage: { width: image.getAttribute('width'), height: image.getAttribute('height'), style: image.getAttribute('style') ?? '',
            originalSource: image.getAttribute('data-office-original-image-source') ?? source } } })
        const properties = elementStyle(image)
        const requestedWidth = cssPixels(properties.width ?? image.getAttribute('width')), requestedHeight = cssPixels(properties.height ?? image.getAttribute('height'))
        const width = requestedWidth ?? (requestedHeight ? requestedHeight * resource.width / resource.height : resource.width)
        const height = requestedHeight ?? (requestedWidth ? requestedWidth * resource.height / resource.width : resource.height)
        if (!(width > 0 && height > 0 && width <= 100_000 && height <= 100_000)) throw new RangeError('剪贴板图片显示尺寸无效。')
        drawings[id] = { drawingId: id, drawingType: 0, source: resource.source, imageSourceType: 'BASE64', title: picture.title,
          description: picture.altText, layoutType: 0, transform: { left: 0, top: 0, width, height }, officeSheetImage: picture }
        customBlocks.push({ startIndex, blockId: id, blockType: 0 })
      }
      const customRanges = inline.images.flatMap(({ startIndex, link }) => link ? [{ startIndex, endIndex: startIndex,
        rangeType: 0, rangeId: link.hyperlinkId, properties: { url: link.hyperlink,
          ...(link.hyperlinkTooltip ? { tooltip: link.hyperlinkTooltip } : {}) } }] : [])
      const publicBody = { id: `clipboard-body-${crypto.randomUUID()}`, body: { dataStream: `${inline.stream}\r\n`, customBlocks, ...(customRanges.length ? { customRanges } : {}),
        paragraphs: [{ startIndex: inline.stream.length }], sectionBreaks: [{ startIndex: inline.stream.length + 1 }] }, drawings, drawingsOrder: Object.keys(drawings) }
      synchronizeSheetCellBodyTextStyles(publicBody, cell.richText)
      applySheetPublicCellBody(cell, publicBody)
    }
    const tooltip = inline.hyperlink && (inline.runs[0]?.hyperlinkTooltip ?? inline.images[0]?.link?.hyperlinkTooltip)
    cell.metadata = { ...cell.metadata, ...(typeof tooltip === 'string' && tooltip ? { hyperlinkTooltip: tooltip } : {}), clipboardHtml: element.innerHTML,
      clipboardHtmlOriginal: element.getAttribute('data-office-original-html') ?? element.innerHTML }
    cell.style.metadata = { ...cell.style.metadata, clipboardCss: element.getAttribute('style') ?? '' }
    cells[cell.id] = cell
    return cell
  }
  if (!table) append(parsed.body, 0, 0)
  else for (const [row, element] of rows.entries()) {
    const rowStyle = elementStyle(element, tableStyle)
    let col = 0
    for (const cell of Array.from(element.cells)) {
      while (occupied.has(cellKey(row, col))) col++
      // Some DOM adapters clamp an explicit zero to 1. Only an authored
      // zero extends to the end of this row group, never an absent attribute.
      const throughGroup = cell.rowSpan === 0 || /^\+?0+$/.test(cell.getAttribute('rowspan')?.trim() ?? '')
      const rowSpan = throughGroup ? (sectionEnds.get(element.parentElement!) ?? rows.length) - row : cell.rowSpan
      const colSpan = cell.colSpan
      rowCount = Math.max(rowCount, row + rowSpan); columnCount = Math.max(columnCount, col + colSpan)
      assertSheetClipboardArea(rowCount, columnCount)
      // Any prior row span intersecting the rectangle also intersects its
      // first row. Reject ambiguous input before overwriting an existing owner.
      for (let c = col + 1; c < col + colSpan; c++) {
        if (occupied.has(cellKey(row, c))) throw new TypeError('剪贴板表格中的跨行和跨列区域重叠，未修改目标区域。')
      }
      const ignored = colSpan > 1 && cssDeclarations(clipboardRuleText(cell.getAttribute('style') ?? ''))['mso-ignore']
        ?.toLowerCase().split(/[,\s]+/).includes('colspan')
      const mergedWidth = ignored ? 1 : colSpan
      const current = append(cell, row, col, rowStyle, rowSpan, mergedWidth)
      if (rowSpan > 1 || mergedWidth > 1) merges.push({ startRow: row, endRow: row + rowSpan - 1, startCol: col, endCol: col + mergedWidth - 1 })
      for (let r = row; r < row + rowSpan; r++) for (let c = col; c < col + colSpan; c++) {
        const key = cellKey(r, c)
        // Excel text overflow occupies columns without merging them. The
        // trailing cells inherit formatting only, never the value or link.
        if (ignored && c > col) {
          const follower = createCell(r, c, null)
          follower.style = structuredClone(current.style)
          if (current.authoredStyle) follower.authoredStyle = structuredClone(current.authoredStyle)
          occupied.set(key, cells[key] = follower)
        } else occupied.set(key, current)
      }
      col += colSpan
    }
  }
  for (const finish of pendingLeftEdges) finish()
  const widths = Array.from({ length: columnCount }, () => 96)
  let column = 0
  for (const element of Array.from(table?.querySelectorAll('col') ?? [])) {
    if (element.closest('table') !== table) continue
    const width = cssPixels(elementStyle(element).width ?? element.getAttribute('width'))
    const span = Math.max(1, Number(element.getAttribute('span')) || 1)
    for (let offset = 0; offset < span && column < columnCount; offset++, column++) if (width !== undefined) widths[column] = width
  }
  const snapshot: SheetClipboardSnapshot = { version: 1, id: crypto.randomUUID(), copyType: SheetCopyTypes.Copy, formulaOnly: false,
    rows: Array.from({ length: rowCount }, (_, index) => index), columns: Array.from({ length: columnCount }, (_, index) => index),
    cells, merges, columnWidths: widths, externalFormat: 'html' }
  assertSheetClipboardSnapshot(snapshot)
  return snapshot
}
