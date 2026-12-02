import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { runText } from '../model/document-model'
import { documentTextFieldParagraphs, documentTextFieldRanges } from '../model/document-text-fields'
import { documentTocInstructionTokens } from './document-toc-instructions'
import type { DocumentTocHeading, DocumentTocOptions } from './document-toc'

export interface DocumentTocSources {
  headings?: boolean
  outline?: boolean
  styleMappings?: Array<{ style: string; level: number }>
  tc?: { identifier?: string; minimumLevel?: number; maximumLevel?: number }
}
const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const outlineLevel = (value: unknown): value is number => Number.isInteger(value) && Number(value) >= 1 && Number(value) <= 9

export function normalizeDocumentTocSources(value: DocumentTocSources): DocumentTocSources {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['headings', 'outline', 'styleMappings', 'tc'].includes(key))) throw new TypeError('目录条目来源无效。')
  for (const key of ['headings', 'outline'] as const) if (value[key] !== undefined && typeof value[key] !== 'boolean') throw new TypeError('目录标题来源开关无效。')
  const styles = value.styleMappings
  if (styles !== undefined && (!Array.isArray(styles) || styles.length > 1000 || styles.some(item => !item || typeof item.style !== 'string' || !item.style.trim() || item.style.length > 4096 || !outlineLevel(item.level)))) throw new TypeError('目录样式名称和级别映射无效。')
  const tc = value.tc
  if (tc !== undefined && (!tc || typeof tc !== 'object' || Array.isArray(tc) || Object.keys(tc).some(key => !['identifier', 'minimumLevel', 'maximumLevel'].includes(key))
    || tc.identifier !== undefined && (typeof tc.identifier !== 'string' || !tc.identifier.trim() || tc.identifier.length > 256)
    || tc.minimumLevel !== undefined && !outlineLevel(tc.minimumLevel) || tc.maximumLevel !== undefined && !outlineLevel(tc.maximumLevel)
    || (tc.minimumLevel ?? 1) > (tc.maximumLevel ?? 9))) throw new TypeError('目录 TC 条目标识或级别范围无效。')
  const duplicates = new Map<string, number>()
  for (const item of styles ?? []) { const key = item.style.trim().toLowerCase(), previous = duplicates.get(key); if (previous !== undefined && previous !== item.level) throw new TypeError('同一目录样式不能映射到不同级别。'); duplicates.set(key, item.level) }
  return { ...value, ...(styles ? { styleMappings: styles.map(item => ({ style: item.style.trim(), level: item.level })) } : {}), ...(tc ? { tc: { ...tc } } : {}) }
}

function paragraphStyleNames(model: DocumentModel, block: DocumentBlock): string[] {
  const source = record(block.metadata.source), details = record(source.details), style = record(details.style), mark = record(details.paragraphMarkSourceFormat), format = record(details.sourceFormat),
    names = [block.metadata.namedStyleType, block.metadata.paragraphStyleName, block.metadata.paragraphStyleId, details.styleName, details.styleId, style.styleName, style.styleId,
      mark.paragraphStyleName, mark.paragraphStyleId, format.paragraphStyleName, format.paragraphStyleId, record(block.metadata.style).styleId].filter((value): value is string => typeof value === 'string' && !!value.trim())
  const registry = record(model.metadata?.officeParagraphStyleNames)
  for (const id of [...names]) { const name = registry[id]; if (typeof name === 'string') names.push(name) }
  const retained = record(model.metadata?.source), definitions = retained.paragraphStyles ?? record(retained.metadata).paragraphStyles
  for (const raw of Array.isArray(definitions) ? definitions : []) {
    const item = record(raw), id = item.id ?? item.styleId, name = item.name ?? item.styleName
    if (typeof id === 'string' && names.includes(id) && typeof name === 'string') names.push(name)
  }
  if (block.type === 'heading') names.push(`Heading ${block.level}`, `heading${block.level}`, `标题 ${block.level}`, `标题${block.level}`)
  return names.map(name => name.trim().toLowerCase())
}

export interface DocumentTocTcEntry { text: string; level: number; identifier: string; hidePageNumber: boolean }
export function documentTocTcEntry(instruction: string): DocumentTocTcEntry | undefined {
  const tokens = documentTocInstructionTokens(instruction)
  if (!tokens || tokens[0]?.toUpperCase() !== 'TC' || !tokens[1] || tokens[1].startsWith('\\')) return undefined
  const result: DocumentTocTcEntry = { text: tokens[1], level: 1, identifier: 'C', hidePageNumber: false }
  for (let index = 2; index < tokens.length; index++) {
    const key = tokens[index]!.toLowerCase()
    if (key === '\\n') { result.hidePageNumber = true; continue }
    if (key === '\\f' || key === '\\l') {
      const value = tokens[++index]
      if (!value || value.startsWith('\\')) return undefined
      if (key === '\\f') result.identifier = value
      else { const level = Number(value); if (!outlineLevel(level)) return undefined; result.level = level }
      continue
    }
    return undefined
  }
  return result.text.trim() ? result : undefined
}

/** Source order is the same flattened body order used by fields, bookmarks
 * and the Canvas model. Multiple TC fields in one paragraph keep distinct IDs. */
export function collectDocumentTocSourceHeadings(model: DocumentModel, options: DocumentTocOptions): DocumentTocHeading[] {
  const sources = options.sources ?? {}, styles = new Map((sources.styleMappings ?? []).map(item => [item.style.toLowerCase(), item.level])),
    fields = sources.tc ? documentTextFieldRanges(model).filter(range => range.field.field.toUpperCase() === 'TC' && record(range.field.metadata?.source).nestedInInstruction !== true) : [],
    seen = new Set<string>(), output: DocumentTocHeading[] = []
  const fieldsByParagraph = new Map<string, typeof fields>()
  for (const field of fields) { const values = fieldsByParagraph.get(field.block.id) ?? []; values.push(field); fieldsByParagraph.set(field.block.id, values) }
  for (const { block } of documentTextFieldParagraphs(model)) {
    if (block.metadata.documentToc || !block.id) continue
    let level = paragraphStyleNames(model, block).map(name => styles.get(name)).find(value => value !== undefined)
    if (level === undefined && sources.headings !== false && block.type === 'heading' && outlineLevel(block.level) && block.level >= (options.minimumLevel ?? 1) && block.level <= options.levels) level = block.level
    if (level === undefined && sources.outline) {
      const raw = record(record(block.metadata.source).details), outline = record(raw.style).outlineLevel ?? record(block.metadata.style).outlineLevel
      if (Number.isInteger(outline) && Number(outline) >= 0 && Number(outline) < options.levels && Number(outline) + 1 >= (options.minimumLevel ?? 1)) level = Number(outline) + 1
    }
    const text = runText(block.runs).replace(/[\r\n\t]/g, ' ').trim(), prefix = typeof block.metadata.listLabel === 'string' ? block.metadata.listLabel.trim() : ''
    if (level !== undefined && text && !seen.has(block.id)) { seen.add(block.id); output.push({ id: block.id, text: prefix ? `${prefix} ${text}` : text, level }) }
    for (const range of fieldsByParagraph.get(block.id) ?? []) {
      const entry = documentTocTcEntry(range.field.instruction ?? ''), tc = sources.tc!
      if (!entry || tc.identifier !== undefined && entry.identifier.toLowerCase() !== tc.identifier.toLowerCase() || entry.level < (tc.minimumLevel ?? 1) || entry.level > (tc.maximumLevel ?? 9) || seen.has(range.field.id)) continue
      seen.add(range.field.id)
      output.push({ id: range.field.id, text: entry.text.replace(/[\r\n\t]/g, ' ').trim(), level: entry.level,
        paragraphId: block.id, sourceFieldId: range.field.id, sourceOffset: range.field.startOffset, ...(entry.hidePageNumber ? { hidePageNumber: true } : {}) })
    }
  }
  return output
}
