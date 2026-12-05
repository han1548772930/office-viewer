/** An imported alias binds to the actual source header. Null explicitly marks an unmapped Word field. */
export interface DocumentMailMergeFieldMapping { name: string; column: string | null }
export interface DocumentMailMergeNativeFieldMapping { mappedName?: string; column: number | null }

// MS-OI29500 2.1.369 (17.14.15): Word reads these ODSO slots by position.
// Also read explicit OOXML mappedName/column pairs in sparse, named tables.
const wordFieldNames = ['Unique', 'Courtesy Title', 'First Name', 'Middle Name', 'Last Name', 'Suffix', 'Nickname',
  'Job Title', 'Company', 'Address 1', 'Address 2', 'City', 'State', 'Postal Code', 'Country or Region',
  'Business Phone', 'Business Fax', 'Home Phone', 'Home Fax', 'Email Address', 'Web Page', 'Spouse Courtesy Title',
  'Spouse First Name', 'Spouse Middle Name', 'Spouse Last Name', 'Spouse Nickname', 'Ruby First Name', 'Ruby Last Name',
  'Address 3', 'Department'] as const
const maxAliases = 1024

export function documentMailMergeMappedFieldKey(value: string): string {
  return value.normalize('NFC').replace(/[\s_-]+/gu, '').toLocaleLowerCase('en-US')
}

export function normalizeDocumentMailMergeFieldMappings(input: unknown, fields: readonly string[]): DocumentMailMergeFieldMapping[] | undefined {
  if (input === undefined) return
  if (!Array.isArray(input) || input.length > maxAliases) throw new RangeError('邮件合并字段映射超过预算。')
  const columns = new Map(fields.map(name => [name.toLocaleLowerCase('en-US'), name])), keys = new Set<string>()
  const result = Array.from(input, (entry): DocumentMailMergeFieldMapping => {
    if (!entry || typeof entry !== 'object' || typeof entry.name !== 'string' || entry.name.length > 256 || /\p{Cc}/u.test(entry.name)) {
      throw new TypeError('合并字段映射名称无效。')
    }
    const name = entry.name.trim(), key = documentMailMergeMappedFieldKey(name)
    if (!key || keys.has(key)) throw new TypeError('合并字段映射名称为空或重复。')
    keys.add(key)
    const column = entry.column === null ? null : typeof entry.column === 'string' ? columns.get(entry.column.toLocaleLowerCase('en-US')) : undefined
    if (column === undefined) throw new RangeError(`合并字段映射的来源列不存在：${name}`)
    return { name, column }
  })
  return result.length ? result : undefined
}

/** Bind against the loaded header order; the original native XML remains
 * attached to the template and is never rewritten during field evaluation. */
export function bindDocumentMailMergeFieldMappings(mappings: readonly DocumentMailMergeNativeFieldMapping[],
  fields: readonly string[]): DocumentMailMergeFieldMapping[] | undefined {
  const wordOrdered = mappings.length === wordFieldNames.length || !mappings.some(mapping => mapping.mappedName)
  const bound = new Map<string, DocumentMailMergeFieldMapping>()
  const add = (name: string, column: string | null) => {
    const key = documentMailMergeMappedFieldKey(name), prior = bound.get(key)
    if (prior && prior.column !== column) throw new RangeError(`原生邮件合并字段映射有冲突：${name}`)
    if (!prior) bound.set(key, { name, column })
  }
  for (const [index, mapping] of mappings.entries()) {
    const name = wordOrdered ? wordFieldNames[index] : mapping.mappedName
    if (!name) continue
    // ISO 29500-1 §17.14.6: absent or out-of-range mapped columns use column 0.
    const column = mapping.column === null ? null : fields[mapping.column] ?? fields[0]
    if (column === undefined) throw new RangeError('原生邮件合并字段映射缺少来源列。')
    add(name, column)
  }
  return normalizeDocumentMailMergeFieldMappings([...bound.values()], fields)
}
