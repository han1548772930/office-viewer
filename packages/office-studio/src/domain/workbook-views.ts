/** Preserved native Excel window settings. Sheet indexes inside sourceXml refer
 * to sheetIds, so reordering/renaming a sheet cannot redirect another window. */
export interface NativeWorkbookViews { version: 1; sourceXml: string; sheetIds: string[] }

export function normalizeNativeWorkbookViews(input: unknown): NativeWorkbookViews {
  if (!input || typeof input !== 'object' || Array.isArray(input)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(input))
    || Object.getOwnPropertySymbols(input).length
    || Object.values(Object.getOwnPropertyDescriptors(input)).some(field => !field.enumerable || !('value' in field))) {
    throw new TypeError('工作簿窗口来源必须是普通数据对象。')
  }
  const value = input as Record<string, unknown>
  if (value.version !== 1 || Object.keys(value).some(key => !['version', 'sourceXml', 'sheetIds'].includes(key))
    || typeof value.sourceXml !== 'string' || !value.sourceXml.trim() || value.sourceXml.length > 256 * 1024
    || !Array.isArray(value.sheetIds) || value.sheetIds.length === 0 || value.sheetIds.length > 65_536) {
    throw new TypeError('工作簿窗口来源无效。')
  }
  let bytes = value.sourceXml.length * 2
  const sheetIds: string[] = [], seen = new Set<string>()
  for (let index = 0; index < value.sheetIds.length; index++) {
    const field = Object.getOwnPropertyDescriptor(value.sheetIds, index), id = field && 'value' in field ? field.value : undefined
    if (typeof id !== 'string' || !id || id.length > 4096 || seen.has(id)) throw new TypeError('工作簿窗口的工作表身份无效。')
    bytes += id.length * 2
    if (bytes > 2 * 1024 * 1024) throw new RangeError('工作簿窗口来源超过预算。')
    seen.add(id); sheetIds.push(id)
  }
  return { version: 1, sourceXml: value.sourceXml, sheetIds }
}

/** Parser DTOs bind names once; persistent snapshots always store stable IDs. */
export function bindImportedWorkbookViews(input: unknown, sheets: readonly { id: string; name: string }[]): NativeWorkbookViews {
  const source = normalizeNativeWorkbookViews(input), ids = new Map(sheets.map(sheet => [sheet.name, sheet.id]))
  return { ...source, sheetIds: source.sheetIds.map(name => {
    const id = ids.get(name)
    if (!id) throw new Error(`工作簿窗口引用的工作表不存在：${name}`)
    return id
  }) }
}
