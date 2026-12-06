/** Preserved native Excel window settings. Sheet indexes inside sourceXml refer
 * to sheetIds, so reordering/renaming a sheet cannot redirect another window. */
export interface NativeWorkbookWindow {
  sourceIndex?: number
  activeSheetId?: string
  firstSheetId?: string
  xWindow?: number
  yWindow?: number
  windowWidth?: number
  windowHeight?: number
  tabRatio?: number
  visibility?: 'visible' | 'hidden' | 'veryHidden'
  minimized?: boolean
  showSheetTabs?: boolean
  showHorizontalScroll?: boolean
  showVerticalScroll?: boolean
  autoFilterDateGrouping?: boolean
  sheetViews?: NativeWindowSheetView[]
}

export interface NativeWindowSheetView {
  sheetId: string
  zoomPercent?: number
  zoomToFit?: boolean
  activeCell?: string
  ranges?: string[]
}

export interface NativeWorkbookViews {
  version: 1
  sourceXml: string
  sheetIds: string[]
  windows?: NativeWorkbookWindow[]
}

export const NATIVE_WORKBOOK_WINDOW_LIMIT = 256
const signedFields = ['xWindow', 'yWindow'] as const
const unsignedFields = ['windowWidth', 'windowHeight', 'tabRatio'] as const
const flags = ['minimized', 'showSheetTabs', 'showHorizontalScroll', 'showVerticalScroll', 'autoFilterDateGrouping'] as const
const sheetFields = ['activeSheetId', 'firstSheetId'] as const
const windowFields = new Set(['sourceIndex', 'visibility', 'sheetViews', ...signedFields, ...unsignedFields, ...flags, ...sheetFields])

function windowCell(value: unknown): string {
  if (typeof value !== 'string' || !/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(value)) throw new TypeError('窗口选区地址无效。')
  const index = value.search(/\d/)
  let column = 0
  for (const letter of value.slice(0, index)) column = column * 26 + letter.charCodeAt(0) - 64
  if (column > 16384 || Number(value.slice(index)) > 1048576) throw new RangeError('窗口选区超出工作表。')
  return value
}

function windowSheetViews(input: unknown): NativeWindowSheetView[] {
  if (!Array.isArray(input) || input.length > 256) throw new RangeError('次窗口的工作表视图超过预算。')
  const ids = new Set<string>()
  return Array.from({ length: input.length }, (_, index) => {
    const descriptor = Object.getOwnPropertyDescriptor(input, index)
    const { sheetId, zoomPercent, zoomToFit, activeCell, ranges, ...rest } = workbookWindowRecord(descriptor && 'value' in descriptor ? descriptor.value : undefined)
    if (Object.keys(rest).length || typeof sheetId !== 'string' || !sheetId || sheetId.length > 4096 || ids.has(sheetId))
      throw new TypeError('次窗口工作表视图无效或重复。')
    ids.add(sheetId)
    const view: NativeWindowSheetView = { sheetId }
    if (zoomPercent !== undefined) {
      if (typeof zoomPercent !== 'number' || !Number.isSafeInteger(zoomPercent) || zoomPercent < 10 || zoomPercent > 400)
        throw new RangeError('次窗口缩放比例超出范围。')
      view.zoomPercent = zoomPercent
    }
    if (zoomToFit !== undefined) {
      if (typeof zoomToFit !== 'boolean') throw new TypeError('窗口缩放选项无效。')
      view.zoomToFit = zoomToFit
    }
    if (activeCell !== undefined) view.activeCell = windowCell(activeCell)
    if (ranges !== undefined) {
      if (!Array.isArray(ranges) || !ranges.length || ranges.length > 128) throw new RangeError('次窗口选区超出预算。')
      view.ranges = Array.from({ length: ranges.length }, (_, index) => {
        const property = Object.getOwnPropertyDescriptor(ranges, index)
        const item: unknown = property && 'value' in property ? property.value : undefined
        if (typeof item !== 'string' || item.length > 21) throw new TypeError('次窗口选区无效。')
        const parts = item.split(':')
        if (parts.length > 2) throw new TypeError('次窗口选区无效。')
        return parts.map(windowCell).join(':')
      })
    }
    return view
  })
}

function workbookWindowRecord(input: unknown): Record<string, unknown> {
  if (!input || typeof input !== 'object' || Array.isArray(input)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(input))
    || Object.getOwnPropertySymbols(input).length
    || Object.values(Object.getOwnPropertyDescriptors(input)).some(field => !field.enumerable || !('value' in field))) {
    throw new TypeError('工作簿窗口必须是普通数据对象。')
  }
  return input as Record<string, unknown>
}

export function normalizeNativeWorkbookWindows(input: unknown): NativeWorkbookWindow[] {
  if (!Array.isArray(input) || input.length < 1 || input.length > NATIVE_WORKBOOK_WINDOW_LIMIT) {
    throw new RangeError('工作簿窗口数量无效。')
  }
  const indices = new Set<number>(), result: NativeWorkbookWindow[] = []
  for (let index = 0; index < input.length; index++) {
    const descriptor = Object.getOwnPropertyDescriptor(input, index)
    const value = workbookWindowRecord(descriptor && 'value' in descriptor ? descriptor.value : undefined)
    if (Object.keys(value).some(key => !windowFields.has(key))) throw new TypeError('工作簿窗口包含未知设置。')
    const window: NativeWorkbookWindow = {}
    if (value.sourceIndex !== undefined) {
      const source = value.sourceIndex
      if (typeof source !== 'number' || !Number.isSafeInteger(source) || source < 0 || source >= NATIVE_WORKBOOK_WINDOW_LIMIT || indices.has(source)) {
        throw new RangeError('工作簿窗口来源索引无效或重复。')
      }
      indices.add(source)
      window.sourceIndex = source
    }
    for (const key of sheetFields) {
      const id = value[key]
      if (id === undefined) continue
      if (typeof id !== 'string' || !id || id.length > 4096) throw new TypeError('工作簿窗口的工作表标识无效。')
      window[key] = id
    }
    for (const key of [...signedFields, ...unsignedFields]) {
      const amount = value[key]
      if (amount === undefined) continue
      const signed = key === 'xWindow' || key === 'yWindow'
      if (typeof amount !== 'number' || !Number.isSafeInteger(amount) || amount < (signed ? -2147483648 : 0)
        || amount > (signed ? 2147483647 : 4294967295)) throw new RangeError('工作簿窗口的坐标或尺寸超限。')
      window[key] = amount
    }
    for (const key of flags) {
      const flag = value[key]
      if (flag === undefined) continue
      if (typeof flag !== 'boolean') throw new TypeError('工作簿窗口标志无效。')
      window[key] = flag
    }
    if (value.visibility !== undefined) {
      if (value.visibility !== 'visible' && value.visibility !== 'hidden' && value.visibility !== 'veryHidden') {
        throw new TypeError('工作簿窗口的可见状态无效。')
      }
      window.visibility = value.visibility
    }
    if (value.sheetViews !== undefined) {
      if (index === 0) throw new TypeError('主窗口视图随工作表单独保存。')
      window.sheetViews = windowSheetViews(value.sheetViews)
    }
    result.push(window)
  }
  return result
}

export function normalizeNativeWorkbookViews(input: unknown): NativeWorkbookViews {
  const value = workbookWindowRecord(input)
  if (value.version !== 1 || Object.keys(value).some(key => !['version', 'sourceXml', 'sheetIds', 'windows'].includes(key))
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
  return { version: 1, sourceXml: value.sourceXml, sheetIds,
    ...(value.windows === undefined ? {} : { windows: normalizeNativeWorkbookWindows(value.windows) }) }
}

/** Parser DTOs bind names once; persistent snapshots always store stable IDs. */
export function bindImportedWorkbookViews(input: unknown, sheets: readonly { id: string; name: string }[]): NativeWorkbookViews {
  const source = normalizeNativeWorkbookViews(input), ids = new Map(sheets.map(sheet => [sheet.name, sheet.id]))
  const bind = (name: string) => {
    const id = ids.get(name)
    if (!id) throw new Error(`工作簿窗口引用的工作表不存在：${name}`)
    return id
  }
  return { ...source, sheetIds: source.sheetIds.map(bind), ...(source.windows && { windows: source.windows.map(window => {
    const bound = { ...window }
    for (const key of sheetFields) if (window[key] !== undefined) bound[key] = bind(window[key])
    if (window.sheetViews) bound.sheetViews = window.sheetViews.map(view => ({ ...view, sheetId: bind(view.sheetId) }))
    return bound
  }) }) }
}
