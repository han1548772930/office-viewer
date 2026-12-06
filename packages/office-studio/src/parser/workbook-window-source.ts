import { normalizeNativeWorkbookViews, normalizeNativeWorkbookWindows, type NativeWorkbookViews, type NativeWorkbookWindow } from '../domain/workbook-views.ts'

const mainNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const strictNamespace = 'http://purl.oclc.org/ooxml/spreadsheetml/main'
const defaultSource = '<bookViews xmlns="' + mainNamespace + '"><workbookView/></bookViews>'

/** Native readers now supply typed windows. Older snapshots retained only XML. */
function legacyWindowSettings(source: NativeWorkbookViews): NativeWorkbookWindow[] {
  if (typeof DOMParser === 'undefined') throw new Error('此工作簿窗口需要在支持 XML 的环境中重新打开。')
  if (/<!DOCTYPE/i.test(source.sourceXml)) throw new TypeError('工作簿窗口来源不允许文档类型声明。')
  const doc = new DOMParser().parseFromString(source.sourceXml, 'application/xml'), root = doc.documentElement
  if (!root || root.localName !== 'bookViews' || ![mainNamespace, strictNamespace, null].includes(root.namespaceURI)) {
    throw new TypeError('工作簿窗口 XML 无效。')
  }
  const windows = Array.from(root.children).filter(node => node.localName === 'workbookView' && node.namespaceURI === root.namespaceURI)
  return normalizeNativeWorkbookWindows(windows.map((element, sourceIndex) => {
    const result: Record<string, unknown> = { sourceIndex }
    for (const [attribute, field] of [['activeTab', 'activeSheetId'], ['firstSheet', 'firstSheetId']] as const) {
      const value = element.getAttribute(attribute) ?? '0'
      if (!/^\d+$/.test(value)) throw new TypeError('工作簿窗口的工作表索引无效。')
      result[field] = source.sheetIds[Number(value)]
    }
    for (const key of ['xWindow', 'yWindow', 'windowWidth', 'windowHeight', 'tabRatio']) {
      const value = element.getAttribute(key)
      if (value !== null) {
        if (!/^-?\d+$/.test(value)) throw new TypeError('工作簿窗口的坐标或尺寸无效。')
        result[key] = Number(value)
      }
    }
    for (const key of ['minimized', 'showSheetTabs', 'showHorizontalScroll', 'showVerticalScroll', 'autoFilterDateGrouping']) {
      const value = element.getAttribute(key)
      if (value !== null) {
        if (!['0', '1', 'true', 'false'].includes(value)) throw new TypeError('工作簿窗口标志无效。')
        result[key] = value === '1' || value === 'true'
      }
    }
    const visibility = element.getAttribute('visibility')
    if (visibility !== null) result.visibility = visibility
    return result
  }))
}

export function workbookWindowSource(stored: unknown, sheetIds: readonly string[], activeSheetId: string): NativeWorkbookViews & { windows: NativeWorkbookWindow[] } {
  if (stored !== undefined) {
    const source = normalizeNativeWorkbookViews(stored)
    const windows = source.windows ?? legacyWindowSettings(source)
    windows[0] = { ...windows[0], activeSheetId }
    return { ...source, windows }
  }
  return { version: 1, sourceXml: defaultSource, sheetIds: [...sheetIds],
    windows: [{ sourceIndex: 0, activeSheetId, firstSheetId: sheetIds[0], xWindow: 0, yWindow: 0, windowWidth: 24000, windowHeight: 12000 }] }
}
