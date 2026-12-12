import { normalizeNativeWorkbookViews, normalizeNativeWorkbookWindows, type NativeWorkbookViews, type NativeWorkbookWindow, type NativeWindowSheetView } from '../domain/workbook-views.ts'
import { DOMParser as XmlParser } from '@xmldom/xmldom'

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

export function readWindowSheetView(window: NativeWorkbookWindow, sheetId: string, source: unknown): NativeWindowSheetView | undefined {
  const authored = window.sheetViews?.find(view => view.sheetId === sheetId)
  const sourceIndex = window.sourceIndex
  if (sourceIndex === undefined || typeof source !== 'string' || source.length > 256 * 1024 || /<!DOCTYPE|<!ENTITY/i.test(source)) return authored
  try {
    const root = new XmlParser({ onError: (_level, message) => { throw new Error(message) } }).parseFromString(source, 'application/xml').documentElement
    if (!root || root.localName !== 'sheetViews' || ![mainNamespace, strictNamespace, null].includes(root.namespaceURI)) return authored
    const views = root.getElementsByTagNameNS(root.namespaceURI, 'sheetView')
    for (let index = 0; index < views.length; index++) {
      const view = views.item(index)!
      if (Number(view.getAttribute('workbookViewId')) !== sourceIndex) continue
      const zoom = Number(view.getAttribute('zoomScale')), fit = view.getAttribute('zoomToFit')
      const pane = view.getElementsByTagNameNS(root.namespaceURI, 'pane').item(0)?.getAttribute('activePane') || 'topLeft'
      const selections = view.getElementsByTagNameNS(root.namespaceURI, 'selection')
      let selection: ReturnType<typeof selections.item> = null
      for (let child = 0; child < selections.length; child++) {
        const candidate = selections.item(child)!
        if ((candidate.getAttribute('pane') || 'topLeft') === pane) { selection = candidate; break }
      }
      const zoomState: NativeWindowSheetView = { sheetId,
        ...(Number.isInteger(zoom) && zoom >= 10 && zoom <= 400 ? { zoomPercent: zoom } : {}),
        ...(fit === '0' || fit === 'false' ? { zoomToFit: false } : fit === '1' || fit === 'true' ? { zoomToFit: true } : {}) }
      // A manually saved selection replaces both coordinates. A zoom-only override keeps the native selection.
      if (!selection || authored?.activeCell || authored?.ranges) return { ...zoomState, ...authored }
      const cell = selection.getAttribute('activeCell')?.trim(), ranges = selection.getAttribute('sqref')?.trim().split(/\s+/)
      const address = (value: string) => value.replace(/\$([A-Za-z]+|[0-9]+)/g, '$1').toUpperCase()
      try {
        return normalizeNativeWorkbookWindows([{}, { sheetViews: [{ ...zoomState,
          ...(cell ? { activeCell: address(cell) } : {}), ...(ranges?.[0] ? { ranges: ranges.map(address) } : {}), ...authored,
        }] }])[1]?.sheetViews?.[0]
      } catch { return { ...zoomState, ...authored } }
    }
  } catch { /* This source remains available to the native writer. */ }
  return authored
}
