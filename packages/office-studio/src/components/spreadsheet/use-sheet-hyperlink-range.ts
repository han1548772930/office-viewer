import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { SheetHyperlinkWorkbook } from '../../features/sheet-workbench/sheet-hyperlink.ts'
import { parseSheetHyperlinkTarget } from '../../features/sheet-workbench/sheet-hyperlink.ts'
import { hyperlinkRangeTarget } from '../../features/sheet-workbench/sheet-hyperlink-editor.ts'
import { sheetFormulaPickedAddress, type SheetFormulaReferenceCanvasState } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'

interface LinkRangePreview { display(id: string): boolean; close(): void }
interface LinkRangeHost {
  workbook(): SheetHyperlinkWorkbook | undefined
  displayed(): string
  readable(sheetId: string, range?: GridRange): boolean
  preview(lifecycle: { stop(): void; cancel(): void; busy(): boolean }): LinkRangePreview | undefined
}
interface Picker {
  id: number
  preview: LinkRangePreview
  accept(label: string, sheetId: string, range: GridRange): void
}

/** The working range belongs to the picker until it returns to the source editor. */
export function useSheetSingleRangePreview(host: LinkRangeHost, prefix = 'hyperlink-range') {
  const session = shallowRef<Picker>(), draft = ref(''), error = ref(''), composing = ref(false)
  let sequence = 0, closing = false
  const tabEpoch = ref(0)
  const open = computed(() => !!session.value)
  watch(composing, () => { tabEpoch.value++ }, { flush: 'sync' })
  function resolve() {
    const workbook = host.workbook(), text = draft.value.trim()
    if (!workbook || text.startsWith('#') || !/(?:^|!)\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/i.test(text)) return
    const result = parseSheetHyperlinkTarget(hyperlinkRangeTarget(text, host.displayed()), workbook)
    if (result?.type !== 'internal' || result.definedNameId || result.unitId) return
    const { startRow, startCol, endRow, endCol } = result.range
    const range = { startRow, endRow, startColumn: startCol, endColumn: endCol }
    if (host.readable(result.sheetId, range)) return { range, sheetId: result.sheetId, sheetName: result.sheetName }
  }
  function finish(accept = false) {
    const owner = session.value
    if (!owner || closing || accept && composing.value) return
    if (accept && !host.workbook()) accept = false
    const result = accept ? resolve() : undefined
    if (accept && !result) { error.value = '请选择一个可查看的工作表区域。'; return }
    closing = true
    try {
      owner.preview.close()
      if (result && host.workbook() && host.readable(result.sheetId, result.range)) {
        owner.accept(sheetFormulaPickedAddress(result.range, undefined, result.sheetName), result.sheetId, result.range)
      }
    } finally {
      session.value = undefined; draft.value = ''; error.value = ''; composing.value = false; closing = false
    }
  }
  function begin(initial: string, accept: Picker['accept']) {
    if (session.value || closing || !host.workbook()) return false
    const id = ++sequence
    const cancel = () => { if (session.value?.id === id) finish() }
    const preview = host.preview({ stop: cancel, cancel, busy: () => composing.value })
    if (!preview) return false
    draft.value = initial; error.value = ''; session.value = { id, preview, accept }
    return true
  }
  function display(id: string) {
    const owner = session.value
    if (!owner || composing.value || !host.readable(id)) return false
    const original = resolve()
    if (!owner.preview.display(id)) return false
    tabEpoch.value++
    error.value = ''
    if (original) draft.value = sheetFormulaPickedAddress(original.range, undefined, original.sheetName)
    return true
  }
  function update(value: string) {
    if (!session.value) return
    tabEpoch.value++; draft.value = value; error.value = ''
  }
  function pick(id: string, range: GridRange): void {
    const current = canvas.value
    if (current?.owner !== id || !current.canSelect?.(range)) return
    const sheet = host.workbook()?.sheets.find(item => item.id === host.displayed())
    if (sheet) {
      // Preview events within one drag must keep the same owner until pointerup.
      draft.value = sheetFormulaPickedAddress({ ...range, rangeType: 0 }, undefined, sheet.name); error.value = ''
    }
  }
  const canvas = computed<SheetFormulaReferenceCanvasState | undefined>(() => {
    const picker = session.value, sheetId = host.displayed()
    if (!picker || !host.workbook()) return
    const epoch = tabEpoch.value
    const owner = `${prefix}:${picker.id}:${epoch}:${sheetId}`, current = resolve()
    return { owner, replacing: 0, guides: current?.sheetId === sheetId ? [{ source: 0, range: current.range }] : [],
      canSelect: range => session.value === picker && epoch === tabEpoch.value && !closing && !composing.value && sheetId === host.displayed()
        && !!host.workbook() && host.readable(sheetId, range), onPreview: range => pick(owner, range) }
  })
  onScopeDispose(() => finish())
  return { open, draft, error, composing, canvas, begin, display, pick, finish, update }
}

export const useSheetHyperlinkRange = useSheetSingleRangePreview
