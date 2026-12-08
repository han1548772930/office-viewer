import { createApp, h, nextTick, ref, watch } from 'vue'
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { ConfigProvider, theme } from 'antdv-next'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice } from '../../src/api/facade.ts'
import { createBlankWorkbook, createBlankSheet, createCell } from '../../src/domain/model.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { createSheetPrintSettings } from '../../src/features/sheet-print/sheet-print-model.ts'
import { createSheetWatermark } from '../../src/features/sheet-watermark/sheet-watermark-model.ts'
import { SHEET_PRINT_COMMANDS } from '../../src/features/sheet-print/sheet-print-commands.ts'
import { getSheetPrintRuntimeSettings } from '../../src/api/sheet-print-editors.ts'
const original = createBlankWorkbook(); original.id = 'print-browser'; original.calculationMode = 'manual'; original.activeSheetId = original.sheets[0].id = 'data'
const sheet = original.sheets[0]; sheet.rowCount = 100; sheet.columnCount = 20; sheet.defaultRowHeight = 20; sheet.defaultColumnWidth = 60
for (let row = 0; row < 22; row++) for (let column = 0; column < 6; column++) { const cell = createCell(row, column, `R${row + 1}C${column + 1}`); cell.style.fill = row % 2 ? '#ecf2ff' : '#ffffff'; sheet.cells[`${row}:${column}`] = cell }
original.printSettings = createSheetPrintSettings(); original.printSettings.layout.pageSizeCustom = { w: 240, h: 200 }; original.printSettings.layout.margin = 'None'; original.printSettings.layout.freeze = []
original.printSettings.render.hAlign = 'Start'; original.watermark = createSheetWatermark('text', { content: 'Print 中文', fontSize: 14, opacity: .15 })
const fixtureOptions = new URLSearchParams(location.search)
if (fixtureOptions.has('invalidPrintArea')) {
  sheet.metadata = { ...sheet.metadata, printOfficeSource: { version: 1, baseline: {},
    native: { version: 1, nodes: {}, definedNames: { '_xlnm.Print_Area': 'Data!#REF!' } }, unresolved: ['SHEET_PRINT_NATIVE_DYNAMIC_AREA'] } }
}
if (fixtureOptions.has('limitedPrintArea')) original.printSettings.sheets = { data: { printAreas: [{ startRow: 0, endRow: 4, startCol: 0, endCol: 2 }] } }
if (fixtureOptions.has('twoFitSheets')) {
  sheet.name = 'Print Data'
  const peer = createBlankSheet('Print Peer'); peer.id = 'peer'; peer.cells['0:0'] = createCell(0, 0, 'Peer')
  original.sheets.push(peer)
  original.printSettings.sheets = { peer: { layout: { scale: 'FitPages', fitToPages: { width: 4, height: 5 } } } }
}
const studio = new OfficeStudio({ workbook: original, currentUserId: 'editor' }), api = FOffice.newAPI(studio), facade = () => api.getActiveWorkbook(), view = ref(toExcelWorkbookView(studio.getWorkbookModel(original.id))), dark = ref(false), layout = ref('grid'), notices = [], captures = [], copy = value => JSON.parse(JSON.stringify(value))
watch(() => studio.editor.state.workbook, value => { view.value = toExcelWorkbookView(value) }, { flush: 'sync' })
const observer = new MutationObserver(() => {
  for (const frame of document.querySelectorAll('iframe')) if (!frame.dataset.intercepted) {
    frame.dataset.intercepted = 'true'
    frame.contentWindow.print = () => {
      const pages = [...frame.contentDocument.querySelectorAll('.office-print-page')].map(section => {
        const image = section.querySelector('img'), canvas = document.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight
        const context = canvas.getContext('2d'); context.drawImage(image, 0, 0); const rgba = context.getImageData(0, 0, canvas.width, canvas.height).data
        let ink = 0; for (let index = 0; index < rgba.length; index += 4) if (rgba[index] < 245 || rgba[index + 1] < 245 || rgba[index + 2] < 245) ink++
        const page = { width: canvas.width, height: canvas.height, ink, cssWidth: section.style.width, cssHeight: section.style.height }; canvas.width = canvas.height = 1; return page
      })
      captures.push({ pages, shell: !!frame.contentDocument.querySelector('.excel-workbench'), pageStyle: frame.contentDocument.querySelector('style')?.textContent })
      if (!fixtureOptions.has('deferAfterPrint')) frame.contentWindow.dispatchEvent(new Event('afterprint'))
    }
  }
}); observer.observe(document.body, { childList: true })
async function nativeFitLayouts(bytes) {
  const parser = studio.createParserClient()
  try {
    const { model } = await parser.parse(new File([new Uint8Array(bytes)], 'print-fit.xlsx'))
    return Object.fromEntries(model.sheets.map(sheet => [sheet.name, model.printSettings?.sheets?.[sheet.id]?.layout]))
  } finally { parser.dispose() }
}
window.sheetPrintFixture = {
  open: () => facade().openPrintDialog(), close: () => facade().closePrintDialog(), print: () => facade().print(),
  author: () => copy(studio.getWorkbookModel(original.id).printSettings), runtime: () => copy(getSheetPrintRuntimeSettings(studio, original.id)),
  configure: config => facade().updatePrintConfig(config), configureRender: config => facade().updatePrintRenderConfig(config),
  snapshot: () => copy(studio.getWorkbookModel(original.id)), history: () => studio.editor.history.units[original.id]?.undo.length ?? 0,
  screenshot: includeHeaders => facade().getActiveSheet().getRange(0, 0, 3, 3).getScreenshot({ includeHeaders }),
  clipboard: () => facade().saveScreenshotToClipboard(), captures: () => copy(captures), notices: () => copy(notices),
  revoke: () => studio.setWorkbookOutputPermissions(original.id, { print: false }),
  pageGrid: () => studio.executeCommand(SHEET_PRINT_COMMANDS.openGrid, { unitId: original.id, sheetId: 'data' }),
  finishPrint: () => document.querySelector('iframe[data-intercepted]')?.contentWindow?.dispatchEvent(new Event('afterprint')),
  nativeRoundtrip: async () => {
    const model = studio.getWorkbookModel(original.id)
    const { bytes } = await studio.executeCommand('office.command.export-model', { model, options: { format: 'xlsx' } })
    const exported = new Uint8Array(bytes)
    return { layouts: await nativeFitLayouts(exported), bytes: [...exported] }
  },
  nativeFitLayouts,
  appearance: value => { dark.value = value; studio.toggleDarkMode(value) }, undo: () => studio.undo('workbook', original.id),
}
createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(ExcelWorkbench, { modelValue: view.value, studio, showHeader: true, ribbonVariant: layout.value,
    'onUpdate:modelValue': value => studio.editor.replaceWorkbookFromView(value, studio.regionalSettings.region.value),
    onNotify: value => notices.push(value), style: { height: '100%' } }),
}) }).use(studio.pinia).mount('#app')
await nextTick(); window.addEventListener('pagehide', () => { observer.disconnect(); studio.dispose() }, { once: true })
