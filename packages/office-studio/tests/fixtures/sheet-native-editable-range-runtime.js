
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, ref, watch } from 'vue'
import { ConfigProvider } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio'
import { FOffice } from '../../src/api/facade'
import { createBlankSheet, createBlankWorkbook } from '../../src/domain/model'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'

const model = createBlankWorkbook(), sheet = model.sheets[0], extra = createBlankSheet('Other')
model.id = 'native-ranges-browser'; model.activeSheetId = sheet.id = 'data'; sheet.name = 'Data'
model.calculationMode = 'manual'; model.sheets.push(extra)
model.nativeProtection = { version: 1, flags: { structure: true } }
sheet.nativeProtection = { version: 1, flags: { sheet: true } }
sheet.nativeEditableRanges = [{ name: 'Budget', extended: true, credential: { legacyPasswordHash: '83AF' },
  ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
const studio = new OfficeStudio({ workbook: model }), view = ref(toExcelWorkbookView(studio.editor.workbook.model))
watch(() => studio.editor.workbook.model, value => { view.value = toExcelWorkbookView(value) }, { flush: 'sync' })
const facade = FOffice.newAPI(studio)
const notices = [], commands = []
studio.events.addEvent('CommandExecuted', event => commands.push({ id: event.id, result: event.result }))
window.nativeEditableFixture = { value: () => facade.getActiveWorkbook().getSheetBySheetId('data').getRange('A1').getValue(),
  state: () => ({ notices, commands, model: JSON.parse(JSON.stringify(studio.editor.workbook.model)) }) }
createApp({ render: () => h(ConfigProvider, {}, { default: () => h(ExcelWorkbench, { studio, modelValue: view.value,
  studioWorkbookModel: studio.editor.workbook.model, workbenchActive: true, onNotify: value => notices.push(value) }) }) }).mount('#app')
