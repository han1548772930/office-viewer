
import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice } from '../../src/api/facade.ts'
import { createBlankSheet, createBlankWorkbook, createCell } from '../../src/domain/model.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { createSheetWatermark } from '../../src/features/sheet-watermark/sheet-watermark-model.ts'
import { SHEET_WATERMARK_COMMANDS } from '../../src/features/sheet-watermark/sheet-watermark-commands.ts'
import { createSheetWatermarkRasterTile, paintSheetWatermarkViewport, sheetWatermarkText } from '../../src/features/sheet-watermark/sheet-watermark-raster.ts'
import { createRenderSurface } from '../../src/rendering/createRenderSurface.ts'
import { sheetImagePng } from './sheet-image-fixture.js'
const copy = value => JSON.parse(JSON.stringify(value)), original = createBlankWorkbook()
original.id = 'watermark-browser'; original.activeSheetId = original.sheets[0].id = 'data'; original.calculationMode = 'manual'
original.sheets[0].cells['0:0'] = createCell(0, 0, 'Kept cell'); original.sheets[0].rowCount = 100; original.sheets[0].columnCount = 30
const other = createBlankSheet('Other'); other.id = 'other'; original.sheets.push(other)
original.watermark = createSheetWatermark('text', { content: 'Initial author' })
const notices = [], exports = [], profile = { name: '测试者', email: 'author@example.test', phone: '100', uid: 'editor' }
const owner = shallowRef(new OfficeStudio({ workbook: original, currentUserId: 'editor' })), dark = ref(false), variant = ref('classic')
watch([dark, owner], ([isDark, studio]) => studio.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const current = () => owner.value.getWorkbookModel(original.id), api = () => FOffice.newAPI(owner.value)
owner.value.setInstanceSheetWatermark(undefined)
const view = ref(toExcelWorkbookView(current()))
watch(() => owner.value.editor.state.workbook, model => { view.value = toExcelWorkbookView(model) }, { flush: 'sync' })
window.sheetWatermarkFixture = {
  png: sheetImagePng, author: () => copy(current().watermark ?? null), notices: () => copy(notices), exports: () => copy(exports),
  cells: () => copy(current().sheets.map(sheet => sheet.cells)),
  history: () => { const unit = owner.value.editor.history.units[original.id]; return { undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0 } },
  open: () => owner.value.executeCommandSync(SHEET_WATERMARK_COMMANDS.open, { unitId: original.id, sheetId: current().activeSheetId }),
  remove: () => owner.value.executeCommandSync(SHEET_WATERMARK_COMMANDS.remove, { unitId: original.id, sheetId: current().activeSheetId }),
  switchSheet: () => api().getActiveWorkbook().getSheetBySheetId('other').activate(),
  override: value => owner.value.setInstanceSheetWatermark(value === null ? null : createSheetWatermark('text', { content: value })),
  effective: () => copy(owner.value.applyInstanceSheetWatermark(copy(current())).watermark ?? null),
  renderedUser: () => sheetWatermarkText(current().watermark, profile),
  appearance: (value, layout = 'classic') => { dark.value = value; variant.value = layout },
  undo: () => owner.value.undo('workbook', original.id), redo: () => owner.value.redo('workbook', original.id),
  reopen: async () => { const model = copy(api().getActiveWorkbook().save()), previous = owner.value; owner.value = new OfficeStudio({ workbook: model, currentUserId: 'editor' });
    owner.value.setInstanceSheetWatermark(undefined); view.value = toExcelWorkbookView(current()); await nextTick(); previous.dispose() },
  trial: async backend => {
    const tile = createSheetWatermarkRasterTile(createSheetWatermark('text', { content: '实际字体中文😀', rotate: -30, x: 20.5, y: 40.25 })),
      viewport = document.createElement('canvas'), surface = await createRenderSurface(document.getElementById('probe'), { preferredBackend: backend })
    try {
      paintSheetWatermarkViewport(viewport, tile, 300, 160); surface.resize(300, 160, 1.25)
      surface.render({ width: 300, height: 160, background: '#fff', commands: [{ kind: 'image', x: 0, y: 0, width: 300, height: 160, source: viewport, sourceVersion: 1 }] })
      await new Promise(requestAnimationFrame)
      return { backend: surface.backend, reason: surface.canvas.dataset.renderBackendReason, width: surface.canvas.width, height: surface.canvas.height,
        period: { width: tile.width, height: tile.height }, phase: { x: tile.offsetX, y: tile.offsetY } }
    } finally { surface.dispose(); tile.canvas.width = tile.canvas.height = viewport.width = viewport.height = 1 }
  },
}
const app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(ExcelWorkbench, { modelValue: view.value, studio: owner.value, watermarkUser: profile, ribbonVariant: variant.value,
    showHeader: true, canUndo: owner.value.editor.canUndo, canRedo: owner.value.editor.canRedo,
    'onUpdate:modelValue': value => owner.value.editor.replaceWorkbookFromView(value, owner.value.regionalSettings.region.value),
    onUndo: () => owner.value.undo('workbook', original.id), onRedo: () => owner.value.redo('workbook', original.id),
    onExport: value => exports.push(copy(value)), onNotify: value => notices.push(copy(value)), style: { height: '100%' },
  }),
}) })
app.mount('#app')
await nextTick()
window.addEventListener('pagehide', () => { app.unmount(); owner.value.dispose() }, { once: true })
