import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice } from '../../src/api/facade.ts'
import { createBlankWorkbook, createCell } from '../../src/domain/model.ts'
import { cloneModel } from '../../src/domain/serialization.ts'
import { createSheetWatermark } from '../../src/features/sheet-watermark/sheet-watermark-model.ts'
import { SHEET_INSTANCE_WATERMARK_STORAGE_KEY } from '../../src/features/sheet-watermark/sheet-watermark-instance.ts'
import { prepareSheetImageFiles } from '../../src/features/sheet-images/sheet-image-io.ts'
import { exportOfficeModel, resetOfficeWriter } from '../../src/services/exportService.ts'
import { parseOfficeFile, resetParser } from '../../src/services/wasmAdapter.ts'

// Real Canvas/font/media + command/history + writer/parser Worker/WASM.
// Neither an Office application renderer nor performance acceptance is implied.
async function imageConfig(repeat) {
  const canvas = document.createElement('canvas'); canvas.width = 64; canvas.height = 32
  try {
    const context = canvas.getContext('2d'); context.fillStyle = '#336699'; context.fillRect(0, 0, 64, 32)
    context.fillStyle = '#FFFFFF'; context.font = '12px Arial'; context.fillText('WM', 16, 20)
    const blob = await new Promise((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error('PNG encoding failed')), 'image/png'))
    const [resource] = await prepareSheetImageFiles([new File([blob], 'watermark.png', { type: 'image/png' })])
    resource.metadata = { originalSourceUrl: 'https://example.test/author-image.png', retained: '<&> 😀' }
    return { url: resource.source, resource, width: 64, height: 32, originRatio: 2, repeat, rotate: -17, opacity: .24 }
  } finally { canvas.width = canvas.height = 1 }
}
async function read(bytes, id) {
  const imported = await parseOfficeFile(new File([bytes], `${id}.xlsx`), { unitId: id })
  if (imported.kind !== 'workbook') throw new Error('Actual XLSX parser returned the wrong product')
  return imported
}
window.sheetWatermarkOffice = {
  async roundtrip({ type = 'text', repeat = true, global = false } = {}) {
    localStorage.removeItem(SHEET_INSTANCE_WATERMARK_STORAGE_KEY)
    const input = createBlankWorkbook(); input.id = 'watermark-office'; input.name = 'Watermark IO'
    const sheet = input.sheets[0]; sheet.rowCount = 32; sheet.columnCount = 8
    sheet.cells['0:0'] = { ...createCell(0, 0, 'Opaque foreground cell'), authoredStyle: { fill: '#FFFFFF' } }
    const peer = cloneModel(sheet); peer.id = 'watermark-hidden'; peer.name = 'Hidden'; peer.visible = false; input.sheets.push(peer)
    const studio = new OfficeStudio({ workbook: input, currentUserId: 'watermark-user' })
    try {
      const api = FOffice.newAPI(studio), book = api.getActiveWorkbook(), id = book.getId()
      const config = type === 'image' ? await imageConfig(repeat) : type === 'userInfo'
        ? { name: true, email: true, phone: false, uid: true, repeat, rotate: -30, opacity: .2 }
        : { content: 'Office A <&> 😀', repeat, rotate: -30, opacity: .2, direction: 'ltr' }
      const author = createSheetWatermark(type, config), history = studio.editor.history.units[id].undo.length
      book.setWatermark(author); book.undo(); const undone = book.getWatermark(); book.redo()
      const historyDelta = studio.editor.history.units[id].undo.length - history
      if (global) api.addWatermark(type, { ...config, ...(type === 'text' ? { content: 'GLOBAL A <&> 😀' } : {}) })
      const user = { name: '审阅者', email: 'reader@example.test', uid: 'watermark-user' }
      const effective = studio.applyInstanceSheetWatermark(cloneModel(studio.getWorkbookModel(id)))
      const generation = studio.instanceSheetWatermarkGeneration, revision = studio.getWorkbookRevision(id)
      const write = await exportOfficeModel('workbook', effective, { watermarkUser: user, modelRevision: revision,
        isCurrent: () => studio.instanceSheetWatermarkGeneration === generation && studio.getWorkbookRevision(id) === revision })
      const first = await read(write.bytes, 'watermark-first')
      const writeAgain = await exportOfficeModel('workbook', first.model, { watermarkUser: user })
      const after = await read(writeAgain.bytes, 'watermark-second')
      return { author, effective: effective.watermark, liveAuthor: cloneModel(studio.getWorkbookModel(id).watermark), undone, historyDelta,
        first: first.model, after: after.model, warnings: [write.warnings, writeAgain.warnings],
        sizes: [write.bytes.byteLength, writeAgain.bytes.byteLength], writeMetrics: write.metrics, writeAgainMetrics: writeAgain.metrics, parseMetrics: first.task.metrics }
    } finally { studio.dispose(); resetOfficeWriter(); resetParser(); localStorage.removeItem(SHEET_INSTANCE_WATERMARK_STORAGE_KEY) }
  },
}
