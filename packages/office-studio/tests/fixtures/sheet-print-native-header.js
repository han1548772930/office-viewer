import { createBlankWorkbook, createCell } from '../../src/domain/model.ts'
import { createSheetPrintSettings } from '../../src/features/sheet-print/sheet-print-model.ts'
import { printHeaderDrawingFingerprint } from '../../src/parser/workbookPrintHeader.ts'

export function nativeHeaderSample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0], settings = createSheetPrintSettings()
  workbook.id = 'header-book'; workbook.name = 'Native book'; sheet.id = workbook.activeSheetId = 's'
  sheet.cells['0:0'] = createCell(0, 0, 'Body'); settings.layout.freeze = []
  settings.render.isCustomHeaderFooter = true
  const run = (kind, text) => ({ kind, text, fontFamily: 'Arial', fontSize: 16, bold: false, italic: false, underline: 0, strike: false, color: '#000000' })
  const drawingXml = '<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="LH"/></xml>'
  const native = { version: 1, nodes: { headerFooter: '<headerFooter><oddHeader>&amp;L&amp;G</oddHeader></headerFooter>', pageMargins: '<pageMargins header="0.25" footer="0.5"/>' }, definedNames: {},
    headerFooterDrawing: { relationshipId: 'header', drawingXml, images: [{ relationshipId: 'logo', extension: 'png', contentType: 'image/png', fingerprint: 'f00dcafef00dcafe',
      dataBase64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==' }] } }
  const header = { version: 1, sourceHeader: native.nodes.headerFooter, sourceMargins: native.nodes.pageMargins, drawingFingerprint: printHeaderDrawingFingerprint(drawingXml),
    differentFirst: true, differentOddEven: true, scaleWithDoc: true, alignWithMargins: true, headerMargin: 24, footerMargin: 48,
    sections: { oddHeader: [[run('picture', 'G')], [run('text', 'Center')], [run('field', 'P')]], oddFooter: [[], [run('field', 'N')], []],
      evenHeader: [[], [], [run('text', 'Even')]], evenFooter: [[], [], []], firstHeader: [[], [run('text', 'First')], []], firstFooter: [[], [], []] },
    pictures: { LH: { relationshipId: 'logo', fingerprint: 'f00dcafef00dcafe', width: 80, height: 40, crop: [0.25, 0, 0, 0.1] } } }
  sheet.metadata = { printOfficeSource: { version: 1, native, nativeHeaderFooter: header, baseline: { layout: structuredClone(settings.layout), render: structuredClone(settings.render) },
    unresolved: ['SHEET_PRINT_NATIVE_RICH_HEADER', 'SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER'] } }
  return { workbook, sheet, settings, header, native }
}
