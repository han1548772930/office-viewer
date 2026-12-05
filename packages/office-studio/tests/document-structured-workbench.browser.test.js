import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'
import { chooseAntSelect } from './ant-select-browser-helpers.js'

// Deferred browser drafts mount the actual Canvas workbench and antdv-next dialogs.
// Synthetic composition guards are not acceptance for the real Windows IME.
const fixturePath = '/__document-structured-workbench-test__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>Docs structured blocks</title><style>body{margin:0}#app{height:100vh}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/antd.css'
import { computed, createApp, h, ref, shallowRef } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import 'antdv-next/dist/reset.css'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FDocument } from '/packages/office-studio/src/api/facade'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import { createParagraph, createRun, createTable, findDocumentBlock, textTargets } from '/packages/office-studio/src/features/document/model/document-model'
import { createTextMeasurer, layoutDocument } from '/packages/office-studio/src/features/document/layout/document-layout'
import { documentLayoutForBlockHost } from '/packages/office-studio/src/features/document/layout/document-auxiliary-layout'
import { documentModelForBlockHost } from '/packages/office-studio/src/features/document/services/document-block-host'
import { projectDocumentStoryBlocks } from '/packages/office-studio/src/features/document/model/document-story-blocks'
import { documentStoryDefaultStyle, documentStoryFieldDisplayRuns } from '/packages/office-studio/src/features/document/model/document-story'
import { initializeDocumentQuotePagination } from '/packages/office-studio/src/features/document/model/document-paragraph-pagination'
import { registerDocumentCodeFontFamilies } from '/packages/office-studio/src/features/document/code-blocks/document-code-fonts'
import { EMPTY_SECTION_HEADER_FOOTER } from '/packages/office-studio/src/features/document/services/section-header-footer'
import { sceneFromDocument, sceneOffset } from '/packages/office-studio/src/features/document/rendering/document-scene'
import { documentEmojiFamilies, documentEmojiVariants, loadDocumentEmojiLocale } from '/packages/office-studio/src/features/document/services/document-special-characters'
import { DOCUMENT_CHARACTER_PREFERENCES_KEY } from '/packages/office-studio/src/features/document/stores/document-character-preferences-store'
import { normalizeDocumentStructures } from '/packages/office-studio/src/parser/documentStructures'
import { nativeStructureFixture, nativeStackedColumnsFixture } from '/packages/office-studio/tests/fixtures/document-native-structures.js'
import { captureDocumentCodeTabSource, documentCodeTabFont, documentCodeTabRun } from '/packages/office-studio/src/features/document/code-blocks/document-code-tabs'
import { runFont } from '/packages/office-studio/src/features/document/layout/document-text-layout'
import { setDocumentTextFields } from '/packages/office-studio/src/features/document/model/document-text-fields'
import { documentSegmentIdForHost } from '/packages/office-studio/src/api/document-segments'
import { exportOfficeModel } from '/packages/office-studio/src/services/exportService'
import { parseOfficeFile } from '/packages/office-studio/src/services/wasmAdapter'
import { createOfficeI18n, createOfficeTranslator, OfficeLocaleKey, OfficeTranslatorKey } from '/packages/office-studio/src/i18n/office-i18n'
import DocumentWorkbench from '/packages/office-studio/src/components/DocumentWorkbench.vue'
const query = new URLSearchParams(location.search), copy = value => structuredClone(value), standalone = query.has('standalone')
const codeControlValues = { fontFamily: 'Registered Office Code Font '.repeat(6).trim(), language: 'author-code-language-'.repeat(8) }
const paragraph = (id, text = '') => ({ ...createParagraph(text), id })
const columnBlock = (id, count = 3) => ({ ...paragraph(id), type: 'columns', runs: [], columns: { version: 1, gap: 16, horizontalPadding: 8, minHeight: 72,
  layout: 'fixed', responsive: 'shrink', columns: Array.from({ length: count }, (_, index) => ({ id: id + '-column-' + index, widthRatio: 1, minWidth: 32,
    blocks: [paragraph(id + '-p-' + index, ['Left', 'Middle', 'Right'][index] ?? 'Column')] })) } })
const initial = createBlankDocument(); initial.id = 'structured-browser'; initial.name = '结构块交互草稿'
initial.page = { width: 620, height: 540, marginTop: 42, marginBottom: 42, marginLeft: 48, marginRight: 48 }
initial.blocks = [{ ...paragraph('code'), type: 'code', runs: [], children: [paragraph('code-p', 'a😀b'), paragraph('code-last', '  c')],
  code: { language: 'typescript', showLineNumbers: true, tabSize: 4, wrap: true } },
  { ...paragraph('quote'), type: 'quote', runs: [], children: [paragraph('quote-p', 'Quoted text')] },
  columnBlock('columns-three'), columnBlock('columns-two', 2),
  { ...paragraph('long-code'), type: 'code', runs: [], children: [paragraph('long-code-p', 'abcdefgh'.repeat(100))],
    code: { language: 'typescript', showLineNumbers: true, tabSize: 4, wrap: false } }, paragraph('tail', 'Outside')]
if (query.has('long-controls')) {
  initial.page = { ...initial.page, width: 900, marginLeft: 680 }
  initial.blocks = [initial.blocks[0], paragraph('tail', 'Outside')]
  initial.blocks[0].code.language = codeControlValues.language
  registerDocumentCodeFontFamilies([{ value: codeControlValues.fontFamily, category: 'monospace' }])
}
if (new URLSearchParams(location.search).has('blank')) initial.blocks = [paragraph('empty'), paragraph('tail', 'Outside')]
if (new URLSearchParams(location.search).has('table')) {
  const table = createTable(1, 1); table.rows[0].cells[0].blocks = [paragraph('table-cell', 'Retained table')]
  table.style = { layout: 'fixed', width: 420 }; table.columnWidths = [420]
  initial.blocks = [{ ...paragraph('table'), type: 'table', runs: [], metadata: { table } }, paragraph('after-table'), paragraph('tail', 'Outside')]
}
if (new URLSearchParams(location.search).has('auxiliary')) {
  initial.page = { ...initial.page, height: 780, marginTop: 170, marginBottom: 170 }
  const header = projectDocumentStoryBlocks({ blocks: [columnBlock('header-columns', 2),
    { ...paragraph('header-code'), type: 'code', runs: [], children: [paragraph('header-code-p', 'const header = 1')],
      code: { language: 'typescript', showLineNumbers: true, tabSize: 4, wrap: false } }], runs: [], paragraphs: [], metadata: {} }).content
  initial.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: header.runs.map(run => run.text).join(''), storyContent: { header } } }
}
if (query.has('pagination')) {
  initial.page = { ...initial.page, height: 280, marginTop: 30, marginBottom: 30 }
  // Match the available height across modes: Modern has fixed 50pt margins.
  if (Number(query.get('flavor')) === 2) initial.page.height = 220 + 2 * (50 / 0.75)
  initial.metadata = { ...initial.metadata, documentFlavor: Number(query.get('flavor') ?? 1), documentFlavorContract: 'univer' }
  const exact = (id, text, height = 24) => ({ ...paragraph(id, text), style: { align: 'left', indent: 0,
    spacingRule: 'exact', lineHeight: height, spaceBefore: 0, spaceAfter: 0 } })
  const children = query.get('pagination') === 'oversized'
    ? [exact('pagination-first', Array.from({ length: 15 }, (_, index) => 'Quote line ' + index).join('\\n'))]
    : [exact('pagination-first', 'Quote 😀 first'), exact('pagination-last', 'Quote last')]
  const quote = { ...exact('pagination-quote', ''), type: 'quote', runs: [], children }
  quote.style.spaceBefore = 8; quote.style.spaceAfter = 8; initializeDocumentQuotePagination(quote)
  initial.blocks = [exact('pagination-before', 'Before quote', 145), quote, exact('tail', 'Outside')]
}
if (query.has('native-structures')) {
  // Current synthetic native domain trees exercise the real hydration/Canvas
  // chain. Real DOCX bytes remain covered by separate deferred Rust drafts.
  const native = ['code', 'quote', 'callout', 'columns'].map(kind => kind === 'columns' && query.has('native-stack')
    ? nativeStackedColumnsFixture(200, 'columns-two') : nativeStructureFixture(kind, kind === 'columns' ? 'columns-two' : kind))
  initial.blocks = initial.blocks.map(block => native.find(value => value.proxy.id === block.id)?.proxy ?? block)
  initial.blocks.splice(-1, 0, native.find(value => value.proxy.id === 'callout').proxy)
  initial.contentControls = native.map(value => value.control)
  initial.metadata = { ...initial.metadata, documentFlavor: 2 }
  if (query.has('native-stack')) initial.page = { ...initial.page, width: 200 + 400 / 3 }
  initial.metadata.nativeStructureSource = normalizeDocumentStructures(initial)
}
if (query.has('tab-metrics')) {
  const family = query.get('code-font') ?? 'Consolas'
  const p = { ...paragraph('code-p'), runs: [createRun('i', { fontFamily: family, fontSize: 12 }), createRun('\\tWW\\t😀', { fontFamily: family, fontSize: 24 })] }
  initial.blocks = [{ ...paragraph('code'), type: 'code', runs: [], children: [p], code: { language: 'rust', showLineNumbers: true, tabSize: 4, wrap: false } }, paragraph('tail', 'Outside')]
}
if (query.has('native-code-tabs')) {
  const p = { ...paragraph('code-p', 'i\\tWord\\tCenter\\tTail'), runs: [createRun('i\\tWord\\tCenter\\tTail', { fontFamily: 'Courier New', fontSize: 12 })] }
  const code = { language: 'rust', showLineNumbers: true, tabSize: 4, wrap: false }
  const stops = [{ alignment: query.has('logical-code-tabs') ? 'end' : 'right', leader: 'dot', positionTwips: 1800 }, { alignment: 'center', leader: 'hyphen', positionTwips: 3000 }, { alignment: query.has('logical-code-tabs') ? 'start' : 'left', positionTwips: 4200 }]
  p.metadata.source = { details: { style: { tabStops: stops }, officeParagraphTabs: { version: 1, direction: 'ltr', stops }, sourceFormat: { version: 1,
    propertiesXml: '<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tabs>' + stops.map(stop => '<w:tab w:val="' + stop.alignment + '" w:leader="' + (stop.leader ?? 'none') + '" w:pos="' + stop.positionTwips + '"/>').join('') + '</w:tabs></w:pPr>',
    namespaces: { w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' } } } }
  captureDocumentCodeTabSource(p, code, 900)
  initial.metadata = { ...initial.metadata, source: { defaultTabStopTwips: 900 } }
  initial.blocks = [{ ...paragraph('code'), type: 'code', runs: [], children: [p], code }, paragraph('tail', 'Outside')]
}
if (query.has('decimal-code-tabs') || query.has('implicit-code-tabs')) {
  const separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
  const code = { language: 'plain', showLineNumbers: true, tabSize: 4, wrap: query.has('implicit-wrap') }
  const paragraphSource = (id, text, stops) => {
    const p = { ...paragraph(id), runs: [createRun(text, { fontFamily: 'Courier New', fontSize: 12 })] }
    p.metadata.source = { details: { style: { tabStops: stops }, sourceFormat: { version: 1,
      propertiesXml: '<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tabs>' + stops.map(stop => '<w:tab w:val="' + stop.alignment + '" w:pos="' + stop.positionTwips + '"/>').join('') + '</w:tabs></w:pPr>',
      namespaces: { w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' } } } }
    captureDocumentCodeTabSource(p, code, 900); return p
  }
  initial.metadata = { ...initial.metadata, source: { defaultTabStopTwips: 900 } }
  initial.blocks = [{ ...paragraph('code'), type: 'code', runs: [], code, children: [
    paragraphSource('code-p', query.has('implicit-wrap') ? '123' + separator + '4567'.repeat(80)
      : (query.has('implicit-code-tabs') ? '' : 'i\\t') + '123' + separator + '45 kg' + (query.has('implicit-lines') ? (query.has('unicode-break') ? '\\u2028' : '\\n') + '67' + separator + '89 kg' : ''),
      [{ alignment: 'decimal', positionTwips: 1800 }, { alignment: 'bar', positionTwips: 3000 }]),
    paragraphSource('code-bar-only', 'No tabs', [{ alignment: 'bar', positionTwips: 3000 }]),
  ] }, paragraph('tail', 'Outside')]
}
if (query.has('code-field-tabs')) {
  const separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
  const cache = query.has('unknown-field') ? 'actual' : '8888', code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
  const p = { ...paragraph('header-field-p'), runs: [createRun(cache + separator + '50 kg', { fontFamily: 'Courier New', fontSize: 12 })] }
  p.metadata.source = { details: { style: { tabStops: [{ alignment: 'decimal', positionTwips: 1800 }] }, sourceFormat: { version: 1,
    propertiesXml: '<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tabs><w:tab w:val="decimal" w:pos="1800"/></w:tabs></w:pPr>' } } }
  setDocumentTextFields(p, [{ id: 'header-page-field', field: 'PAGE', instruction: query.has('unknown-field') ? 'PAGE \\\\# "0.00"' : 'PAGE \\\\*ROMAN',
    cachedResult: query.has('unknown-field') ? 'stale' : cache, startOffset: 0, endOffset: cache.length }])
  captureDocumentCodeTabSource(p, code, 720)
  const header = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...paragraph('header-field-code'), type: 'code', runs: [], children: [p], code }] }).content
  initial.sectionSetup = { ...initial.sectionSetup, pageNumberStart: 16 }
  initial.page = { ...initial.page, height: 780, marginTop: 170, marginBottom: 170 }
  initial.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: header.runs.map(run => run.text).join(''), storyContent: { header } } }
}
if (query.has('native-field-lock')) {
  initial.blocks = [paragraph('native-body', 'First'), { ...paragraph('native-break'), type: 'pageBreak', runs: [] }, paragraph('native-second', 'Second')]
  initial.sectionSetup = { ...initial.sectionSetup, pageNumberStart: 19 }
  initial.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: ' / ', pageFields: [
    { story: 'header', field: 'PAGE', offset: 0, instruction: 'PAGE', cachedResult: '19', locked: true, metadata: { officeStoryFieldCache: { version: 1,
      runs: [createRun('1', { fontFamily: 'Courier New', fontSize: 12, bold: true, color: '#aa0000' }), createRun('9', { fontFamily: 'Arial', fontSize: 12, italic: true, color: '#0000aa' })] } } },
    { story: 'header', field: 'NUMPAGES', offset: 3, instruction: 'NUMPAGES', cachedResult: '88', locked: true, textStyle: { ...initial.defaultStyle.text, fontSize: 12 } },
  ] } }
}
if (query.has('paragraph-borders')) {
  const border = side => ({ width: 0.5, padding: 4, color: { rgb: { Top: '#a13579', Left: '#317951', Bottom: '#7913a5', Right: '#1357a9', Between: '#a95713' }[side] },
    dashStyle: side === 'Left' ? 3 : 1, style: 'double' })
  const source = Object.fromEntries(['Top', 'Left', 'Bottom', 'Right', 'Between'].map(side => ['border' + side, border(side)]))
  const bordered = (id, text) => { const block = paragraph(id, text); Object.assign(block.style, { spaceBefore: 3, spaceAfter: 5, lineHeight: 24, spacingRule: 'exact' });
    block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphId: id, paragraphStyle: copy(source) } }; return block }
  initial.page = { ...initial.page, marginTop: 140, marginBottom: 60 }
  const table = createTable(1, 1); table.columnWidths = [420]; table.style = { layout: 'fixed', cellMargin: { top: 16, right: 16, bottom: 16, left: 16 } }
  table.rows[0].cells[0].blocks = [bordered('border-cell-first', 'Cell first'), bordered('border-cell-last', 'Cell last')]
  const lines = query.has('border-pages') ? Array.from({ length: 28 }, (_, index) => 'Border source ' + index).join('\\n') : 'Body first'
  initial.blocks = [bordered('border-first', lines), bordered('border-last', 'Body last'),
    { ...paragraph('border-table'), type: 'table', runs: [], metadata: { table } }, paragraph('tail', 'Outside')]
  initial.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'Header first\\nHeader last', storyContent: { header: {
    blocks: [bordered('border-header-first', 'Header first'), bordered('border-header-last', 'Header last')], runs: [], paragraphs: [] } } } }
}
if (standalone) delete initial.id
let studio = standalone ? undefined : new OfficeStudio({ document: initial, currentUserId: 'editor' })
studio?.activateDocument(initial.id)
const api = shallowRef(studio ? new FDocument(studio, initial.id) : undefined), model = shallowRef(api.value?.getModel() ?? initial)
const commandEvents = [], characterPayloads = []
let characterCancellation
for (const [eventName, phase] of [['BeforeCommandExecute', 'before'], ['CommandExecuted', 'after']]) {
  studio?.events.addEvent(eventName, event => {
    commandEvents.push({ phase, id: event.id, value: event.params?.value, unitId: event.unitId, kind: event.kind })
    if (event.id === 'doc.command.insert-special-character') characterPayloads.push({ phase, value: event.params?.value,
      keys: Object.keys(event.params ?? {}), commandKeys: Object.keys(event.params?.command ?? {}) })
  })
}
if (query.has('long-controls')) {
  api.value.getCode('code').setFontFamily(codeControlValues.fontFamily)
  model.value = api.value.getModel()
}
const dark = ref(false), variant = ref('classic'), workbench = ref(), notices = [], locale = ref(query.get('locale') ?? 'zh-CN')
const translator = computed(() => createOfficeTranslator(locale.value))
function sync() { if (api.value) model.value = api.value.getModel() }
function select(blockId, offset = 0, endId = blockId, endOffset = offset, host) {
  if (!api.value) return false
  const root = api.value.getModel(), scoped = host ? documentModelForBlockHost(root, host) : root, targets = textTargets(scoped)
  const anchor = targets.find(target => (target.cellBlockId ?? target.blockId) === blockId), focus = targets.find(target => (target.cellBlockId ?? target.blockId) === endId)
  if (!anchor || !focus) throw new Error('Selection must use real current text targets')
  return api.value.setInputSelection({ anchor: { ...anchor, offset }, focus: { ...focus, offset: endOffset } }, undefined, host)
}
const codeFieldHost = () => {
  const root = api.value.getModel(), sectionId = Object.keys(root.sectionHeaderFooters ?? {}).find(id => root.sectionHeaderFooters[id].storyContent?.header?.blocks?.some(block => block.id === 'header-field-code'))
  if (!sectionId) throw new Error('The current document must contain the actual field Code header')
  return { kind: 'story', sectionId, story: 'header' }
}
window.documentStructuredFixture = {
  ready: () => { const state = workbench.value?.$.setupState; return state?.footerLayoutPublication?.complete === true && state.footerLayoutPublication.source === state.model },
  codeControlValues,
  snapshot: () => copy(api.value?.getModel() ?? model.value), notices,
  commandEvents: () => copy(commandEvents),
  characterPayloads: () => copy(characterPayloads),
  characterPreferences: () => copy(api.value.getCharacterPreferences().snapshot()),
  storedCharacters: () => JSON.parse(localStorage.getItem(DOCUMENT_CHARACTER_PREFERENCES_KEY)),
  emojiTail: () => documentEmojiFamilies().at(-1).emoji,
  isCatalogEmoji: value => documentEmojiVariants().some(item => item.emoji === value),
  emojiLocale: value => loadDocumentEmojiLocale(value),
  setLocale: value => { locale.value = value; i18n.global.locale.value = value },
  denyCharacters: () => { characterCancellation?.dispose(); characterCancellation = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.insert-special-character') event.cancel = true }) },
  permitCharacters: () => { characterCancellation?.dispose(); characterCancellation = undefined },
  switchDocument: id => {
    if (!studio.getDocumentModel(id)) studio.createDocument({ ...copy(initial), id })
    studio.activateDocument(id); api.value = new FDocument(studio, id); sync(); select('code-p', 1)
  },
  source: () => findDocumentBlock(api.value?.getModel() ?? model.value, 'code').children.map(block => block.runs.map(run => run.text).join('')).join('\\n'),
  history: () => studio ? { undo: studio.editor.history.units[api.value.id]?.undo.length ?? 0, redo: studio.editor.history.units[api.value.id]?.redo.length ?? 0 } : undefined,
  select, dark: value => { dark.value = value; studio?.toggleDarkMode(value) }, variant: value => variant.value = value,
  selection: () => copy(api.value.getInputState().location),
  inputState: () => copy(api.value.getInputState()),
  operation: (id, params) => document.querySelector('[data-testid="workbench-ribbon"]').__vueParentComponent.emit('execute', id, params),
  publicSnapshot: () => copy(api.value.getSnapshot()),
  paragraphBorderGeometry: async () => {
    while (!window.documentStructuredFixture.ready()) await new Promise(resolve => requestAnimationFrame(resolve))
    await document.fonts.ready
    const root = api.value.getModel(), layout = workbench.value.$refs.canvasRef.getLayout()
    const dividers = [...layout.dividers.map(divider => ({ divider, scope: layout.lines.some(line => line.tableCellId
      && (line.target.cellBlockId ?? line.target.blockId) === divider.blockId) ? 'cell' : 'body' })),
      ...(layout.auxiliaryContent ?? []).flatMap(content => content.dividers.map(divider => ({ divider, scope: 'story' })))]
    const options = { selection: { anchor: { blockId: root.blocks[0].id, offset: 0 }, focus: { blockId: root.blocks[0].id, offset: 0 } },
      focused: false, caretVisible: false, composing: false, images: new Map() }
    const viewport = { width: 1440, height: layout.height + 100, scrollLeft: 0.25, scrollTop: 0.75, zoom: 75 }
    const ink = printing => sceneFromDocument(root, layout, viewport, { ...options, printing }).commands
      .filter(command => command.kind === 'line' && ['#a13579', '#317951', '#7913a5', '#1357a9', '#a95713'].includes(command.color))
    return copy({ pages: layout.pages.map(page => ({ index: page.index, content: page.content })),
      rules: dividers.filter(({ divider }) => divider.paragraphBorderSide).map(({ divider, scope }) => ({ id: divider.blockId, scope, side: divider.paragraphBorderSide,
        vertical: divider.vertical, page: divider.page, x: divider.x, y: divider.y, width: divider.width, height: divider.height, clip: divider.clip })),
      editor: ink(false), printing: ink(true) })
  },
  paragraphBorderPublicStyle: width => {
    const block = api.value.getModel().blocks[0]
    const border = block.metadata.univerBodyParagraphSource.paragraph.paragraphStyle.borderTop
    const result = api.value.getParagraph(block.id).setStyle({ borderTop: { ...copy(border), width } }); sync(); return result
  },
  nativeFieldGeometry: async () => {
    await document.fonts.ready
    const root = api.value.getModel(), section = Object.values(root.sectionHeaderFooters ?? {}).find(section => section.pageFields?.some(field => field.story === 'header'))
    const layout = layoutDocument(root, createTextMeasurer(document, true))
    const style = run => Object.fromEntries(['fontFamily', 'eastAsiaFontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'color', 'highlight', 'verticalAlign', 'href'].map(key => [key, key === 'verticalAlign' ? run?.[key] ?? 'baseline' : run?.[key]]))
    const fields = section.pageFields.map(field => {
      const displayed = documentStoryFieldDisplayRuns(field, field.cachedResult ?? '', documentStoryDefaultStyle(root).text)
      return { story: field.story, field: field.field, offset: field.offset, instruction: field.instruction ?? field.field,
        cachedResult: field.cachedResult, locked: field.locked === true, style: style(displayed[0]), cache: displayed.map(run => ({ text: run.text, ...style(run) })) }
    })
    return copy({ fields, headers: layout.pageHeaderFooters.map(page => page.header),
      glyphText: layout.pageHeaderFooters.map(page => page.headerLayoutLines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')) })
  },
  nativeFieldLock: locked => {
    const root = api.value.getModel(), sectionId = Object.keys(root.sectionHeaderFooters).find(id => root.sectionHeaderFooters[id].pageFields?.some(field => field.story === 'header'))
    const pageFields = root.sectionHeaderFooters[sectionId].pageFields.map(field => field.story === 'header' ? { ...field, locked } : field)
    const point = { blockId: root.blocks[0].id, offset: 0 }
    const result = api.value.executeCommand({ id: 'doc.command.set-section-header-footer', sectionId, patch: { pageFields } }, { anchor: point, focus: point }); sync(); return result.changed
  },
  codeFieldHost,
  codeFieldGeometry: async () => {
    await document.fonts.ready
    const root = api.value.getModel(), host = codeFieldHost(), scoped = documentModelForBlockHost(root, host), code = findDocumentBlock(scoped, 'header-field-code')
    const paragraph = findDocumentBlock(scoped, 'header-field-p') ?? code?.children?.find(block => block.metadata.documentTextFields?.fields?.length)
    if (!paragraph) throw new Error('The reopened header Code must retain its actual field paragraph')
    const full = layoutDocument(root, createTextMeasurer(document, true)), current = documentLayoutForBlockHost(full, host), separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
    const lines = current.lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === paragraph.id)
    return copy({ sourceText: paragraph.runs.map(run => run.text).join(''), fields: paragraph.metadata.documentTextFields.fields.map(({ metadata: _metadata, containsNestedFields, ...field }) => ({ ...field, ...(containsNestedFields ? { containsNestedFields } : {}) })),
      lines: lines.map(line => ({ text: line.glyphs.map(glyph => glyph.text).join(''), start: line.start, end: line.end,
        decimalAnchor: line.glyphs.find(glyph => glyph.text === separator)?.x - line.x,
        glyphs: line.glyphs.map(glyph => ({ text: glyph.text, offset: glyph.offset, end: glyph.end, fontSize: glyph.run.fontSize })) })) })
  },
  codeFieldFontSize: size => {
    const root = api.value.getModel(), segment = documentSegmentIdForHost(root, codeFieldHost())
    const result = api.value.getParagraphs(segment).find(paragraph => paragraph.getId() === 'header-field-p').setTextStyle({ fontSize: size }); sync(); return result
  },
  codeTabGeometry: async () => {
    await document.fonts.ready
    const root = api.value.getModel(), block = root.blocks.find(block => block.type === 'code'), paragraph = block.children[0], measurer = createTextMeasurer(document, true)
    const layout = layoutDocument(root, measurer), lines = layout.lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === paragraph.id)
    const step = Math.max(1, Math.round(measurer.measure(' '.repeat(block.code.tabSize), runFont(documentCodeTabRun(documentCodeTabFont(paragraph)))) * 15)) / 15
    const separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
    return copy({ step, paragraphId: paragraph.id, text: paragraph.runs.map(run => run.text).join(''),
      implicitDecimalAnchor: lines.flatMap(line => line.glyphs.filter(glyph => glyph.text === separator).map(glyph => glyph.x - line.x))[0],
      firstGlyphOffset: lines[0]?.glyphs[0]?.offset,
      physicalLines: lines.map(line => ({ start: line.start, end: line.end, width: line.width,
        firstGlyphOffset: line.glyphs[0]?.offset, text: line.glyphs.map(glyph => glyph.text).join(''),
        decimalAnchor: line.glyphs.find(glyph => glyph.text === separator)?.x - line.x })),
      tabs: lines.flatMap(line => line.glyphs.flatMap((glyph, index) => {
        if (glyph.text !== '\\t') return []
        const following = []
        for (const next of line.glyphs.slice(index + 1)) { if (next.text === '\\t') break; following.push(next) }
        const left = (following[0]?.x ?? glyph.x + glyph.width) - line.x, right = following.at(-1) ? following.at(-1).x + following.at(-1).width - line.x : left
        const decimal = following.find(glyph => glyph.text === separator)
        return [{ offset: glyph.offset, end: glyph.end, right: glyph.x + glyph.width - line.x, fieldLeft: left, fieldRight: right,
          fieldCenter: (left + right) / 2, ...(decimal ? { decimalAnchor: decimal.x - line.x } : {}), leader: glyph.tab?.leader, leaderText: glyph.tab?.leaderText }]
      })),
      bars: lines.flatMap(line => (line.tabBars ?? []).map(position => position - line.x)),
      barLines: layout.lines.filter(line => block.children.some(child => child.id === (line.target.cellBlockId ?? line.target.blockId)) && line.tabBars?.length)
        .map(line => ({ positions: line.tabBars.map(position => position - line.x), text: line.glyphs.map(glyph => glyph.text).join('') })),
      font: documentCodeTabFont(paragraph), source: paragraph.metadata.officeCodeTabSource,
      transient: root.metadata?.officeCodeTabMetrics })
  },
  codeTabSceneBars: () => {
    const root = api.value.getModel(), paragraph = root.blocks.find(block => block.type === 'code').children[0], layout = layoutDocument(root, createTextMeasurer())
    return sceneFromDocument(root, layout, { width: 1440, height: 900, scrollLeft: 0, scrollTop: 0, zoom: 100 }, {
      selection: { anchor: { blockId: paragraph.id, offset: 0 }, focus: { blockId: paragraph.id, offset: 0 } }, focused: false, caretVisible: false, composing: false, images: new Map(),
    }).commands.filter(command => command.kind === 'line' && command.x1 === command.x2 && command.y2 > command.y1)
  },
  codeTabFontSize: size => {
    const block = api.value.getModel().blocks.find(block => block.type === 'code'), id = block.children[0].id
    const result = api.value.getParagraphs().find(paragraph => paragraph.getId() === id).setTextStyle({ fontSize: size }); sync(); return result
  },
  codeTabOfficeReopen: async () => {
    const current = api.value.getModel(), revision = api.value.getModelRevision(), before = copy(current)
    const outcome = await exportOfficeModel('document', current, { modelRevision: revision, isCurrent: () => api.value.getModelRevision() === revision })
    if (JSON.stringify(current) !== JSON.stringify(before)) throw new Error('Font preparation mutated the live document')
    const reopened = await parseOfficeFile(new File([outcome.bytes], 'font-tabs.docx'))
    if (reopened.kind !== 'document') throw new Error('The actual DOCX parser must return a document')
    studio.dispose(); studio = new OfficeStudio({ document: reopened.model, currentUserId: 'editor' }); studio.activateDocument(reopened.model.id)
    api.value = new FDocument(studio, reopened.model.id); sync()
    return copy({ warnings: outcome.warnings, bytes: outcome.bytes.byteLength, transient: current.metadata?.officeCodeTabMetrics })
  },
  unwrapQuote: id => { const result = api.value.getQuote(id).unwrap(); sync(); return result },
  paginationLayout: () => {
    const layout = layoutDocument(api.value?.getModel() ?? model.value, createTextMeasurer())
    return copy({ pages: layout.pages.map(page => ({ index: page.index, content: page.content })),
      lines: layout.lines.map(line => ({ blockId: line.target.cellBlockId ?? line.target.blockId, page: line.page,
        column: line.column, y: line.y, height: line.height, start: line.start, end: line.end })), containers: layout.containers })
  },
  selectHost: (id, host) => select(id, 0, id, 0, host),
  block: (id, host) => { const root = api.value?.getModel() ?? model.value; return copy(findDocumentBlock(host ? documentModelForBlockHost(root, host) : root, id)) },
  group: (id, host) => { const root = api.value?.getModel() ?? model.value; return copy(findDocumentBlock(host ? documentModelForBlockHost(root, host) : root, id).columns) },
  remoteRatios: ratios => { api.value.getColumnGroup('columns-three').setWidthRatios(ratios); sync() },
  columnResponsive: responsive => { const result = api.value.getColumnGroup('columns-two').setLayout('fixed', responsive); sync(); return result },
  undo: () => { const result = api.value.undo(); sync(); return result }, redo: () => { const result = api.value.redo(); sync(); return result },
  longSource: () => findDocumentBlock(api.value?.getModel() ?? model.value, 'long-code').children.map(block => block.runs.map(run => run.text).join('')).join('\\n'),
  changeSource: value => { api.value.getCode('code').setText(value); sync() },
  replaceSameSnapshot: () => { model.value = copy(model.value) },
  saveAndReopen: (paragraphId = 'code-p', host) => { const saved = api.value.save(); studio.dispose(); studio = new OfficeStudio({ document: copy(saved), currentUserId: 'editor' }); studio.activateDocument(saved.id); api.value = new FDocument(studio, saved.id); sync(); select(paragraphId, 0, paragraphId, 0, host); return copy(saved) },
  point: async (id, offset = 0, codeOffset = 0, host) => {
    while (!window.documentStructuredFixture.ready()) await new Promise(resolve => requestAnimationFrame(resolve))
    const viewport = document.querySelector('.document-scroll'), rect = viewport.getBoundingClientRect()
    const layout = documentLayoutForBlockHost(workbench.value.$refs.canvasRef.getLayout(), host)
    const line = layout.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === id && offset >= line.start && offset <= line.end)
    if (!line) throw new Error('Paragraph does not have current Canvas geometry')
    const glyph = line.glyphs.find(glyph => glyph.offset >= offset), shift = sceneOffset(layout, { width: rect.width, height: rect.height, scrollLeft: viewport.scrollLeft, scrollTop: viewport.scrollTop, zoom: 100 })
    return { x: rect.x + shift.x + (glyph?.x ?? line.x + line.width), y: rect.y + shift.y + line.y + line.height / 2 }
  },
}
const app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(DocumentWorkbench, { ref: workbench, modelValue: model.value, documentApi: api.value, canUndo: studio?.editor.canUndo, canRedo: studio?.editor.canRedo, ribbonVariant: variant.value, showHeader: true, showOutline: query.has('long-controls') ? false : undefined,
    'onUpdate:modelValue': next => model.value = next, onNotify: message => notices.push(message) }),
}) })
const i18n = createOfficeI18n(); i18n.global.locale.value = locale.value
app.use(i18n); app.provide(OfficeLocaleKey, locale); app.provide(OfficeTranslatorKey, (key, fallback) => translator.value(key, fallback)); app.mount('#app')
window.addEventListener('beforeunload', () => { characterCancellation?.dispose(); app.unmount(); studio?.dispose() }, { once: true })
</script></body></html>`

let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ configFile: false, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-structured-workbench-fixture',
    configureServer(vite) { vite.middlewares.use(fixturePath, async (_req, res, next) => {
      try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    }) },
  }], server: { host: '127.0.0.1', port: 0, hmr: false }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message)); await page.goto(baseURL)
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus()
})
afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const source = () => page.evaluate(() => window.documentStructuredFixture.source())
const history = () => page.evaluate(() => window.documentStructuredFixture.history())
async function contextProperty(blockId, name) {
  await page.waitForFunction(() => window.documentStructuredFixture.ready())
  const point = await page.evaluate(id => window.documentStructuredFixture.point(id), blockId)
  await page.mouse.click(point.x + 2, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name, exact: true }).click()
  return page.getByRole('dialog')
}

test('symbol and emoji popups execute the fixed value command in body and header Code with focus, themes, geometry and persistence', async () => {
  const header = { kind: 'story', sectionId: 'first', story: 'header' }
  for (const [variant, dark, query, paragraphId, host] of [['classic', false, '', 'code-p', undefined], ['grid', true, '?auxiliary', 'header-code-p', header]]) {
    for (const [itemId, title, value] of [['doc-emoji', '表情', '👨‍👩‍👧‍👦'], ['doc-symbol', '符号', '|a|e\u0301'], ['doc-symbol', '符号', ' '], ['doc-symbol', '符号', '\u00a0']]) {
      await page.goto(baseURL + query); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
      await page.evaluate(({ variant, dark, paragraphId, host }) => {
        window.documentStructuredFixture.variant(variant); window.documentStructuredFixture.dark(dark)
        window.documentStructuredFixture.select(paragraphId, 1, paragraphId, 3, host)
      }, { variant, dark, paragraphId, host })
      const before = await page.evaluate(({ paragraphId, host }) => window.documentStructuredFixture.block(paragraphId, host), { paragraphId, host })
      const previous = await history(), input = page.locator('.document-input-bridge')
      await input.focus()
      await page.getByRole('tab', { name: /^插\s*入$/ }).click()
      const button = page.locator(`[data-ribbon-item="${itemId}"]:visible button`).first()
      const background = await button.evaluate(element => getComputedStyle(element).backgroundColor)
      await button.hover()
      await expect.poll(() => button.evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(background)
      const geometry = await button.evaluate(element => {
        const button = element.getBoundingClientRect(), arrow = element.querySelector('.ribbon-dropdown-chevron').getBoundingClientRect()
        return { height: button.height, inside: arrow.left >= button.left && arrow.right <= button.right,
          center: Math.abs(arrow.top + arrow.height / 2 - button.top - button.height / 2) }
      })
      assert.equal(geometry.height, variant === 'classic' ? 28 : 24); assert.equal(geometry.inside, true); assert.ok(geometry.center <= 0.05)
      await button.click()
      const popup = page.getByRole('dialog', { name: title, exact: true })
      await expect(popup.locator('.ant-form')).toHaveCount(3)
      await expect(popup.locator('.document-character-picker .ant-spin')).toHaveCount(0)
      const cell = popup.locator('button[data-character-key]').first(), characterTitle = await cell.getAttribute('aria-label')
      await expect.poll(() => cell.evaluate(element => Math.round(element.getBoundingClientRect().height))).toBe(32)
      await page.mouse.move(0, 0); await cell.hover()
      try { await expect(page.getByRole('tooltip', { name: characterTitle, exact: true })).toBeVisible() }
      catch (error) {
        const state = await cell.evaluate(element => {
          const rect = element.getBoundingClientRect(), hit = document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2)
          return { value: element.dataset.characterValue, label: element.getAttribute('aria-label'), disabled: element.disabled,
            hit: hit?.outerHTML.slice(0, 500), tooltips: [...document.querySelectorAll('[role="tooltip"]')].map(item => item.textContent) }
        })
        throw new Error(JSON.stringify({ variant, title, value, characterTitle, state }), { cause: error })
      }
      await popup.getByRole('textbox', { name: '自定义字符', exact: true }).fill(value)
      await popup.getByRole('button', { name: /^插\s*入$/ }).click()
      await expect(popup).toBeHidden(); await expect(input).toBeFocused()
      const originalText = before.runs.map(run => run.text).join(''), expected = originalText.slice(0, 1) + value + originalText.slice(3)
      await expect.poll(() => page.evaluate(({ paragraphId, host }) => window.documentStructuredFixture.block(paragraphId, host).runs.map(run => run.text).join(''), { paragraphId, host })).toBe(expected)
      const events = await page.evaluate(() => window.documentStructuredFixture.commandEvents().filter(event => event.id === 'doc.command.insert-special-character' || event.id === 'doc.command.insert-text'))
      assert.deepEqual(events, ['before', 'after'].map(phase => ({ phase, id: 'doc.command.insert-special-character', value, unitId: 'structured-browser', kind: 'document' })))
      assert.equal((await history()).undo, previous.undo + 1)
      const location = await page.evaluate(() => window.documentStructuredFixture.selection())
      assert.equal(location.kind, 'body'); assert.equal(location.selection.focus.offset, 1 + value.length)
      assert.deepEqual(location.host, host)
      await page.evaluate(() => window.documentStructuredFixture.undo())
      assert.deepEqual(await page.evaluate(({ paragraphId, host }) => window.documentStructuredFixture.block(paragraphId, host), { paragraphId, host }), before)
      await page.evaluate(() => window.documentStructuredFixture.redo())
      await page.evaluate(({ paragraphId, host }) => window.documentStructuredFixture.saveAndReopen(paragraphId, host), { paragraphId, host })
      assert.equal(await page.evaluate(({ paragraphId, host }) => window.documentStructuredFixture.block(paragraphId, host).runs.map(run => run.text).join(''), { paragraphId, host }), expected)
    }
  }
})

async function openCharacterPicker(mode) {
  const picker = page.locator('.document-character-picker:visible[data-character-mode="' + mode + '"]')
  if (await picker.isVisible()) return picker
  await page.locator('[data-testid="workbench-ribbon"] [data-tab-id="insert"]').click()
  let trigger = page.locator('[data-ribbon-item="doc-' + mode + '"] .ribbon-button[aria-haspopup="dialog"]:visible')
  if (!await trigger.count()) {
    await page.locator('.ribbon-more-button:visible').click()
    trigger = page.locator('.ribbon-overflow-panel:visible [data-ribbon-item="doc-' + mode + '"] .ribbon-button[aria-haspopup="dialog"]')
  }
  await trigger.first().click()
  await expect(picker).toBeVisible()
  return picker
}
const characterSearch = picker => picker.locator('.document-character-picker__search input.ant-input')
const chosenCharacters = () => page.evaluate(() => window.documentStructuredFixture.characterPreferences())

test('catalog and uniform/mixed-tone inserts keep the real popup open, advance one caret and promote only accepted preferences', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 1))
  const before = await source(), previous = await history(), picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  const tone = picker.locator('button[data-tone-trigger]')
  await tone.click()
  const tones = page.locator('.document-character-picker__tone-menu:visible')
  await tones.locator('.ant-radio-button-wrapper').nth(3).click()
  await expect(tones).toBeHidden(); await expect(tone).toBeFocused()
  assert.equal((await chosenCharacters()).skinTone, '🏽')
  await search.fill('👍')
  const thumb = picker.locator('button[data-character-key][data-character-value="👍🏽"]')
  await thumb.click(); await thumb.click()
  await expect(picker).toBeVisible(); await expect(thumb).toHaveAttribute('aria-pressed', 'true')
  await expect.poll(source).toBe(before.slice(0, 1) + '👍🏽👍🏽' + before.slice(1))
  assert.equal((await history()).undo, previous.undo + 2)
  assert.equal((await chosenCharacters()).recentEmojis.filter(value => value.startsWith('👍')).length, 1)
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).not.toBeFocused()
  await search.fill('🤝')
  const variantsTrigger = picker.locator('button[data-variants-trigger]').first()
  await variantsTrigger.click()
  const variants = page.locator('.document-character-picker__variants:visible')
  const mixed = variants.locator('button[data-character-variant="🫱🏻‍🫲🏿"]')
  await expect(mixed).toBeVisible(); await mixed.focus(); await page.keyboard.press('Escape')
  await expect(variants).toBeHidden(); await expect(variantsTrigger).toBeFocused(); await expect(picker).toBeVisible()
  await variantsTrigger.click(); await mixed.click()
  await expect(picker).toBeVisible(); await expect(variantsTrigger).toBeFocused()
  await expect.poll(source).toBe(before.slice(0, 1) + '👍🏽👍🏽🫱🏻‍🫲🏿' + before.slice(1))
  const chosen = await chosenCharacters()
  assert.equal(chosen.activeEmoji, '🫱🏻‍🫲🏿'); assert.equal(chosen.recentEmojis[0], '🫱🏻‍🫲🏿')
  assert.equal((await history()).undo, previous.undo + 3)
  const payloads = await page.evaluate(() => window.documentStructuredFixture.characterPayloads())
  assert.deepEqual(payloads.map(item => [item.phase, item.value]), ['👍🏽', '👍🏽', '🫱🏻‍🫲🏿'].flatMap(value => [['before', value], ['after', value]]))
  assert.ok(payloads.every(item => !item.keys.includes('keepOpen') && !item.keys.includes('onResult')
    && !item.commandKeys.includes('keepOpen') && !item.commandKeys.includes('onResult')))
})

test('random catalog insertion and rejected commands preserve the popup and keep rejected values out of history and recents', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 1))
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  await search.fill('🦊')
  const fox = picker.locator('button[data-character-key][data-character-value="🦊"]')
  const before = await source(), state = await chosenCharacters(), previous = await history()
  await page.evaluate(() => window.documentStructuredFixture.denyCharacters()); await fox.click()
  await expect(picker).toBeVisible(); assert.equal(await source(), before); assert.deepEqual(await history(), previous)
  assert.deepEqual(await chosenCharacters(), state)
  await page.evaluate(() => window.documentStructuredFixture.permitCharacters())
  await fox.click(); await expect(picker).toBeVisible(); assert.equal((await chosenCharacters()).recentEmojis[0], '🦊')
  await picker.locator('button.document-character-picker__utility:not([data-tone-trigger])').click()
  const chosen = await chosenCharacters(), random = chosen.activeEmoji
  assert.equal(await page.evaluate(value => window.documentStructuredFixture.isCatalogEmoji(value), random), true)
  await expect.poll(source).toBe(before.slice(0, 1) + '🦊' + random + before.slice(1))
  assert.equal((await history()).undo, previous.undo + 2)
})

test('lazy localized search, RTL keyboard navigation and virtual-list tail retain full catalog access and react to theme changes', async () => {
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  for (const locale of ['en-US', 'ar-SA', 'ja-JP', 'zh-HK']) {
    await page.evaluate(locale => window.documentStructuredFixture.setLocale(locale), locale)
    const title = await page.evaluate(async locale => (await window.documentStructuredFixture.emojiLocale(locale)).emojiTitles['🦊'], locale)
    await search.fill(title)
    const fox = picker.locator('button[data-character-key][data-character-value="🦊"]')
    await expect(fox).toHaveAttribute('aria-label', title)
    await expect(picker).toHaveAttribute('dir', locale === 'ar-SA' ? 'rtl' : 'ltr')
  }
  await page.evaluate(() => window.documentStructuredFixture.setLocale('ar-SA')); await search.fill('')
  let first = picker.locator('button[data-character-key]').first()
  const firstKey = await first.getAttribute('data-character-key')
  await first.focus(); await page.keyboard.press('ArrowLeft')
  await expect(picker.locator('button[data-character-key]').nth(1)).toBeFocused()
  await first.focus(); await page.keyboard.press('End')
  const tail = await page.evaluate(() => window.documentStructuredFixture.emojiTail())
  await expect(picker.locator('button[data-character-key][data-character-value="' + tail + '"]')).toBeFocused()
  assert.ok(await picker.locator('button[data-character-key]').count() <= 140)
  await page.keyboard.press('Home'); first = picker.locator('button[data-character-key="' + firstKey + '"]'); await expect(first).toBeFocused()
  assert.equal(await first.evaluate(element => element.getBoundingClientRect().height), 32)
  const light = await picker.evaluate(element => getComputedStyle(element).color)
  await page.evaluate(() => window.documentStructuredFixture.dark(true))
  await expect.poll(() => picker.evaluate(element => getComputedStyle(element).color)).not.toBe(light)
  await expect(first).toBeFocused()
}, 60_000)

test('shared character hints follow the current cell and scrolling or changing the catalog clears only the active variant palette', async () => {
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  const hints = page.locator('.document-character-picker__shared-hint:visible')
  const cells = picker.locator('button[data-character-key]')
  await cells.nth(1).hover(); await cells.nth(2).hover()
  await expect(hints).toHaveCount(1)
  await expect(hints).toHaveText(await cells.nth(2).getAttribute('aria-label'))
  await search.focus(); await search.fill('🤝')
  await expect(hints).toHaveCount(0)
  const variantsTrigger = picker.locator('button[data-variants-trigger]').first()
  await variantsTrigger.focus(); await page.keyboard.press('Enter')
  const variants = page.locator('.document-character-picker__variants:visible')
  await expect(variants).toHaveCount(1)
  await expect(variants.locator('button').first()).toBeFocused()
  await expect(variantsTrigger).toHaveAttribute('aria-expanded', 'true')
  await page.keyboard.press('Escape')
  await expect(variants).toHaveCount(0); await expect(variantsTrigger).toBeFocused()
  await variantsTrigger.click(); await search.fill('')
  await expect(variants).toHaveCount(0)
  await picker.locator('button[data-variants-trigger]').first().click()
  await expect(variants).toHaveCount(1)
  await picker.locator('.document-character-picker__list').evaluate(list => {
    const scroller = [list, ...list.querySelectorAll('*')].find(element => element.scrollHeight > element.clientHeight + 1 && /auto|scroll/.test(getComputedStyle(element).overflowY))
    if (!scroller) throw new Error('Virtual character list has no scroll owner')
    scroller.scrollTop = scroller.scrollHeight / 2
    scroller.dispatchEvent(new Event('scroll'))
  })
  await expect(variants).toHaveCount(0); await expect(hints).toHaveCount(0)
  assert.ok(await picker.locator('button[data-character-key]').count() <= 140)
  await picker.locator('button[data-character-key]').first().focus(); await page.keyboard.press('End')
  const tail = await page.evaluate(() => window.documentStructuredFixture.emojiTail())
  await expect(picker.locator('button[data-character-key][data-character-value="' + tail + '"]')).toBeFocused()
  await page.locator('[data-tab-id="view"]:visible').click()
  await expect(hints).toHaveCount(0); await expect(variants).toHaveCount(0)
})

test('a failed lazy locale import keeps English search usable and exposes a retry without applying a stale language', async () => {
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  const localePath = '**/emoji-locales/fr-FR.generated.ts*'
  await page.route(localePath, route => route.abort('failed'))
  await page.evaluate(() => window.documentStructuredFixture.setLocale('fr-FR'))
  await expect(picker.locator('.ant-alert')).toBeVisible()
  await search.fill('fox'); await expect(picker.locator('button[data-character-key][data-character-value="🦊"]')).toBeVisible()
  await page.unroute(localePath); await picker.locator('.ant-alert button').click()
  const title = await page.evaluate(async () => (await window.documentStructuredFixture.emojiLocale('fr-FR')).emojiTitles['🦊'])
  await expect(picker.locator('.ant-alert')).toHaveCount(0)
  await expect(picker.locator('button[data-character-key][data-character-value="🦊"]')).toHaveAttribute('aria-label', title)
  await page.evaluate(() => { window.documentStructuredFixture.setLocale('ar-SA'); window.documentStructuredFixture.setLocale('ja-JP') })
  const currentTitle = await page.evaluate(async () => (await window.documentStructuredFixture.emojiLocale('ja-JP')).emojiTitles['🦊'])
  await expect(picker.locator('button[data-character-key][data-character-value="🦊"]')).toHaveAttribute('aria-label', currentTitle)
}, 60_000)

test('character preferences survive document switching and application reopening while content undo remains independent', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 1))
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  await search.fill('🦊'); await picker.locator('button[data-character-key][data-character-value="🦊"]').click()
  const chosen = await chosenCharacters(), after = await source()
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await chosenCharacters(), chosen)
  await page.evaluate(() => window.documentStructuredFixture.redo()); assert.equal(await source(), after)
  await page.evaluate(() => window.documentStructuredFixture.switchDocument('character-other'))
  assert.deepEqual(await chosenCharacters(), chosen); assert.equal((await history()).undo, 0)
  await page.evaluate(() => window.documentStructuredFixture.switchDocument('structured-browser'))
  assert.deepEqual(await chosenCharacters(), chosen); assert.equal(await source(), after)
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
  await openCharacterPicker('emoji'); assert.deepEqual(await chosenCharacters(), chosen)
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.storedCharacters()), chosen)
  assert.equal(await page.evaluate(() => JSON.stringify(window.documentStructuredFixture.publicSnapshot()).includes('character-preferences')), false)
})

test('table-cell catalog and custom inserts preserve the complete cell coordinate through two history entries and public reopening', async () => {
  await page.goto(baseURL + '?table'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(() => window.documentStructuredFixture.select('table-cell', 2))
  const before = await page.evaluate(() => window.documentStructuredFixture.block('table-cell')), previous = await history()
  const picker = await openCharacterPicker('symbol'), search = characterSearch(picker)
  await search.fill('|a|')
  await picker.locator('button[data-character-key][data-character-value="|a|"]').click(); await expect(picker).toBeVisible()
  const custom = 'e\u0301👨‍👩‍👧‍👦'
  await picker.getByRole('textbox', { name: '自定义字符', exact: true }).fill(custom)
  await picker.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect(picker).toBeHidden(); await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  const original = before.runs.map(run => run.text).join(''), expected = original.slice(0, 2) + '|a|' + custom + original.slice(2)
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.block('table-cell').runs.map(run => run.text).join('')), expected)
  const location = await page.evaluate(() => window.documentStructuredFixture.selection())
  assert.equal(location.selection.focus.blockId, 'table'); assert.equal(location.selection.focus.cellBlockId, 'table-cell')
  assert.equal(location.selection.focus.row, 0); assert.equal(location.selection.focus.col, 0)
  assert.equal(location.selection.focus.offset, 2 + '|a|'.length + custom.length); assert.equal((await history()).undo, previous.undo + 2)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('table-cell'))
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.block('table-cell').runs.map(run => run.text).join('')), expected)
})

test('continuous catalog inserts in a header Code paragraph retain the auxiliary host through history and public reopening', async () => {
  await page.goto(baseURL + '?auxiliary'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  await page.evaluate(host => window.documentStructuredFixture.select('header-code-p', 1, 'header-code-p', 1, host), host)
  const before = await page.evaluate(host => window.documentStructuredFixture.block('header-code-p', host), host), previous = await history()
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker)
  await search.fill('🦊')
  const fox = picker.locator('button[data-character-key][data-character-value="🦊"]')
  await fox.click(); await fox.click(); await expect(picker).toBeVisible()
  const expected = before.runs.map(run => run.text).join('').slice(0, 1) + '🦊🦊' + before.runs.map(run => run.text).join('').slice(1)
  const read = () => page.evaluate(host => window.documentStructuredFixture.block('header-code-p', host).runs.map(run => run.text).join(''), host)
  await expect.poll(read).toBe(expected)
  const location = await page.evaluate(() => window.documentStructuredFixture.selection())
  assert.deepEqual(location.host, host); assert.equal(location.selection.focus.blockId, 'header-code-p')
  assert.equal(location.selection.focus.offset, 1 + '🦊🦊'.length); assert.equal((await history()).undo, previous.undo + 2)
  const preferences = await chosenCharacters()
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await chosenCharacters(), preferences)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(host => window.documentStructuredFixture.saveAndReopen('header-code-p', host), host)
  assert.equal(await read(), expected); assert.deepEqual(await chosenCharacters(), preferences)
})

test('character search/custom composition guards and closed outer Ribbon popups cannot issue late insertions or retain nested popups', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 1))
  const picker = await openCharacterPicker('emoji'), search = characterSearch(picker), previous = await history(), before = await source()
  const custom = picker.getByRole('textbox', { name: '自定义字符', exact: true }), insert = picker.getByRole('button', { name: /^插\s*入$/ })
  await custom.fill('😀')
  await search.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })))
  await expect(insert).toBeDisabled(); await custom.press('Enter'); assert.equal(await source(), before); assert.deepEqual(await history(), previous)
  await search.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })))
  await custom.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })))
  await expect(insert).toBeDisabled(); await custom.press('Enter'); assert.equal(await source(), before)
  await custom.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })))
  await picker.locator('button[data-tone-trigger]').click(); await expect(page.locator('.document-character-picker__tone-menu:visible')).toBeVisible()
  await page.locator('[data-tab-id="view"]:visible').click()
  await expect(picker).toBeHidden(); await expect(page.locator('.document-character-picker__tone-menu:visible')).toHaveCount(0)
  assert.deepEqual(await history(), previous); assert.equal(await source(), before)
})

test('the character picker remains reachable from Ribbon More and keeps its actual rows within a narrow viewport', async () => {
  await page.setViewportSize({ width: 260, height: 900 })
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 1))
  await page.locator('[data-tab-id="insert"]:visible').click()
  await page.locator('.ribbon-more-button:visible').click()
  const trigger = page.locator('.ribbon-overflow-panel:visible [data-ribbon-item="doc-emoji"]').getByRole('button')
  try { await expect(trigger).toBeVisible() }
  catch (error) { await page.screenshot({ path: 'test-results/docs-narrow-character-current.png' }); throw new Error(error.message + '\n' + JSON.stringify(await page.locator('.ribbon-overflow-panel:visible').allTextContents())) }
  await trigger.click()
  const picker = page.locator('.document-character-picker:visible[data-character-mode="emoji"]')
  await expect(picker).toBeVisible()
  const bounds = await picker.evaluate(element => { const box = element.getBoundingClientRect(); return { left: box.left, right: box.right, width: box.width, viewport: innerWidth } })
  assert.ok(bounds.left >= 0); assert.ok(bounds.right <= bounds.viewport); assert.ok(bounds.width <= 420)
  const cell = picker.locator('button[data-character-key]').first()
  await expect.poll(() => cell.evaluate(element => Math.round(element.getBoundingClientRect().height))).toBe(32)
  await expect.poll(() => cell.evaluate(element => Math.round(element.getBoundingClientRect().width))).toBe(32)
  const rowBounds = await picker.locator('.document-character-picker__row').first().evaluate(row => ({ width: row.clientWidth,
    buttons: [...row.querySelectorAll('button[data-character-key]')].map(button => { const box = button.getBoundingClientRect(); return { left: box.left, right: box.right } }) }))
  assert.ok(rowBounds.buttons.length < 10)
  for (let index = 1; index < rowBounds.buttons.length; index++) assert.ok(rowBounds.buttons[index].left >= rowBounds.buttons[index - 1].right)
  await expect(picker.locator('.document-character-picker__categories .ant-select')).toBeVisible()
  assert.ok(await picker.locator('button[data-character-key]').count() <= 140)
  await cell.click(); await expect(picker).toBeVisible(); assert.equal((await history()).undo, 1)
})

test('code Tab and Shift+Tab use the current range and one undo item for each indentation action', async () => {

  await page.evaluate(() => window.documentStructuredFixture.select('code-last', 3, 'code-p', 1))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus()
  await page.keyboard.press('Tab')
  await expect.poll(source).toBe('\ta😀b\n\t  c'); assert.equal((await history()).undo, 1)
  await page.keyboard.press('Shift+Tab')
  await expect.poll(source).toBe('a😀b\n  c'); assert.equal((await history()).undo, 2)
})

test('code property dialog rejects a stale revision and a reopened document API', async () => {
  for (const action of ['change', 'reopen']) {
    const dialog = await contextProperty('code-p', '代码块属性')
    await dialog.locator('textarea').fill('local draft')
    await page.evaluate(action => action === 'change' ? window.documentStructuredFixture.changeSource('remote content') : window.documentStructuredFixture.saveAndReopen(), action)
    const before = await source(), previousHistory = await history()
    await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
    assert.equal(await source(), before); assert.deepEqual(await history(), previousHistory)
    await expect(dialog).toBeVisible()
    await dialog.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog).toBeHidden()
  }
})

test('standalone code settings accept a missing ID and reject replacement by an identical parent snapshot', async () => {
  await page.goto(baseURL + '?standalone=1')
  try { await page.waitForFunction(() => window.documentStructuredFixture?.ready()) }
  catch (error) {
    const state = await page.evaluate(() => {
      let view = document.querySelector('.document-input-bridge')?.__vueParentComponent
      while (view && view.type.__name !== 'DocumentCanvasViewport') view = view.parent
      let owner = view
      while (owner && owner.type.__name !== 'DocumentWorkbench') owner = owner.parent
      const v = view?.setupState, w = owner?.setupState
      return { viewError: v?.error, fonts: document.fonts.status, modelId: w?.model?.id,
        publication: w?.tocLayoutPublication && { complete: w.tocLayoutPublication.complete, pending: w.tocLayoutPublication.pending,
          currentSource: w.tocLayoutPublication.source === w.model },
        footer: !!w?.footerLayoutPublication, preview: !!v?.preview, inputActive: w?.inputStateActive }
    })
    throw new Error(error.message + '\n' + JSON.stringify(state))
  }
  let dialog = await contextProperty('code-p', '代码块属性')
  await dialog.locator('textarea').fill('accepted draft')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(dialog).toBeHidden()
  assert.equal(await source(), 'accepted draft')
  dialog = await contextProperty('code-p', '代码块属性')
  await dialog.locator('textarea').fill('stale draft')
  await page.evaluate(() => window.documentStructuredFixture.replaceSameSnapshot())
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  assert.equal(await source(), 'accepted draft'); await expect(dialog).toBeVisible()
})

for (const variant of [{ layout: 'classic', dark: false }, { layout: 'grid', dark: true }]) test(`${variant.layout} Code property composition rejects delayed opens and callbacks before one real commit`, async () => {
  await page.evaluate(value => { window.documentStructuredFixture.variant(value.layout); window.documentStructuredFixture.dark(value.dark) }, variant)
  const dialog = await contextProperty('code-p', '代码块属性')
  await page.evaluate(() => window.documentStructuredFixture.operation('doc.operation.edit-code-font', { blockId: 'code' }))
  const input = dialog.locator('textarea')
  await input.fill('中文草稿😀\n  done')
  const callbacks = await input.evaluateHandle(element => {
    for (let owner = element.__vueParentComponent; owner; owner = owner.parent) {
      if (owner.type.__name === 'DocumentCodeBlockPanel') return {
        apply: owner.subTree.props.onOk, cancel: owner.subTree.props.onCancel,
        afterOpen: owner.subTree.component.props.afterOpenChange, command: owner.vnode.props.onApply,
      }
    }
    throw new Error('The actual Code property component must be mounted')
  })
  await input.dispatchEvent('keydown', { key: 'Escape', isComposing: true, keyCode: 229 })
  await expect(dialog).toBeVisible()
  await input.dispatchEvent('compositionstart', { data: '中' })
  await expect(dialog.getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /^取\s*消$/ })).toBeDisabled()
  const before = await page.evaluate(() => window.documentStructuredFixture.snapshot()), previous = await history()
  const inputState = await page.evaluate(() => window.documentStructuredFixture.inputState())
  const commands = await page.evaluate(() => window.documentStructuredFixture.commandEvents())
  await callbacks.evaluate(value => {
    value.apply(); value.cancel(); value.afterOpen(true)
    value.command({ source: 'late callback', language: 'typescript', lineNumbers: true, tabSize: 4, wrap: true })
  })
  for (const operation of [
    { id: 'doc.operation.insert-code-block' },
    { id: 'doc.operation.edit-code-font', params: { blockId: 'code' } },
    { id: 'doc.operation.edit-code-settings', params: { blockId: 'code' } },
    { id: 'doc.operation.edit-structured-block', params: { blockId: 'code' } },
  ]) {
    await page.evaluate(value => window.documentStructuredFixture.operation(value.id, value.params), operation)
    await expect(dialog).toBeVisible(); await expect(input).toHaveValue('中文草稿😀\n  done')
    await expect(input).toBeFocused(); await expect(input).toBeEnabled()
    assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before)
    assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.inputState()), inputState)
    assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.commandEvents()), commands)
    assert.deepEqual(await history(), previous)
  }
  await input.press('Escape'); await expect(dialog).toBeVisible()
  await page.locator('.ant-modal-wrap').click({ position: { x: 4, y: 4 } }); await expect(dialog).toBeVisible()
  await input.focus(); await input.dispatchEvent('compositionend', { data: '' })
  await expect(dialog.getByRole('button', { name: /^应\s*用$/ })).toBeEnabled()
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  assert.equal(await source(), '中文草稿😀\n  done'); assert.equal((await history()).undo, previous.undo + 1)
  const after = await page.evaluate(() => window.documentStructuredFixture.snapshot())
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before)
  await contextProperty('code-p', '代码块属性'); await input.fill('cancelled source')
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog).toBeHidden()
  const cancelledHistory = await history()
  await callbacks.evaluate(value => {
    value.apply()
    value.command({ source: 'closed callback', language: 'typescript', lineNumbers: true, tabSize: 4, wrap: true })
  })
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before)
  assert.deepEqual(await history(), cancelledHistory)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), after)
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
  assert.equal(await source(), '中文草稿😀\n  done')
  await callbacks.dispose()
})

for (const variant of [{ layout: 'classic', dark: false }, { layout: 'grid', dark: true }]) test(`${variant.layout} inserted column count follows Form readOnly and retains the draft for a real commit`, async () => {
  await page.goto(baseURL + '?blank'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(value => {
    window.documentStructuredFixture.variant(value.layout); window.documentStructuredFixture.dark(value.dark)
    window.documentStructuredFixture.select('empty')
    window.documentStructuredFixture.operation('doc.operation.insert-column-group')
  }, variant)
  const dialog = page.getByRole('dialog', { name: '插入多栏组', exact: true }), count = dialog.getByRole('spinbutton', { name: /^栏\s*数$/ })
  await expect(dialog).toBeVisible(); await count.fill('4')
  const before = await page.evaluate(() => window.documentStructuredFixture.snapshot()), previous = await history()
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.dispatchEvent('compositionstart', { data: '中' })
  await expect(count).toBeDisabled(); await expect(count).toHaveValue('4')
  await expect(dialog.getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before)
  assert.deepEqual(await history(), previous)
  await input.dispatchEvent('compositionend', { data: '' })
  await expect(count).toBeEnabled(); await expect(count).toHaveValue('4')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(dialog).toBeHidden()
  await expect(input).toBeFocused()
  const after = await page.evaluate(() => window.documentStructuredFixture.snapshot())
  assert.equal(after.blocks[0].type, 'columns'); assert.equal(after.blocks[0].columns.columns.length, 4)
  assert.equal(after.blocks[0].columns.columns[0].blocks[0].id, 'empty')
  assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), after)
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('empty'))
  const reopened = await page.evaluate(() => window.documentStructuredFixture.snapshot())
  assert.equal(reopened.blocks[0].columns.columns.length, 4)
  assert.equal(reopened.blocks[0].columns.columns[0].blocks[0].id, 'empty')
})

for (const variant of [{ layout: 'classic', dark: false }, { layout: 'grid', dark: true }]) test(`${variant.layout} actual Code and Column Modal lifecycles focus their fields and restore Canvas after cancellation`, async () => {
  await page.evaluate(value => { window.documentStructuredFixture.variant(value.layout); window.documentStructuredFixture.dark(value.dark) }, variant)
  for (const request of [
    { id: 'doc.operation.edit-code-font', blockId: 'code', paragraphId: 'code-p', role: 'combobox', name: '代码块等宽字体' },
    { id: 'doc.operation.edit-code-settings', blockId: 'code', paragraphId: 'code-p', role: 'spinbutton', name: '代码块缩进空格数' },
    { id: 'doc.operation.edit-structured-block', blockId: 'columns-three', paragraphId: 'columns-three-p-0' },
  ]) {
    await page.evaluate(value => window.documentStructuredFixture.select(value.paragraphId), request)
    const before = await page.evaluate(() => window.documentStructuredFixture.snapshot()), previous = await history()
    const location = await page.evaluate(() => window.documentStructuredFixture.selection())
    await page.getByRole('textbox', { name: '文档名称', exact: true }).focus()
    await page.evaluate(value => window.documentStructuredFixture.operation(value.id, { blockId: value.blockId }), request)
    const dialog = page.getByRole('dialog')
    await expect(dialog).toBeVisible()
    if (request.role) await expect(dialog.getByRole(request.role, { name: request.name, exact: true })).toBeFocused()
    if (request.blockId === 'code') await dialog.locator('textarea').fill('cancelled Code draft')
    if (request.blockId === 'columns-three') await dialog.getByRole('spinbutton', { name: '栏间距', exact: true }).fill('32')
    await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
    await expect(dialog).toBeHidden()
    await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
    assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before)
    assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.selection()), location)
    assert.deepEqual(await history(), previous)
  }
})

test('structured properties keep ant controls in both themes and return focus after applying a current edit', async () => {
  for (const dark of [false, true]) {
    await page.evaluate(dark => window.documentStructuredFixture.dark(dark), dark)
    const dialog = await contextProperty('code-p', '代码块属性')
    await expect(dialog.locator('.ant-input-number')).toHaveCount(1)
    await expect(dialog.getByRole('switch')).toHaveCount(2)
    await dialog.locator('textarea').fill(dark ? 'dark edit' : 'light edit')
    await dialog.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(dialog).toBeHidden()
    await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
    assert.equal(await source(), dark ? 'dark edit' : 'light edit')
  }
})

test('synthetic composition in the editor blocks a property commit and preserves the current code', async () => {
  const dialog = await contextProperty('code-p', '代码块属性'), before = await source()
  await dialog.locator('textarea').fill('must not commit')
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.dispatchEvent('compositionstart', { data: '中' })
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  assert.equal(await source(), before); await expect(dialog).toBeVisible()
  await input.dispatchEvent('compositionend', { data: '' })
})

const group = (id = 'columns-three') => page.evaluate(id => window.documentStructuredFixture.group(id), id)
async function boundary(id = 'columns-three') {
  await page.evaluate(id => window.documentStructuredFixture.select(id + '-p-0'), id)
  const handle = page.locator('[data-document-column-group="' + id + '"][data-document-column-boundary="0"]').first()
  await expect(handle).toBeVisible(); return handle
}
async function drag(handle, delta) {
  const box = await handle.boundingBox()
  assert.ok(box)
  const x = box.x + box.width / 2, y = box.y + Math.min(20, box.height / 2)
  await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + delta, y, { steps: 4 })
}

test('column drag previews without content history, commits once on release, and Escape cancels a later gesture', async () => {
  const handle = await boundary(), before = await group(), previous = await history()
  await drag(handle, 36)
  await expect(page.locator('.structured-column-guide')).toBeVisible()
  assert.deepEqual(await group(), before); assert.deepEqual(await history(), previous)
  await page.mouse.up()
  await expect.poll(group).not.toEqual(before)
  assert.equal((await history()).undo, previous.undo + 1)
  const after = await group(), committedHistory = await history(), later = await boundary()
  await drag(later, -28); await page.keyboard.press('Escape'); await page.mouse.up()
  await expect(page.locator('.structured-column-guide')).toHaveCount(0)
  assert.deepEqual(await group(), after); assert.deepEqual(await history(), committedHistory)
  await page.evaluate(() => window.documentStructuredFixture.undo()); await expect.poll(group).toEqual(before)
  await page.evaluate(() => window.documentStructuredFixture.redo()); await expect.poll(group).toEqual(after)
})

test('keyboard boundary edits keep the other column weight and use the same one-command history', async () => {
  const handle = await boundary(), before = await group(), previous = await history()
  await handle.press('Shift+ArrowRight')
  await expect.poll(group).not.toEqual(before)
  const next = await group()
  assert.equal(next.columns[2].widthRatio, before.columns[2].widthRatio)
  assert.ok(Math.abs(next.columns[0].widthRatio + next.columns[1].widthRatio - 2) < 1e-8)
  assert.equal((await history()).undo, previous.undo + 1)
})

test('column property dimensions use ant number fields in both themes and persist through save/reopen', async () => {
  for (const dark of [false, true]) {
    await page.evaluate(dark => window.documentStructuredFixture.dark(dark), dark)
    await boundary('columns-two')
    await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: /^属\s*性$/ }).click()
    const dialog = page.getByRole('dialog'), previous = await history(), padding = dark ? 12 : 10, minimum = dark ? 108 : 96
    const paddingInput = dialog.getByRole('spinbutton', { name: '栏水平内边距', exact: true }), heightInput = dialog.getByRole('spinbutton', { name: '栏最小高度', exact: true })
    await expect(paddingInput.locator('xpath=ancestor::div[contains(@class,"ant-input-number")][1]')).toBeVisible()
    await paddingInput.fill(String(padding)); await heightInput.fill(String(minimum))
    await dialog.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(dialog).toBeHidden()
    const config = await group('columns-two')
    assert.equal(config.horizontalPadding, padding); assert.equal(config.minHeight, minimum); assert.equal((await history()).undo, previous.undo + 1)
    await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
    await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
    assert.equal((await group('columns-two')).horizontalPadding, padding); assert.equal((await group('columns-two')).minHeight, minimum)
  }
})

test('nowrap code Slider keeps a stable maximum and view-only history, then allows real editing at the scrolled end', async () => {
  for (const dark of [false, true]) {
    await page.evaluate(dark => { window.documentStructuredFixture.dark(dark); window.documentStructuredFixture.select('long-code-p') }, dark)
    const slider = page.locator('[data-document-code-block="long-code"]').getByRole('slider', { name: '代码块水平滚动', exact: true }).first()
    await expect(slider).toBeVisible()
    const before = await page.evaluate(() => window.documentStructuredFixture.snapshot()), previous = await history(), maximum = await slider.getAttribute('aria-valuemax')
    assert.ok(Number(maximum) > 0)
    await slider.press('End'); await expect.poll(async () => Number(await slider.getAttribute('aria-valuenow'))).toBeGreaterThan(Number(maximum) - 2)
    assert.equal(await slider.getAttribute('aria-valuemax'), maximum)
    await slider.press('Home'); await expect(slider).toHaveAttribute('aria-valuenow', '0'); assert.equal(await slider.getAttribute('aria-valuemax'), maximum)
    await slider.press('End')
    assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot()), before); assert.deepEqual(await history(), previous)
    const offset = Number(await slider.getAttribute('aria-valuenow')), text = await page.evaluate(() => window.documentStructuredFixture.longSource())
    const point = await page.evaluate(({ length, offset }) => window.documentStructuredFixture.point('long-code-p', length, offset), { length: text.length, offset })
    await page.mouse.click(point.x - 1, point.y)
    try { await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused() }
    catch (error) {
      const state = await page.evaluate(point => {
        const element = document.elementFromPoint(point.x - 1, point.y), viewport = document.querySelector('.document-scroll')
        return { target: element?.outerHTML.slice(0, 400), active: document.activeElement?.outerHTML.slice(0, 200),
          selection: window.documentStructuredFixture.inputState(), scroll: { left: viewport.scrollLeft, top: viewport.scrollTop } }
      }, point)
      throw new Error(error.message + '\n' + JSON.stringify({ dark, point, offset, textLength: text.length, state }))
    }
    await page.keyboard.press('End'); await page.keyboard.insertText('Z')
    await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.longSource())).toBe(text + 'Z')
    assert.equal((await history()).undo, previous.undo + 1)
  }
})

test('floating language and paragraph insertion menus publish actual commands and preserve source paragraphs', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p'))
  const before = await source(), previous = await history(), toolbar = page.locator('[data-document-structured-toolbar]')
  await toolbar.getByRole('button', { name: '代码块语言选择', exact: true }).click()
  const controls = page.locator('.document-code-controls:visible')
  await chooseAntSelect(page, controls.getByRole('combobox', { name: '代码块语言', exact: true }), 'Rust')
  await controls.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.snapshot().blocks.find(block => block.id === 'code').code.language)).toBe('rust')
  assert.equal(await source(), before); assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.select('tail'))
  const count = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks.filter(block => block.type === 'quote').length), earlier = await history()
  await page.locator('[data-document-paragraph-insert]').getByRole('button', { name: '段落操作', exact: true }).click()
  await page.screenshot({ path: 'test-results/docs-structured-paragraph-menu-current.png' })
  await page.locator('.ant-dropdown:visible').getByText('在段落下方插入', { exact: true }).hover()
  await page.getByRole('menuitem', { name: '引用块', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.snapshot().blocks.filter(block => block.type === 'quote').length)).toBe(count + 1)
  const snapshot = await page.evaluate(() => window.documentStructuredFixture.snapshot()), tail = snapshot.blocks.findIndex(block => block.id === 'tail')
  assert.equal(snapshot.blocks[tail].runs.map(run => run.text).join(''), 'Outside')
  assert.equal(snapshot.blocks[tail + 1].type, 'quote'); assert.ok(snapshot.blocks[tail + 1].children[0].runs)
  assert.equal((await history()).undo, earlier.undo + 1)
})

test('source replacement closes a floating menu and a detached stale action cannot overwrite the newer ratios', async () => {
  await boundary()
  await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: '高级块操作', exact: true }).click()
  const stale = await page.getByRole('menuitem', { name: '各栏等宽', exact: true }).elementHandle()
  assert.ok(stale)
  await page.evaluate(() => window.documentStructuredFixture.remoteRatios([2, 1, 1]))
  const newer = await group(), previous = await history()
  await expect(page.getByRole('menuitem', { name: '各栏等宽', exact: true })).toHaveCount(0)
  await stale.evaluate(element => element.click())
  assert.deepEqual(await group(), newer); assert.deepEqual(await history(), previous)
})

test('real header column geometry supports drag, property edits and save/reopen through the same document history', async () => {
  await page.goto(baseURL + '?auxiliary=1'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus()
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  await page.evaluate(host => window.documentStructuredFixture.selectHost('header-columns-p-0', host), host)
  const handle = page.locator('[data-document-column-group="header-columns"][data-document-column-boundary="0"]').first()
  await expect(handle).toBeVisible()
  const initial = await page.evaluate(host => window.documentStructuredFixture.group('header-columns', host), host), body = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), previous = await history()
  await drag(handle, 28)
  assert.deepEqual(await page.evaluate(host => window.documentStructuredFixture.group('header-columns', host), host), initial); assert.deepEqual(await history(), previous)
  await page.mouse.up()
  await expect.poll(() => page.evaluate(host => window.documentStructuredFixture.group('header-columns', host), host)).not.toEqual(initial)
  assert.equal((await history()).undo, previous.undo + 1)
  await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: /^属\s*性$/ }).click()
  const dialog = page.getByRole('dialog')
  await dialog.getByRole('spinbutton', { name: '栏水平内边距', exact: true }).fill('12')
  await dialog.getByRole('spinbutton', { name: '栏最小高度', exact: true }).fill('96')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(dialog).toBeHidden()
  const updated = await page.evaluate(host => window.documentStructuredFixture.group('header-columns', host), host)
  assert.equal(updated.horizontalPadding, 12); assert.equal(updated.minHeight, 96); assert.equal((await history()).undo, previous.undo + 2)
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), body)
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
  const reopened = await page.evaluate(host => window.documentStructuredFixture.group('header-columns', host), host)
  assert.deepEqual({ ...reopened, columns: undefined }, { ...updated, columns: undefined })
  const columnContent = group => group.columns.map(column => ({ id: column.id, blocks: column.blocks.map(block => ({ id: block.id, type: block.type, style: { indentStart: 0, indentEnd: 0, indentFirstLine: block.style.indent ?? 0, hanging: 0, spacingRule: 'auto', ...block.style },
    runs: block.runs.map(({ metadata: _metadata, ...run }) => run) })) }))
  assert.deepEqual(columnContent(reopened), columnContent(updated))
  await page.evaluate(host => window.documentStructuredFixture.selectHost('header-columns-p-0', host), host)
  await expect(page.locator('[data-document-column-group="header-columns"][data-document-column-boundary="0"]').first()).toBeVisible()
})

const block = (id = 'code', host) => page.evaluate(({ id, host }) => window.documentStructuredFixture.block(id, host), { id, host })
const controls = () => page.locator('.document-code-controls:visible')
async function chooseCodeOption(name, label) {
  await chooseAntSelect(page, controls().getByRole('combobox', { name, exact: true }), label)
}

test('desktop Code long font and author language remain inside the right edge with full Ant tooltips', async () => {
  await page.setViewportSize({ width: 900, height: 900 })
  await page.goto(baseURL + '?long-controls=1'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const values = await page.evaluate(() => window.documentStructuredFixture.codeControlValues), before = await block(), previous = await history()
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  for (const [dark, variant] of [[false, 'classic'], [true, 'grid']]) {
    await page.evaluate(({ dark, variant }) => {
      window.documentStructuredFixture.dark(dark); window.documentStructuredFixture.variant(variant); window.documentStructuredFixture.select('code-p')
    }, { dark, variant })
    await input.focus()
    const toolbar = page.locator('[data-document-structured-toolbar]'); await expect(toolbar).toBeVisible()
    const bounds = await toolbar.evaluate(element => {
      const rectangle = element.getBoundingClientRect(), viewport = element.closest('.document-canvas-viewport').getBoundingClientRect()
      return { left: rectangle.left, right: rectangle.right, viewportLeft: viewport.left, viewportRight: viewport.right, viewportWidth: viewport.width }
    })
    assert.ok(bounds.viewportWidth > 640); assert.ok(bounds.left >= bounds.viewportLeft + 8 - 1); assert.ok(bounds.right <= bounds.viewportRight - 8 + 1)
    for (const [name, value, field] of [['代码块字体', values.fontFamily, '代码块等宽字体'], ['代码块语言选择', values.language, '代码块语言']]) {
      const trigger = toolbar.getByRole('button', { name, exact: true })
      await expect(trigger.locator('.structured-code-control__label')).toHaveText(value)
      const geometry = await trigger.evaluate(element => {
        const button = element.getBoundingClientRect(), label = element.querySelector('.structured-code-control__label'), text = label.getBoundingClientRect()
        const style = getComputedStyle(element)
        return { width: button.width, left: button.left, right: button.right, textLeft: text.left, textRight: text.right,
          innerLeft: button.left + parseFloat(style.borderLeftWidth) + parseFloat(style.paddingLeft),
          innerRight: button.right - parseFloat(style.borderRightWidth) - parseFloat(style.paddingRight), clipped: label.scrollWidth > label.clientWidth }
      })
      assert.ok(geometry.width <= 119); assert.ok(geometry.left >= bounds.left + 4 - 1); assert.ok(geometry.right <= bounds.right - 4 + 1)
      assert.ok(geometry.textLeft >= geometry.innerLeft - 1); assert.ok(geometry.textRight <= geometry.innerRight + 1); assert.equal(geometry.clipped, true)
      await trigger.hover(); await expect(page.getByRole('tooltip').filter({ hasText: value })).toHaveText(value)
      const hovered = await trigger.boundingBox(); assert.ok(hovered); assert.ok(Math.abs(hovered.width - geometry.width) <= 1)
      await expect(input).toBeFocused(); await trigger.click()
      await expect(controls().getByRole('combobox', { name: field, exact: true })).toBeVisible()
      await controls().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(controls()).toHaveCount(0); await expect(input).toBeFocused()
    }
    assert.deepEqual(await block(), before); assert.deepEqual(await history(), previous)
  }
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
  assert.equal((await block()).code.language, values.language); assert.equal((await block()).children[0].runs[0].fontFamily, values.fontFamily)
})

test('desktop Code font Popover uses Ant controls in both themes, cancels without history, and applies real font formatting', async () => {
  for (const dark of [false, true]) {
    await page.evaluate(dark => { window.documentStructuredFixture.dark(dark); window.documentStructuredFixture.select('code-p') }, dark)
    const sourceBefore = await source(), before = await block(), previous = await history(), font = dark ? 'Courier New' : 'Menlo'
    await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: '代码块字体', exact: true }).click()
    await expect(page.locator('.ant-popover:visible .ant-form')).toBeVisible()
    await chooseCodeOption('代码块等宽字体', font)
    await controls().getByRole('button', { name: /^取\s*消$/ }).click()
    assert.deepEqual(await block(), before); assert.deepEqual(await history(), previous)
    await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
    await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: '代码块字体', exact: true }).click()
    await chooseCodeOption('代码块等宽字体', font); await controls().getByRole('button', { name: /^应\s*用$/ }).click()
    await expect.poll(async () => (await block()).children[0].runs[0].fontFamily).toBe(font)
    const current = await block()
    assert.ok(current.children.every(child => child.metadata.documentCodeFontFamily === font && child.runs.every(run => run.fontFamily === font && run.eastAsiaFontFamily === font)))
    assert.equal(await source(), sourceBefore); assert.equal((await history()).undo, previous.undo + 1)
    await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await block(), before)
    await page.evaluate(() => window.documentStructuredFixture.redo()); assert.deepEqual(await block(), current)
    await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
    const reopened = await block(); assert.deepEqual(reopened.code, current.code)
    assert.ok(reopened.children.every(child => child.runs.every(run => run.fontFamily === font && run.eastAsiaFontFamily === font)))
    assert.equal(await source(), sourceBefore)
  }
})

test('desktop Code More edits all four settings once and preserves source and font runs', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p'))
  const before = await block(), previous = await history()
  await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: '高级块操作', exact: true }).click()
  await chooseCodeOption('代码块语言', 'Ruby')
  await controls().getByRole('switch', { name: '代码块自动换行', exact: true }).click()
  await controls().getByRole('switch', { name: '代码块显示行号', exact: true }).click()
  await controls().getByRole('spinbutton', { name: '代码块缩进空格数', exact: true }).fill('2')
  await controls().getByRole('button', { name: /^应\s*用$/ }).click()
  await expect.poll(async () => (await block()).code).toEqual({ language: 'ruby', wrap: false, showLineNumbers: false, tabSize: 2 })
  assert.deepEqual((await block()).children, before.children); assert.equal((await history()).undo, previous.undo + 1)
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await block(), before)
  await page.evaluate(() => window.documentStructuredFixture.redo()); assert.equal((await block()).code.tabSize, 2)
})

test('mobile Code font and More use bottom Ant Drawers and return focus to the current Canvas input', async () => {
  await page.setViewportSize({ width: 390, height: 844 })
  await page.evaluate(() => { window.documentStructuredFixture.dark(true); window.documentStructuredFixture.select('code-p') })
  const previous = await history(), toolbar = page.locator('[data-document-mobile-toolbar="true"]')
  await toolbar.getByRole('button', { name: '代码块字体', exact: true }).click()
  const drawer = page.getByRole('dialog'); await expect(drawer.locator('.ant-form')).toBeVisible()
  await chooseCodeOption('代码块等宽字体', 'Consolas'); await controls().getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(drawer).toBeHidden(); assert.equal((await block()).children[0].runs[0].fontFamily, 'Consolas')
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  await toolbar.getByRole('button', { name: '高级块操作', exact: true }).click()
  await expect(drawer).toBeVisible(); await controls().getByRole('spinbutton', { name: '代码块缩进空格数', exact: true }).fill('3')
  await controls().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(drawer).toBeHidden()
  assert.equal((await block()).code.tabSize, 3); assert.equal((await history()).undo, previous.undo + 2)
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  await toolbar.getByRole('button', { name: '代码块语言选择', exact: true }).click()
  await expect(drawer).toBeVisible(); await controls().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(drawer).toBeHidden()
  assert.equal((await history()).undo, previous.undo + 2)
})

test('detached Code property controls cannot submit after selection or source has changed', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p'))
  await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: '代码块字体', exact: true }).click()
  await chooseCodeOption('代码块等宽字体', 'Menlo')
  const stale = await controls().getByRole('button', { name: /^应\s*用$/ }).elementHandle(); assert.ok(stale)
  await page.evaluate(() => window.documentStructuredFixture.select('quote-p'))
  await expect(controls()).toHaveCount(0)
  const before = await block(), previous = await history()
  await stale.evaluate(element => element.click())
  assert.deepEqual(await block(), before); assert.deepEqual(await history(), previous)
  await page.evaluate(() => window.documentStructuredFixture.select('code-p'))
  await page.locator('[data-document-structured-toolbar]').getByRole('button', { name: '高级块操作', exact: true }).click()
  const oldApply = await controls().getByRole('button', { name: /^应\s*用$/ }).elementHandle(); assert.ok(oldApply)
  await page.evaluate(() => window.documentStructuredFixture.changeSource('remote value'))
  await expect(controls()).toHaveCount(0)
  const newer = await block(), at = await history(); await oldApply.evaluate(element => element.click())
  assert.deepEqual(await block(), newer); assert.deepEqual(await history(), at)
})

test('paragraph T converts Code without a nested wrapper and mobile empty-paragraph insertion creates real content', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('code-p'))
  const before = await block(), previous = await history()
  await page.locator('[data-document-paragraph-insert]').getByRole('button', { name: '段落操作', exact: true }).click()
  await page.screenshot({ path: 'test-results/docs-structured-code-paragraph-menu-current.png' })
  await page.locator('.ant-dropdown:visible').getByText('转换段落', { exact: true }).hover()
  await page.getByRole('menuitem', { name: '引用块', exact: true }).click()
  await expect.poll(async () => (await block()).type).toBe('quote')
  const converted = await block()
  assert.deepEqual(converted.children.map(child => ({ id: child.id, runs: child.runs })), before.children.map(child => ({ id: child.id, runs: child.runs })))
  assert.deepEqual(converted.children.map(child => [child.style.keepLines, child.style.keepNext, child.style.widowControl]), [[true, true, true], [true, false, true]])
  assert.equal(converted.id, before.id)
  assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await block(), before)
  await page.setViewportSize({ width: 390, height: 844 }); await page.goto(baseURL + '?blank=1')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready()); await page.evaluate(() => window.documentStructuredFixture.select('empty'))
  await page.locator('[data-document-paragraph-menu="quick-insert"]').getByRole('button', { name: '段落操作', exact: true }).click()
  const drawer = page.getByRole('dialog'); await expect(drawer).toBeVisible()
  await drawer.getByRole('menuitem', { name: /^插\s*入$/ }).click()
  await drawer.getByRole('menuitem', { name: '代码块', exact: true }).click(); await expect(drawer).toBeHidden()
  const current = await page.evaluate(() => window.documentStructuredFixture.snapshot())
  assert.equal(current.blocks[0].type, 'code'); assert.equal(current.blocks[0].children[0].id, 'empty'); assert.equal((await history()).undo, 1)
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
})

test('table-below Canvas menu inserts a real Quote or three-column group after the table and preserves its cells', async () => {
  await page.goto(baseURL + '?table=1'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(() => window.documentStructuredFixture.select('table-cell'))
  const before = await block('table'), previous = await history(), trigger = page.locator('[data-document-table-below-insert][data-document-table-id="table"]')
  await expect(trigger).toBeVisible(); await trigger.getByRole('button', { name: '在表格下方插入', exact: true }).click()
  await page.getByRole('menuitem', { name: '引用块', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.snapshot().blocks[1].type)).toBe('quote')
  assert.deepEqual(await block('table'), before); assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => { window.documentStructuredFixture.undo(); window.documentStructuredFixture.select('table-cell') })
  await trigger.getByRole('button', { name: '在表格下方插入', exact: true }).click()
  await page.locator('.ant-dropdown:visible').getByText('分栏', { exact: true }).hover(); await page.getByRole('menuitem', { name: '3 栏', exact: true }).click()
  const current = await page.evaluate(() => window.documentStructuredFixture.snapshot())
  assert.equal(current.blocks[1].type, 'columns'); assert.equal(current.blocks[1].columns.columns.length, 3)
  assert.deepEqual(await block('table'), before); assert.equal((await history()).undo, previous.undo + 1)
})

test('the actual table-below Ant menu inserts a divider in the structural gap and shares history and save/reopen', async () => {
  await page.goto(baseURL + '?table=1'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(() => { window.documentStructuredFixture.dark(true); window.documentStructuredFixture.select('table-cell', 2) })
  const before = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), previous = await history()
  await page.locator('[data-document-table-below-insert][data-document-table-id="table"]').getByRole('button', { name: '在表格下方插入', exact: true }).click()
  await page.getByRole('menuitem', { name: '分隔线', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.snapshot().blocks[1].type)).toBe('divider')
  const changed = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks)
  const persistedContent = value => JSON.parse(JSON.stringify({ body: value.body, tableSource: value.tableSource }))
  const publicChanged = persistedContent(await page.evaluate(() => window.documentStructuredFixture.publicSnapshot()))
  assert.deepEqual(changed[0], before[0]); assert.deepEqual(changed.slice(2), before.slice(1))
  assert.equal((await history()).undo, previous.undo + 1)
  assert.ok((await page.evaluate(() => window.documentStructuredFixture.commandEvents())).some(event => event.phase === 'after' && event.id === 'doc.command.insert-horizontal-line-bellow'))
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), before)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('after-table'))
  assert.deepEqual(persistedContent(await page.evaluate(() => window.documentStructuredFixture.publicSnapshot())), publicChanged)
})

test('the content-gap line stays outside the selected complete container and a stale Ant menu cannot insert at its old target', async () => {
  await page.evaluate(() => window.documentStructuredFixture.select('quote-p', 2))
  const before = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), previous = await history()
  await page.locator('[data-document-content-insert]').getByRole('button', { name: '在下方插入内容', exact: true }).click()
  await page.getByRole('menuitem', { name: '分隔线', exact: true }).click()
  await expect.poll(() => page.evaluate(() => {
    const blocks = window.documentStructuredFixture.snapshot().blocks, index = blocks.findIndex(block => block.id === 'quote')
    return blocks[index + 1]?.type
  })).toBe('divider')
  const changed = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), index = before.findIndex(block => block.id === 'quote')
  assert.deepEqual(changed[index], before[index]); assert.deepEqual(changed.slice(0, index + 1), before.slice(0, index + 1))
  assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), before)
  const undoneHistory = await history()
  await page.evaluate(() => window.documentStructuredFixture.select('quote-p', 2))
  await page.locator('[data-document-content-insert]').getByRole('button', { name: '在下方插入内容', exact: true }).click()
  const stale = await page.getByRole('menuitem', { name: '分隔线', exact: true }).elementHandle(); assert.ok(stale)
  await page.evaluate(() => window.documentStructuredFixture.select('code-p'))
  await stale.evaluate(element => element.click())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), before)
  assert.deepEqual(await history(), undoneHistory)
})

test('auxiliary content-insert menu stays in the header and shares the root document history', async () => {
  await page.goto(baseURL + '?auxiliary=1'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  await page.evaluate(host => window.documentStructuredFixture.selectHost('header-code-p', host), host)
  const body = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), sourceBefore = await block('header-code', host), previous = await history()
  await page.locator('[data-document-content-insert]').getByRole('button', { name: '在下方插入内容', exact: true }).click()
  await page.getByRole('menuitem', { name: '标注块', exact: true }).click()
  const current = await page.evaluate(() => window.documentStructuredFixture.snapshot().sectionHeaderFooters.first.storyContent.header.blocks)
  const index = current.findIndex(value => value.id === 'header-code')
  assert.equal(current[index + 1].type, 'callout'); assert.deepEqual(await block('header-code', host), sourceBefore)
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), body)
  assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await block('header-code', host), sourceBefore)
})

const paginationLayout = () => page.evaluate(() => window.documentStructuredFixture.paginationLayout())
const pagesFor = (layout, id) => [...new Set(layout.lines.filter(line => line.blockId === id).map(line => line.page))]
const paginationCheckbox = (panel, field) => panel.locator('[data-document-pagination-field="' + field + '"]')
async function openPaginationSettings(locale = 'zh-CN') {
  const point = await page.evaluate(() => window.documentStructuredFixture.point('pagination-first'))
  await page.mouse.click(point.x + 1, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: locale === 'en-US' ? 'Paragraph settings' : '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]'); await expect(panel).toBeVisible(); return panel
}

test('a fitting Quote moves its real Canvas content and decoration together while retaining UTF-16 input positions', async () => {
  await page.goto(baseURL + '?pagination=fitting'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const layout = await paginationLayout(), quote = await block('pagination-quote')
  assert.deepEqual(pagesFor(layout, 'pagination-before'), [0]); assert.deepEqual(pagesFor(layout, 'pagination-first'), [1])
  assert.deepEqual(pagesFor(layout, 'pagination-last'), [1]); assert.equal(quote.children[1].style.keepNext, false)
  assert.equal((await block('tail')).style.keepLines, undefined)
  const frames = layout.containers.filter(frame => frame.blockId === quote.id)
  assert.equal(frames.length, 1); assert.equal(frames[0].page, 1)
  const first = layout.lines.find(line => line.blockId === 'pagination-first')
  assert.ok(frames[0].y < first.y); await expect(page.locator('.document-surface canvas').first()).toBeVisible()
  const point = await page.evaluate(() => window.documentStructuredFixture.point('pagination-first', 8))
  await page.mouse.click(point.x + 0.1, point.y)
  const location = await page.evaluate(() => window.documentStructuredFixture.selection())
  assert.equal(location.kind, 'body'); assert.equal(location.selection.focus.blockId, 'pagination-first'); assert.equal(location.selection.focus.offset, 8)
  assert.equal((await history()).undo, 0)
})

test('four pagination settings use Ant checkboxes and mixed selections share one command in both themes and locales', async () => {
  for (const [locale, dark] of [['zh-CN', false], ['en-US', true]]) {
    await page.goto(baseURL + '?pagination=fitting&locale=' + locale); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
    await page.evaluate(dark => window.documentStructuredFixture.dark(dark), dark)
    const panel = await openPaginationSettings(locale)
    await expect(panel.locator('.ant-form')).toBeVisible(); await expect(panel.locator('[data-document-pagination-field]')).toHaveCount(4)
    for (const field of ['keepLines', 'keepNext', 'widowControl', 'pageBreakBefore']) {
      const checkbox = paginationCheckbox(panel, field)
      assert.ok(await checkbox.evaluate(element => !!element.closest('.ant-checkbox-wrapper') || !!element.querySelector('.ant-checkbox')))
    }
    await expect(panel.getByText(locale === 'en-US' ? 'Page break before' : '段前分页', { exact: true })).toBeVisible()
    await page.evaluate(() => window.documentStructuredFixture.select('pagination-first', 0, 'tail', 7))
    const mixed = panel.getByRole('checkbox', { name: locale === 'en-US' ? 'Keep lines together' : '段中不分页', exact: true })
    await expect(mixed).toBeChecked({ indeterminate: true })
    const before = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), previous = await history()
    await mixed.click()
    await expect.poll(async () => [(await block('pagination-first')).style.keepLines, (await block('pagination-last')).style.keepLines, (await block('tail')).style.keepLines]).toEqual([false, false, false])
    assert.equal((await history()).undo, previous.undo + 1)
    const after = await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks)
    await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), before)
    await page.evaluate(() => window.documentStructuredFixture.redo()); assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.snapshot().blocks), after)
    await panel.getByRole('button', { name: locale === 'en-US' ? 'Close paragraph settings' : '关闭段落设置', exact: true }).click()
    await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
    await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('pagination-first'))
    assert.equal((await block('pagination-first')).style.keepLines, false); assert.equal((await block('pagination-last')).style.keepLines, false)
  }
})

test('synthetic paragraph-panel composition defers a pagination patch until one committed history item', async () => {
  await page.goto(baseURL + '?pagination=fitting'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const panel = await openPaginationSettings(), previous = await history(), before = await block('pagination-first')
  await panel.dispatchEvent('compositionstart', { data: '中' })
  await panel.getByRole('checkbox', { name: '与下段同页', exact: true }).click()
  assert.deepEqual(await block('pagination-first'), before); assert.deepEqual(await history(), previous)
  await panel.dispatchEvent('keydown', { key: 'Escape', isComposing: true, keyCode: 229 }); await expect(panel).toBeVisible()
  await panel.dispatchEvent('compositionend', { data: '' })
  await expect.poll(async () => (await block('pagination-first')).style.keepNext).toBe(false)
  assert.equal((await history()).undo, previous.undo + 1)
  await panel.getByRole('button', { name: '关闭段落设置', exact: true }).click()
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
})

test('public modes preserve Quote rules through body save/reopen and only Traditional applies keeping', async () => {
  for (const flavor of [0, 1, 2]) {
    await page.goto(baseURL + '?pagination=fitting&flavor=' + flavor); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
    const snapshot = await page.evaluate(() => window.documentStructuredFixture.publicSnapshot()), expectedPage = flavor === 1 ? 1 : 0
    assert.equal(snapshot.documentStyle.documentFlavor, flavor)
    assert.deepEqual(pagesFor(await paginationLayout(), 'pagination-first'), [expectedPage])
    const saved = await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('pagination-first'))
    assert.equal(saved.documentStyle.documentFlavor, flavor)
    assert.deepEqual((await block('pagination-quote')).children.map(child => [child.style.keepLines, child.style.keepNext, child.style.widowControl]), [[true, true, true], [true, false, true]])
    assert.deepEqual(pagesFor(await paginationLayout(), 'pagination-first'), [expectedPage])
    await page.evaluate(() => window.documentStructuredFixture.unwrapQuote('pagination-quote'))
    const reopened = await page.evaluate(() => window.documentStructuredFixture.publicSnapshot())
    const first = reopened.body.paragraphs.find(paragraph => paragraph.paragraphId === 'pagination-first').paragraphStyle
    assert.equal(first.keepLines, undefined); assert.equal(first.keepNext, undefined); assert.equal(first.widowControl, undefined)
  }
})

test('an oversized Quote splits into visible Canvas fragments without generating empty decorated pages', async () => {
  await page.goto(baseURL + '?pagination=oversized'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await block('pagination-quote'), layout = await paginationLayout(), lines = layout.lines.filter(line => line.blockId === 'pagination-first')
  assert.equal(lines.length, 15); assert.ok(pagesFor(layout, 'pagination-first').length > 1)
  for (const frame of layout.containers.filter(frame => frame.blockId === 'pagination-quote')) assert.ok(lines.some(line => line.page === frame.page))
  for (const current of layout.pages) assert.ok(layout.lines.some(line => line.page === current.index))
  assert.deepEqual(await block('pagination-quote'), before); assert.equal((await history()).undo, 0)
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('pagination-first'))
  assert.equal((await paginationLayout()).lines.filter(line => line.blockId === 'pagination-first').length, 15)
})

test('real Canvas Enter updates the old and new last Quote rules with shared undo, redo and body persistence', async () => {
  await page.goto(baseURL + '?pagination=fitting'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(() => window.documentStructuredFixture.select('pagination-last', 10))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus()
  const before = await block('pagination-quote'), previous = await history()
  await page.keyboard.press('Enter')
  await expect.poll(async () => (await block('pagination-quote')).children.length).toBe(3)
  const current = await block('pagination-quote')
  assert.deepEqual(current.children.map(child => child.style.keepNext), [true, true, false])
  assert.equal((await block('tail')).style.keepNext, undefined); assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await block('pagination-quote'), before)
  await page.evaluate(() => window.documentStructuredFixture.redo()); assert.deepEqual(await block('pagination-quote'), current)
  await page.evaluate(id => window.documentStructuredFixture.saveAndReopen(id), current.children[2].id)
  assert.deepEqual((await block('pagination-quote')).children.map(child => child.style.keepNext), [true, true, false])
})

test('hydrated native Code uses real Canvas input and preserves native properties through shared history and public reopen', async () => {
  await page.goto(baseURL + '?native-structures'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await block('code'), point = await page.evaluate(() => window.documentStructuredFixture.point('code-p', 1)), previous = await history()
  assert.equal(before.type, 'code'); assert.match(before.metadata.officeStructureBoundary.rawSdtPr, /f:value="keep"/)
  await page.mouse.click(point.x, point.y); await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('Z')
  await expect.poll(source).toBe('aZ😀b\n  c'); assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.equal(await source(), 'a😀b\n  c')
  await page.evaluate(() => window.documentStructuredFixture.redo()); assert.equal(await source(), 'aZ😀b\n  c')
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
  const after = await block('code'); assert.equal(await source(), 'aZ😀b\n  c')
  assert.deepEqual(after.metadata.officeStructureBoundary, before.metadata.officeStructureBoundary)
  assert.deepEqual(after.metadata.officeStructureNative, before.metadata.officeStructureNative)
})

test('all four hydrated native container kinds participate in Canvas layout and themed Quote editing', async () => {
  await page.goto(baseURL + '?native-structures'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(() => { window.documentStructuredFixture.dark(true); window.documentStructuredFixture.variant('grid') })
  const layout = await paginationLayout(), ids = new Set(layout.containers.map(container => container.blockId))
  for (const id of ['code', 'quote', 'callout', 'columns-two']) assert.ok(ids.has(id), id)
  const before = await block('quote'), point = await page.evaluate(() => window.documentStructuredFixture.point('quote-p', 0))
  await page.mouse.click(point.x, point.y); await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('Office ')
  await expect.poll(async () => (await block('quote-p')).runs.map(run => run.text).join('')).toBe('Office Quoted text')
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.deepEqual(await block('quote'), before)
  await page.evaluate(() => window.documentStructuredFixture.redo()); await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('quote-p'))
  assert.equal((await block('quote')).type, 'quote'); assert.equal((await block('callout')).type, 'callout'); assert.equal((await block('columns-two')).type, 'columns')
})

test('hydrated native stack columns use actual narrow Canvas geometry and shared responsive history before editing and reopen', async () => {
  await page.goto(baseURL + '?native-structures&native-stack'); await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const frame = async () => (await paginationLayout()).containers.find(container => container.blockId === 'columns-two')
  assert.equal((await frame()).columnGroup.stacked, true); assert.ok(Math.abs((await frame()).width - 200) < 0.1)
  const before = await block('columns-two'), previous = await history()
  await page.evaluate(() => window.documentStructuredFixture.columnResponsive('shrink'))
  assert.equal((await frame()).columnGroup.stacked, false); assert.deepEqual((await frame()).columnGroup.widths, [150, 150])
  assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); assert.equal((await frame()).columnGroup.stacked, true)
  const point = await page.evaluate(() => window.documentStructuredFixture.point('columns-two-p-1', 0))
  await page.mouse.click(point.x, point.y); await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('Word ')
  await expect.poll(async () => (await block('columns-two-p-1')).runs.map(run => run.text).join('')).toBe('Word Right')
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('columns-two-p-1'))
  assert.equal((await frame()).columnGroup.stacked, true)
  assert.equal((await block('columns-two-p-1')).runs.map(run => run.text).join(''), 'Word Right')
  assert.deepEqual((await block('columns-two')).metadata.officeStructureNative, before.metadata.officeStructureNative)
})

test.each(['Consolas', 'Courier New'])('code tabs use browser-selected %s metrics through native DOCX export and reopening', async family => {
  await page.goto(baseURL + '?tab-metrics&code-font=' + encodeURIComponent(family))
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  const initialHistory = await history()
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 1))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('x')
  await expect.poll(() => source()).toBe('ix\tWW\t😀')
  assert.equal((await history()).undo, initialHistory.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); await expect.poll(() => source()).toBe('i\tWW\t😀')
  await page.evaluate(() => window.documentStructuredFixture.redo()); await expect.poll(() => source()).toBe('ix\tWW\t😀')
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(before.font.family, family); assert.equal(before.tabs.length, 2); assert.equal(before.transient, undefined)
  for (const tab of before.tabs) {
    assert.equal(tab.end - tab.offset, 1)
    assert.ok(Math.abs(tab.right / before.step - Math.round(tab.right / before.step)) < 1e-6)
  }
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.ok(outcome.bytes > 0); assert.equal(outcome.transient, undefined)
  assert.equal(outcome.warnings.some(warning => warning.code === 'DOCX_CODE_TAB_METRICS_MISSING'), false)
  const after = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(after.text, before.text); assert.deepEqual(after.font, before.font); assert.equal(after.source.version, 1)
  assert.equal(after.tabs.length, before.tabs.length)
  after.tabs.forEach((tab, index) => assert.ok(Math.abs(tab.right - before.tabs[index].right) <= 1 / 15 + 1e-6))
  assert.equal(after.transient, undefined)
}, 120_000)

test('a code font size edit invalidates native tabs, records one history step and remeasures on the next Office export', async () => {
  await page.goto(baseURL + '?tab-metrics')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()), previous = await history()
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.codeTabFontSize(18)), true)
  const changed = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(changed.font.sizePt, 18); assert.notEqual(changed.step, before.step)
  assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual((await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())).font, before.font)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => warning.code === 'DOCX_CODE_TAB_METRICS_MISSING'), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(reopened.font.sizePt, 18); assert.equal(reopened.source.font.sizePt, 18)
  assert.equal(reopened.transient, undefined); assert.equal(reopened.text, before.text)
}, 120_000)

test('native code right/center tabs and leaders retain their Canvas anchors through input, history and real Office reopening', async () => {
  await page.goto(baseURL + '?native-code-tabs')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  const assertAnchors = state => {
    assert.equal(state.tabs.length, 3)
    assert.ok(Math.abs(state.tabs[0].fieldRight - 120) < 1e-6)
    assert.ok(Math.abs(state.tabs[1].fieldCenter - 200) < 1e-6)
    assert.ok(Math.abs(state.tabs[2].fieldLeft - 280) < 1e-6)
    assert.equal(state.tabs[0].leader, 'dots'); assert.equal(state.tabs[1].leader, 'dashes')
    assert.ok(state.tabs[0].leaderText.length > 0); assert.ok(state.tabs[1].leaderText.length > 0)
  }
  assertAnchors(await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()))
  const before = await history()
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 2))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('X')
  await expect.poll(() => source()).toBe('i\tXWord\tCenter\tTail')
  assert.equal((await history()).undo, before.undo + 1)
  assertAnchors(await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()))
  await page.evaluate(() => window.documentStructuredFixture.undo()); await expect.poll(() => source()).toBe('i\tWord\tCenter\tTail')
  await page.evaluate(() => window.documentStructuredFixture.redo())
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => ['DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assertAnchors(reopened); assert.equal(reopened.text, 'i\tXWord\tCenter\tTail'); assert.equal(reopened.transient, undefined)
}, 120_000)

test('native decimal anchors and bar-only paragraphs survive real Canvas input, history and Office export/reopening', async () => {
  await page.goto(baseURL + '?decimal-code-tabs')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  const assertGeometry = state => {
    assert.equal(state.tabs.length, 1); assert.ok(Math.abs(state.tabs[0].decimalAnchor - 120) < 1e-6)
    assert.deepEqual(state.bars, [200]); assert.equal(state.barLines.length, 2)
    assert.ok(state.barLines.some(line => line.text === 'No tabs' && line.positions[0] === 200))
  }
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()), previous = await history()
  assertGeometry(before); assert.ok((await page.evaluate(() => window.documentStructuredFixture.codeTabSceneBars())).length >= 2)
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 2))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('9')
  await expect.poll(() => source()).toBe(before.text.slice(0, 2) + '9' + before.text.slice(2) + '\nNo tabs')
  assert.equal((await history()).undo, previous.undo + 1); assertGeometry(await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()))
  await page.evaluate(() => window.documentStructuredFixture.undo()); await page.evaluate(() => window.documentStructuredFixture.redo())
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => ['DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE', 'DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assertGeometry(reopened); assert.equal(reopened.transient, undefined)
  assert.ok((await page.evaluate(() => window.documentStructuredFixture.codeTabSceneBars())).length >= 2)
}, 120_000)

test('native LTR start/end retain actual logical stop types after Canvas input and real DOCX export/parse', async () => {
  await page.goto(baseURL + '?native-code-tabs&logical-code-tabs')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()), previous = await history()
  assert.equal(before.source.stops[0].alignment, 'end'); assert.equal(before.source.stops[2].alignment, 'start')
  assert.ok(Math.abs(before.tabs[0].fieldRight - 120) < 1e-6); assert.ok(Math.abs(before.tabs[2].fieldLeft - 280) < 1e-6)
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 2))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('X')
  await expect.poll(() => source()).toBe('i\tXWord\tCenter\tTail'); assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); await page.evaluate(() => window.documentStructuredFixture.redo())
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => ['DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE', 'DOCX_CODE_RTL_TABS_UNMAPPED', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(reopened.source.direction, 'ltr'); assert.equal(reopened.source.stops[0].alignment, 'end'); assert.equal(reopened.source.stops[2].alignment, 'start')
  assert.ok(Math.abs(reopened.tabs[0].fieldRight - 120) < 1e-6); assert.ok(Math.abs(reopened.tabs[2].fieldLeft - 280) < 1e-6)
  assert.equal(reopened.text, 'i\tXWord\tCenter\tTail'); assert.equal(reopened.transient, undefined)
}, 120_000)

test('a native implicit decimal cell aligns real text and caret without inserting a tab through input history and Office reopening', async () => {
  await page.goto(baseURL + '?implicit-code-tabs')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()), previous = await history()
  assert.equal(before.tabs.length, 0); assert.equal(before.firstGlyphOffset, 0); assert.ok(Math.abs(before.implicitDecimalAnchor - 120) < 1e-6)
  await page.evaluate(() => window.documentStructuredFixture.select('code-p', 0))
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('9')
  await expect.poll(() => source()).toBe('9' + before.text + '\nNo tabs'); assert.equal((await history()).undo, previous.undo + 1)
  const changed = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(changed.tabs.length, 0); assert.ok(Math.abs(changed.implicitDecimalAnchor - 120) < 1e-6)
  await page.evaluate(() => window.documentStructuredFixture.undo()); await page.evaluate(() => window.documentStructuredFixture.redo())
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => ['DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(reopened.text, '9' + before.text); assert.equal(reopened.tabs.length, 0); assert.equal(reopened.firstGlyphOffset, 0)
  assert.ok(Math.abs(reopened.implicitDecimalAnchor - 120) < 1e-6); assert.equal(reopened.transient, undefined)
}, 120_000)

test.each([false, true])('manual implicit decimal lines preserve actual input, history, native stops and Office reopening (Unicode break %s)', async unicode => {
  await page.goto(baseURL + '?implicit-code-tabs&implicit-lines' + (unicode ? '&unicode-break' : ''))
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()), previous = await history()
  assert.equal(before.physicalLines.length, 2); assert.equal(before.tabs.length, 0)
  assert.ok(before.physicalLines.every(line => Math.abs(line.decimalAnchor - 120) < 1e-6 && line.firstGlyphOffset === line.start))
  await page.evaluate(offset => window.documentStructuredFixture.select('code-p', offset), before.physicalLines[1].start)
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).focus(); await page.keyboard.insertText('9')
  const changed = before.text.slice(0, before.physicalLines[1].start) + '9' + before.text.slice(before.physicalLines[1].start)
  await expect.poll(() => source()).toBe(changed + '\nNo tabs'); assert.equal((await history()).undo, previous.undo + 1)
  await page.evaluate(() => window.documentStructuredFixture.undo()); await expect.poll(() => source()).toBe(before.text + '\nNo tabs')
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen())
  const saved = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(saved.text, changed); assert.equal(saved.tabs.length, 0)
  assert.ok(saved.physicalLines.every(line => Math.abs(line.decimalAnchor - 120) < 1e-6 && line.firstGlyphOffset === line.start))
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => ['DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(reopened.text, changed.replaceAll('\u2028', '\n')); assert.equal(reopened.tabs.length, 0)
  assert.equal(reopened.physicalLines.length, 2); assert.ok(reopened.physicalLines.every(line => Math.abs(line.decimalAnchor - 120) < 1e-6))
  assert.equal(reopened.transient, undefined)
}, 120_000)

test('wrapped implicit decimal lines keep each source character once through a real font command, history and Office reopening', async () => {
  await page.goto(baseURL + '?implicit-code-tabs&implicit-wrap')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry()), previous = await history()
  assert.ok(before.physicalLines.length > 2); assert.equal(before.tabs.length, 0)
  assert.equal(before.physicalLines.map(line => line.text).join(''), before.text)
  assert.ok(before.physicalLines.every(line => line.firstGlyphOffset === line.start && line.end > line.start))
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.codeTabFontSize(18)), true)
  assert.equal((await history()).undo, previous.undo + 1)
  const changed = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(changed.text, before.text); assert.ok(changed.physicalLines.length >= before.physicalLines.length)
  assert.equal(changed.physicalLines.map(line => line.text).join(''), changed.text)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual((await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())).physicalLines, before.physicalLines)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(outcome.warnings.some(warning => ['DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeTabGeometry())
  assert.equal(reopened.text, before.text); assert.equal(reopened.tabs.length, 0)
  assert.equal(reopened.physicalLines.map(line => line.text).join(''), before.text)
  assert.ok(reopened.physicalLines.every(line => line.firstGlyphOffset === line.start && line.end > line.start))
  assert.equal(reopened.transient, undefined)
}, 120_000)

test('header Code uses the real formatted PAGE width through a public font command, history, internal save and native Office reopening', async () => {
  await page.goto(baseURL + '?code-field-tabs')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry()), previous = await history(), host = await page.evaluate(() => window.documentStructuredFixture.codeFieldHost())
  assert.equal(before.lines.length, 1); assert.match(before.lines[0].text, /^XVI/)
  assert.equal(before.fields[0].cachedResult, '8888'); assert.ok(Math.abs(before.lines[0].decimalAnchor - 120) < 1e-6)
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.codeFieldFontSize(18)), true)
  assert.equal((await history()).undo, previous.undo + 1)
  const changed = await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry())
  assert.equal(changed.sourceText, before.sourceText); assert.match(changed.lines[0].text, /^XVI/)
  assert.ok(changed.lines[0].glyphs.every(glyph => glyph.fontSize === 18)); assert.ok(Math.abs(changed.lines[0].decimalAnchor - 120) < 1e-6)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry()), before)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(host => window.documentStructuredFixture.saveAndReopen('header-field-p', host), host)
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry()), changed)
  const exported = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.equal(exported.warnings.some(warning => ['DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED', 'DOCX_CODE_TAB_METRICS_MISSING'].includes(warning.code)), false)
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry())
  assert.equal(reopened.sourceText, before.sourceText); assert.match(reopened.lines[0].text, /^XVI/)
  assert.equal(reopened.fields[0].instruction.trim(), 'PAGE \\*ROMAN'); assert.equal(reopened.fields[0].cachedResult, '8888')
  assert.ok(Math.abs(reopened.lines[0].decimalAnchor - 120) < 1e-6)
}, 120_000)

test('an unsupported numeric field in header Code keeps current text and each source boundary through formatting and Office reopening', async () => {
  await page.goto(baseURL + '?code-field-tabs&unknown-field')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry())
  assert.match(before.lines[0].text, /^actual/); assert.equal(before.fields[0].cachedResult, 'stale')
  assert.deepEqual(before.lines[0].glyphs.slice(0, 6).map(glyph => glyph.offset), [0, 1, 2, 3, 4, 5])
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.codeFieldFontSize(18)), true)
  const changed = await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry())
  assert.equal(changed.sourceText, before.sourceText); assert.match(changed.lines[0].text, /^actual/)
  await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  const reopened = await page.evaluate(() => window.documentStructuredFixture.codeFieldGeometry())
  assert.equal(reopened.sourceText, before.sourceText); assert.match(reopened.lines[0].text, /^actual/)
  assert.equal(reopened.fields[0].cachedResult, 'actual'); assert.equal(reopened.fields[0].instruction.trim(), 'PAGE \\# "0.00"')
  assert.deepEqual(reopened.lines[0].glyphs.slice(0, 6).map(glyph => glyph.offset), [0, 1, 2, 3, 4, 5])
}, 120_000)

test('native numeric field locks preserve source values, then a registered unlock command restores live pages with one undoable history entry', async () => {
  await page.goto(baseURL + '?native-field-lock')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry()), previous = await history()
  assert.deepEqual(before.headers, ['19 / 88', '19 / 88']); assert.deepEqual(before.glyphText, before.headers)
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.nativeFieldLock(false)), true)
  assert.equal((await history()).undo, previous.undo + 1)
  const unlocked = await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry())
  assert.deepEqual(unlocked.headers, ['19 / 2', '20 / 2']); assert.deepEqual(unlocked.glyphText, unlocked.headers)
  assert.deepEqual(unlocked.fields.map(field => field.cachedResult), ['19', '88'])
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry()), before)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('native-body'))
  assert.deepEqual(await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry()), unlocked)
  await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  const reopened = await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry())
  assert.deepEqual(reopened.headers, unlocked.headers); assert.deepEqual(reopened.glyphText, reopened.headers)
  assert.deepEqual(reopened.fields.map(field => field.cachedResult), ['19', '88']); assert.ok(reopened.fields.every(field => field.locked !== true))
}, 120_000)

test('native locked numeric caches and their actual field locks survive real Office export and reopening on every physical page', async () => {
  await page.goto(baseURL + '?native-field-lock')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry())
  await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  const reopened = await page.evaluate(() => window.documentStructuredFixture.nativeFieldGeometry())
  assert.deepEqual(reopened.headers, before.headers); assert.deepEqual(reopened.glyphText, reopened.headers)
  assert.deepEqual(reopened.fields.map(field => field.cachedResult), ['19', '88']); assert.ok(reopened.fields.every(field => field.locked === true))
}, 120_000)

test('Canvas body, cell and header paragraph frames survive actual input, history and snapshot reopening in both themes', async () => {
  await page.goto(baseURL + '?paragraph-borders')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry()), previous = await history()
  const owners = { 'border-first': 'top', 'border-last': 'bottom', 'border-cell-first': 'top', 'border-cell-last': 'bottom',
    'border-header-first': 'top', 'border-header-last': 'bottom' }
  for (const [id, side] of Object.entries(owners)) assert.equal(before.rules.filter(rule => rule.id === id && rule.side === side).length, 2)
  for (const id of ['border-first', 'border-cell-first', 'border-header-first']) {
    assert.equal(before.rules.filter(rule => rule.id === id && rule.side === 'between').length, 2)
  }
  assert.deepEqual(before.editor, before.printing)
  assert.ok(before.editor.some(command => command.color === '#317951' && command.x1 === command.x2 && command.y2 > command.y1 && command.width === 0.375))
  await page.evaluate(() => window.documentStructuredFixture.dark(true))
  await expect.poll(() => page.evaluate(async () => JSON.stringify((await window.documentStructuredFixture.paragraphBorderGeometry()).rules))).toBe(JSON.stringify(before.rules))
  const position = await page.evaluate(() => window.documentStructuredFixture.point('border-first', 0))
  await page.mouse.click(position.x, position.y)
  await page.keyboard.type('X')
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.block('border-first').runs.map(run => run.text).join(''))).toBe('XBody first')
  assert.equal((await history()).undo, previous.undo + 1)
  const changed = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())
  assert.deepEqual(changed.rules, before.rules)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.block('border-first').runs.map(run => run.text).join(''))).toBe('Body first')
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('border-first'))
  await page.waitForFunction(() => window.documentStructuredFixture.ready())
  const reopened = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())
  assert.deepEqual(reopened.rules, before.rules); assert.deepEqual(reopened.editor, reopened.printing)
})

test('a long Canvas paragraph keeps its original group bounds through physical pages and actual DOCX writer/parser reopening', async () => {
  await page.goto(baseURL + '?paragraph-borders&border-pages')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())
  assert.ok(before.pages.length >= 3)
  assert.equal(before.rules.filter(rule => rule.id === 'border-first' && rule.side === 'top').length, 2)
  assert.equal(before.rules.filter(rule => rule.id === 'border-last' && rule.side === 'bottom').length, 2)
  for (const page of before.pages.slice(0, 3)) for (const side of ['left', 'right']) {
    assert.ok(before.rules.some(rule => rule.id === 'border-first' && rule.side === side && rule.page === page.index))
  }
  assert.deepEqual(before.editor, before.printing)
  const outcome = await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  assert.ok(outcome.bytes > 0)
  await page.waitForFunction(() => window.documentStructuredFixture.ready())
  const reopened = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())
  for (const scope of ['body', 'cell', 'story']) {
    assert.ok(reopened.rules.some(rule => rule.scope === scope && rule.side === 'top'))
    assert.ok(reopened.rules.some(rule => rule.scope === scope && rule.side === 'bottom'))
  }
  assert.deepEqual(reopened.editor, reopened.printing)
  assert.ok(reopened.rules.every(rule => rule.vertical ? rule.width === 0.5 : rule.height === 0.5))
}, 120_000)

test('the public paragraph setStyle command changes the Canvas group and shares real history, snapshot and DOCX reopening', async () => {
  await page.goto(baseURL + '?paragraph-borders')
  await page.waitForFunction(() => window.documentStructuredFixture?.ready())
  const before = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry()), previous = await history()
  assert.equal(await page.evaluate(() => window.documentStructuredFixture.paragraphBorderPublicStyle(1)), true)
  const changed = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())
  assert.equal((await history()).undo, previous.undo + 1)
  assert.ok(changed.rules.some(rule => rule.id === 'border-first' && rule.side === 'top' && rule.height === 1))
  assert.ok(changed.rules.some(rule => rule.id === 'border-last' && rule.side === 'top'))
  assert.equal(changed.rules.some(rule => rule.id === 'border-first' && rule.side === 'between'), false)
  assert.deepEqual(changed.editor, changed.printing)
  await page.evaluate(() => window.documentStructuredFixture.undo())
  assert.deepEqual((await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())).rules, before.rules)
  await page.evaluate(() => window.documentStructuredFixture.redo())
  await page.evaluate(() => window.documentStructuredFixture.saveAndReopen('border-first'))
  await page.waitForFunction(() => window.documentStructuredFixture.ready())
  assert.deepEqual((await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())).rules, changed.rules)
  await page.evaluate(() => window.documentStructuredFixture.codeTabOfficeReopen())
  await page.waitForFunction(() => window.documentStructuredFixture.ready())
  const reopened = await page.evaluate(() => window.documentStructuredFixture.paragraphBorderGeometry())
  assert.ok(reopened.rules.some(rule => rule.scope === 'body' && rule.side === 'top' && rule.height === 1))
  assert.deepEqual(reopened.editor, reopened.printing)
}, 120_000)
