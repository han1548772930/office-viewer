import assert from 'node:assert/strict'
import { test, afterAll } from 'vitest'
import { createServer } from 'vite'
import { appendDocumentTableCell } from '../../src/features/document/rendering/document-table-scene.ts'

const vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom' })
const { hitTestChecklist, layoutDocument } = await vite.ssrLoadModule('/packages/office-studio/src/features/document/layout/document-layout.ts')
const { sceneFromDocument } = await vite.ssrLoadModule('/packages/office-studio/src/features/document/rendering/document-scene.ts')
const { retainDocumentCaretScene } = await vite.ssrLoadModule('/packages/office-studio/src/features/document/rendering/document-caret-scene.ts')
const { createCanvas2DDriver } = await vite.ssrLoadModule('/packages/office-studio/src/rendering/canvas2d.ts')
const { createTable } = await vite.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')

afterAll(() => vite.close())

function paragraph(id, text) {
  return {
    id,
    type: 'paragraph',
    level: 0,
    runs: [{ id: `${id}-run`, text, bold: false, italic: false, underline: false, strike: false, color: '#172033', fontFamily: 'Arial', fontSize: 11 }],
    style: { align: 'left', indent: 0, lineHeight: 1.5, spaceBefore: 0, spaceAfter: 8 },
    metadata: {},
  }
}

function model() {
  return {
    kind: 'document',
    id: 'scene-document',
    name: 'Scene contract',
    blocks: [paragraph('first', 'First page text'), { ...paragraph('break', ''), type: 'pageBreak', runs: [] }, paragraph('second', 'Second page text')],
    page: { width: 794, height: 1123, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72 },
    modified: false,
    wordCount: 29,
  }
}

function sceneAt(documentModel, scrollTop, options = {}) {
  const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  const selection = { anchor: { blockId: 'first', offset: 2 }, focus: { blockId: 'first', offset: 2 } }
  return sceneFromDocument(documentModel, layout, { width: 900, height: 700, scrollLeft: 0, scrollTop, zoom: 100 }, {
    selection,
    focused: true,
    caretVisible: true,
    composing: false,
    images: new Map(),
    ...options,
  })
}

test('pending table header deletion adds a viewport overlay and leaves the printing scene clean', () => {
  const header = { x: 35, y: 50, width: 20, height: 20 }, tableDeleteHeaders = [header]
  const danger = command => command.kind === 'rect' && command.fill === 'rgba(217, 48, 37, 0.16)'
  const interactive = sceneAt(model(), 0, { tableDeleteHeaders }).commands.filter(danger)
  const scrolled = sceneAt(model(), 12, { tableDeleteHeaders }).commands.filter(danger)
  assert.equal(interactive.length, 1)
  assert.equal(scrolled.length, 1)
  assert.equal(interactive[0].width, 20)
  assert.equal(scrolled[0].y, interactive[0].y - 12)
  assert.ok(!sceneAt(model(), 0, { tableDeleteHeaders, printing: true }).commands.some(danger))
})

test('document scene emits Canvas commands for visible page text and caret', () => {
  const scene = sceneAt(model(), 0)
  const text = scene.commands.filter(command => command.kind === 'text').map(command => command.text).join('')
  assert.ok(text.includes('First page text'))
  assert.ok(!text.includes('Second page text'))
  assert.ok(scene.commands.some(command => command.kind === 'line' && command.color === '#24569c' && command.pixelSnap))
  assert.equal(scene.background, '#eef1f5')
})

test('retained body and legacy story carets preserve all noncaret commands and compose above the fixed viewport', () => {
  const doc = model(), layout = layoutDocument(doc, { measure: text => text.length * 8 })
  const viewport = { width: 900, height: 700, scrollLeft: 7.25, scrollTop: 11.6, zoom: 125 }
  const selection = { anchor: { blockId: 'first', offset: 2 }, focus: { blockId: 'first', offset: 2 } }
  const source = { complete: true, naturalWidth: 40, naturalHeight: 20 }
  const image = { blockId: 'front-image', src: 'fixture:front', x: 120, y: 100, width: 40, height: 20, page: 0, wrappingStyle: 'inFrontOfText' }
  layout.images.push(image); layout.pageContent[0].images.push(image)
  layout.pageHeaderFooters[0] = { ...layout.pageHeaderFooters[0], isParityBlank: false,
    headerBlockLayout: undefined, headerLayoutLines: layout.pageContent[0].lines, footerLayoutLines: [] }
  for (const story of [undefined, { location: { page: 0, area: 'header' }, selection: { start: 2, end: 2 } }]) {
    const options = { selection, focused: true, caretVisible: true, composing: false, images: new Map([['fixture:front', source]]), story }
    const original = sceneFromDocument(doc, layout, viewport, options)
    const carets = [], content = sceneFromDocument(doc, layout, viewport, { ...options, caretCommands: carets })
    const isCaret = command => command.kind === 'line' && command.color === '#24569c'
    assert.equal(carets.length, 1)
    assert.deepEqual(carets, original.commands.filter(isCaret))
    assert.deepEqual(content.commands, original.commands.filter(command => !isCaret(command)))
    assert.ok(content.commands.some(command => command.kind === 'image' && command.source === source))
    // Content-control/watermark decorators finish the fixed prefix before retaining it.
    const decoration = { kind: 'rect', x: 4, y: 4, width: 18, height: 18, fill: 'rgba(10,20,30,0.2)' }
    content.commands.push(decoration)
    const retained = retainDocumentCaretScene(content, carets)
    assert.equal(retained.hidden.retainedBackground, retained.visible.retainedBackground)
    assert.equal(retained.hidden.commands, content.commands)
    assert.equal(retained.visible.commands.at(-2), decoration)
    assert.equal(retained.visible.commands.at(-1), carets[0])
    assert.deepEqual(retained.visible.commands.slice(0, -1), content.commands)
    assert.equal(retained.visible.retainedBackground.commands, content.commands)
  }
})

test('Canvas2D blinking reuses document text drawing and invalidates it when the scene owner changes', () => {
  const created = [], text = [], copies = [], listeners = new Set()
  const host = {
    fonts: { addEventListener(_type, listener) { listeners.add(listener) }, removeEventListener(_type, listener) { listeners.delete(listener) } },
    createElement() {
      const canvas = { width: 1, height: 1, ownerDocument: host, getContext() { return context } }
      const context = { setTransform() {}, clearRect() {}, fillRect() {}, strokeRect() {}, save() {}, restore() {}, beginPath() {},
        rect() {}, clip() {}, moveTo() {}, lineTo() {}, stroke() {}, translate() {}, rotate() {}, scale() {},
        fillText(value) { text.push([canvas, value]) }, drawImage(source) { copies.push([canvas, source]) } }
      created.push(canvas)
      return canvas
    },
  }
  const doc = model(), layout = layoutDocument(doc, { measure: text => text.length * 8 })
  const viewport = { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }
  const selection = { anchor: { blockId: 'first', offset: 2 }, focus: { blockId: 'first', offset: 2 } }
  const prepare = color => {
    const carets = [], content = sceneFromDocument(doc, layout, viewport, {
      selection, focused: true, caretVisible: true, caretCommands: carets, composing: false, images: new Map(),
    })
    content.background = color
    return retainDocumentCaretScene(content, carets)
  }
  const canvas = host.createElement('canvas'), driver = createCanvas2DDriver(canvas), scene = prepare('#eef1f5')
  try {
    driver.resize(900, 700, 1.25)
    driver.render(scene.visible)
    const textCount = text.length
    assert.ok(textCount > 0)
    for (let index = 0; index < 10; index++) driver.render(index % 2 ? scene.visible : scene.hidden)
    assert.equal(text.length, textCount, 'blinking must not replay body/header text commands')
    assert.equal(created.length, 2, 'one bounded viewport backing canvas is reused')
    assert.equal(copies.length, 11)
    driver.render(prepare('#111827').visible)
    assert.ok(text.length > textCount, 'new theme/resource/layout owners repaint the fixed layer')
    assert.equal(created.length, 2)
  } finally { driver.dispose() }
  // A replacement backend at exactly the same size receives the same retained
  // scene but must build its own backing; the old driver's bitmap is disposed.
  const recovered = createCanvas2DDriver(host.createElement('canvas')), beforeRecovery = text.length
  try {
    recovered.resize(900, 700, 1.25)
    recovered.render(scene.hidden)
    assert.ok(text.length > beforeRecovery)
    const recoveredTextCount = text.length
    recovered.render(scene.visible)
    assert.equal(text.length, recoveredTextCount)
  } finally { recovered.dispose() }
  assert.equal(listeners.size, 0)
  assert.deepEqual(created.map(canvas => [canvas.width, canvas.height]), [[1, 1], [1, 1], [1, 1], [1, 1]])
})

test('printing, range selection and object selection do not allocate a retained caret backing layer', () => {
  const doc = model(), layout = layoutDocument(doc, { measure: text => text.length * 8 })
  const viewport = { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }
  const point = { blockId: 'first', offset: 2 }
  for (const extra of [{ printing: true }, { focused: false },
    { selection: { anchor: point, focus: { ...point, offset: 5 } } },
    { imageSelection: { blockId: 'image', x: 80, y: 90, width: 100, height: 60, page: 0 } }]) {
    const carets = [], content = sceneFromDocument(doc, layout, viewport, {
      selection: { anchor: point, focus: point }, focused: true, caretVisible: true, caretCommands: carets,
      composing: false, images: new Map(), ...extra,
    })
    assert.equal(carets.length, 0)
    const scene = retainDocumentCaretScene(content, carets)
    assert.equal(scene.hidden, content)
    assert.equal(scene.visible, content)
    assert.equal(scene.visible.retainedBackground, undefined)
  }
})

test('document scene highlights every search match on visible lines', () => {
  const documentModel = model()
  const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  const selection = { anchor: { blockId: 'first', offset: 2 }, focus: { blockId: 'first', offset: 2 } }
  const scene = sceneFromDocument(documentModel, layout, { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }, {
    selection,
    focused: false,
    caretVisible: false,
    composing: false,
    images: new Map(),
    searchMatches: [
      { target: { blockId: 'first' }, start: 0, end: 5 },
      { target: { blockId: 'first' }, start: 6, end: 10 },
    ],
  })
  assert.equal(scene.commands.filter(command => command.kind === 'rect' && command.fill === '#ffe58f').length, 9)
})

const interactionTheme = {
  background: '#131521', pageBorder: '#31354a', pageShadow: '#24283c', primary: '#c991e7', handle: '#292239',
  selection: '#473356', inactiveSelection: '#34323f', caret: '#d7a3ef', search: '#665322', composing: '#b37bcc', error: '#f08299',
  placeholderBackground: '#272936', placeholderBorder: '#4a4c62', placeholderText: '#b1b3c8', fontFamily: 'Inter, sans-serif',
}

test('resolved host tokens repaint body selection, search, composition and viewport without changing author text or paper', () => {
  const documentModel = model()
  const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  const selection = { anchor: { blockId: 'first', offset: 0 }, focus: { blockId: 'first', offset: 5 } }
  for (const focused of [true, false]) {
    const scene = sceneFromDocument(documentModel, layout, { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }, {
      selection, focused, caretVisible: false, composing: true, images: new Map(), interactionTheme,
      searchMatches: [{ target: { blockId: 'first' }, start: 6, end: 10 }],
    })
    assert.equal(scene.background, interactionTheme.background)
    assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === interactionTheme.pageShadow))
    assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === '#ffffff' && command.stroke === interactionTheme.pageBorder && command.pixelSnap === true))
    assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === (focused ? interactionTheme.selection : interactionTheme.inactiveSelection)))
    assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === interactionTheme.search))
    assert.ok(scene.commands.some(command => command.kind === 'line' && command.color === interactionTheme.composing && command.pixelSnap === true))
    assert.ok(scene.commands.some(command => command.kind === 'text' && command.color === '#172033'))
  }
})

test('fractional scrolling keeps editor geometry while axis-aligned strokes opt into pixel snapping', () => {
  const documentModel = model()
  const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  const selection = { anchor: { blockId: 'first', offset: 2 }, focus: { blockId: 'first', offset: 2 } }
  const viewport = { width: 900, height: 700, scrollLeft: 7.25, scrollTop: 11.6, zoom: 125 }
  const options = { selection, focused: true, caretVisible: true, composing: false, images: new Map(), interactionTheme }
  const scene = sceneFromDocument(documentModel, layout, viewport, { ...options,
    tableGesture: { available: false, guide: { x1: 72, y1: 90, x2: 144, y2: 90 } },
  })
  assert.ok(scene.commands.some(command => command.kind === 'line' && command.color === interactionTheme.caret && command.pixelSnap))
  const guide = scene.commands.find(command => command.kind === 'line' && command.color === interactionTheme.error)
  assert.equal(guide?.pixelSnap, true)
  assert.equal(guide.y1, 90 * 1.25 - viewport.scrollTop)
  assert.equal(guide.y2, guide.y1)
  assert.equal(guide.x2 - guide.x1, (144 - 72) * 1.25)

  const frame = { blockId: 'image', x: 80, y: 90, width: 100, height: 60, page: 0 }
  for (const angle of [0, 30]) {
    const imageScene = sceneFromDocument(documentModel, layout, viewport, { ...options, imageSelection: { ...frame, angle } })
    const color = interactionTheme.primary
    const firstHandle = imageScene.commands.findIndex(command => command.kind === 'polygon' && command.fill === interactionTheme.handle)
    const outline = imageScene.commands.slice(0, firstHandle).filter(command => command.kind === 'line' && command.color === color)
    const joined = imageScene.commands.filter(command => command.kind === 'rect' && command.stroke === color && command.fill === 'transparent')
    assert.equal(joined.length, angle === 0 ? 1 : 0)
    assert.ok(joined.every(command => command.pixelSnap))
    // The unobstructed rotation handle needs no displaced connector.
    assert.equal(outline.length, angle === 0 ? 0 : 4)
    for (const line of outline) {
      assert.equal(line.x1 === line.x2 || line.y1 === line.y2, angle === 0)
      assert.equal(line.pixelSnap, angle === 0 ? true : undefined)
    }
    const handles = imageScene.commands.filter(command => command.kind === 'polygon' && command.fill === interactionTheme.handle)
    assert.equal(handles.length, 9)
    assert.ok(handles.every(command => command.points.length >= 4))
  }
})

// Univer v1.6.0: engine-render/src/components/docs/__tests__/document.spec.ts exercises
// whole-device-pixel table ink only in the traditional, unrotated viewport.
test('traditional screen borders and fallback guides snap without altering modern or print geometry', () => {
  const table = createTable(1, 1)
  table.style = { layout: 'fixed' }
  table.columnWidths = [123.5]
  const cell = table.rows[0].cells[0]
  cell.style.borders = { top: { width: 2 / 3, color: '#113355', style: 'solid' }, right: { width: 1, color: '#335577', style: 'dash' } }
  const doc = { ...model(), metadata: { documentFlavor: 1 }, blocks: [{ ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }] }
  const layout = layoutDocument(doc, { measure: text => text.length * 8 })
  const viewport = { width: 900, height: 700, scrollLeft: 0.35, scrollTop: 0.7, zoom: 125 }
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: cell.blocks[0].id, offset: 0 }
  const selection = { anchor: point, focus: point, tableSelection: { tableId: 'table', kind: 'cell',
    range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } } }
  const options = { selection, focused: true, caretVisible: false, composing: false, images: new Map(), interactionTheme }
  const originalGeometry = structuredClone(layout.cells)
  const traditional = sceneFromDocument(doc, layout, viewport, options)
  // Hold layout constant to isolate the scene's flavor-dependent paint policy.
  const modern = sceneFromDocument({ ...doc, metadata: { documentFlavor: 2 } }, layout, viewport, options)
  const printed = sceneFromDocument(doc, layout, viewport, { ...options, printing: true })
  const edges = scene => scene.commands.filter(command => command.kind === 'line')
  const strokes = edges(traditional)
  assert.equal(strokes.find(command => command.color === '#113355')?.width, 2 / 3 * 1.25)
  assert.ok(strokes.filter(command => command.color === '#335577').length > 1)
  // The layout has resolved all four authored edges, including the default-color edges.
  assert.ok(strokes.every(command => command.pixelSnap === true))
  const guides = []
  appendDocumentTableCell(guides, { fill: '#ffffff' }, { x: 0.3, y: 1.7, width: 80.2, height: 24.5 },
    { x: 0, y: 0, width: 900, height: 700 }, 1.25, undefined, true)
  assert.equal(guides.filter(command => command.kind === 'line' && command.pixelSnap === true).length, 4)
  const geometry = strokes.map(({ pixelSnap, ...command }) => command)
  assert.deepEqual(edges(modern), geometry)
  assert.deepEqual(edges(printed), geometry)
  const outline = scene => scene.commands.find(command => command.kind === 'rect' && command.stroke === interactionTheme.primary && command.fill === 'rgba(201, 145, 231, 0.07)')
  assert.equal(outline(traditional)?.pixelSnap, true)
  assert.equal(outline(modern)?.pixelSnap, true)
  assert.equal(outline(printed), undefined)
  assert.deepEqual(layout.cells, originalGeometry)
})

test('printing omits editing strokes without changing author underlines or diagonal vectors', () => {
  const doc = model()
  doc.blocks[0].runs[0].underline = true
  const layout = layoutDocument(doc, { measure: text => text.length * 8 })
  const glyph = layout.pageContent[0].lines[0].glyphs[0]
  // Exercise the scene's vector formula input without needing a glyph raster host.
  glyph.latex = { width: glyph.width, height: 12, baseline: 9,
    primitives: [{ kind: 'line', x1: 1.2, y1: -7.5, x2: 6.3, y2: -1.25, width: 0.8 }] }
  const viewport = { width: 900, height: 700, scrollLeft: 0.35, scrollTop: 0.7, zoom: 125 }
  const anchor = { blockId: 'first', offset: 0 }, focus = { ...anchor, offset: 5 }
  const options = { selection: { anchor, focus }, focused: true, caretVisible: true, composing: true, images: new Map(), interactionTheme,
    tableGesture: { available: false, guide: { x1: 72, y1: 90, x2: 144, y2: 90 } },
    imageSelection: { blockId: 'image', x: 80, y: 90, width: 100, height: 60, page: 0 } }
  const editor = sceneFromDocument(doc, layout, viewport, options)
  const printed = sceneFromDocument(doc, layout, viewport, { ...options, printing: true })
  const authorLines = editor.commands.filter(command => command.kind === 'line' && command.color === '#172033')
  assert.ok(authorLines.some(command => command.y1 === command.y2))
  assert.ok(authorLines.some(command => command.x1 !== command.x2 && command.y1 !== command.y2))
  assert.ok(editor.commands.some(command => command.kind === 'line' && command.color === interactionTheme.composing && command.pixelSnap === true))
  assert.deepEqual(printed.commands.filter(command => command.kind === 'line'), authorLines)
  assert.ok(printed.commands.every(command => command.pixelSnap === undefined))
  assert.ok(printed.commands.every(command => command.kind !== 'rect' || command.stroke === undefined && command.fill !== interactionTheme.selection))
})

test('document scene switches page content with scroll without changing the model', () => {
  const documentModel = model()
  const before = JSON.stringify(documentModel)
  const scene = sceneAt(documentModel, 1160)
  const text = scene.commands.filter(command => command.kind === 'text').map(command => command.text).join('')
  assert.ok(text.includes('Second page text'))
  assert.ok(!text.includes('First page text'))
  assert.equal(JSON.stringify(documentModel), before)
})

test('section and column break types place following content on the required page', () => {
  const cases = [
    ['nextPage', 1],
    ['continuous', 0],
    ['nextColumn', 1],
    ['evenPage', 1],
    ['oddPage', 2],
  ]
  for (const [type, expectedPage] of cases) {
    const documentModel = model()
    documentModel.blocks = [
      paragraph('before', 'Before'),
      { ...paragraph('section-break', ''), type: 'sectionBreak', runs: [], sectionBreak: { type } },
      paragraph('after', 'After'),
    ]
    const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
    assert.equal(layout.lines.find(line => line.target.blockId === 'after').page, expectedPage, type)
  }

  const documentModel = model()
  documentModel.blocks = [paragraph('before-column', 'Before'), { ...paragraph('column-break', ''), type: 'columnBreak', runs: [] }, paragraph('after-column', 'After')]
  const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  assert.equal(layout.lines.find(line => line.target.blockId === 'after-column').page, 1)
})

test('checklist layout exposes hit-testable checked state while the Ant overlay owns the checkbox painting', () => {
  const documentModel = model()
  const checklist = paragraph('task', 'Review the changes')
  checklist.type = 'checklist'
  checklist.checklist = { listId: 'review', checked: false }
  documentModel.blocks = [checklist]
  const selection = { anchor: { blockId: 'task', offset: 0 }, focus: { blockId: 'task', offset: 0 } }
  const layout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  const line = layout.lines.find(candidate => candidate.target.blockId === 'task')
  assert.equal(line.checklist.checked, false)
  assert.equal(hitTestChecklist(layout, line.x - 15, line.y + line.height / 2), 'task')
  const scene = sceneFromDocument(documentModel, layout, { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }, { selection, focused: false, caretVisible: false, composing: false, images: new Map() })
  assert.ok(scene.commands.some(command => command.kind === 'text' && command.text === 'Review the changes'))
  documentModel.blocks[0].checklist.checked = true
  const checkedLayout = layoutDocument(documentModel, { measure: text => text.length * 8 })
  const checkedLine = checkedLayout.lines.find(candidate => candidate.target.blockId === 'task')
  assert.equal(checkedLine.checklist.checked, true)
  assert.equal(hitTestChecklist(checkedLayout, checkedLine.x - 15, checkedLine.y + checkedLine.height / 2), 'task')
  const checkedScene = sceneFromDocument(documentModel, checkedLayout, { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }, { selection, focused: false, caretVisible: false, composing: false, images: new Map() })
  assert.deepEqual(checkedScene.commands, scene.commands, 'Canvas text stays stable; the Ant checkbox receives the changed layout state')
})

test('subscript and superscript use reduced glyph metrics and distinct Canvas baselines without changing line height', () => {
  const documentModel = model()
  const formula = paragraph('formula', 'H2O')
  formula.runs = [
    { ...formula.runs[0], id: 'h', text: 'H', verticalAlign: 'baseline' },
    { ...formula.runs[0], id: 'two', text: '2', verticalAlign: 'subscript' },
    { ...formula.runs[0], id: 'o', text: 'O', verticalAlign: 'superscript' },
  ]
  documentModel.blocks = [formula]
  const measure = (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1])
  const layout = layoutDocument(documentModel, { measure })
  const glyphs = layout.lines[0].glyphs
  const fontSize = glyph => Number(glyph.font.match(/([\d.]+)px/)[1])
  assert.ok(Math.abs(fontSize(glyphs[0]) - glyphs[0].run.fontSize * 4 / 3) < 0.001)
  assert.ok(fontSize(glyphs[1]) < fontSize(glyphs[0]))
  assert.equal(layout.lines[0].height, layoutDocument({ ...documentModel, blocks: [paragraph('plain', 'H2O')] }, { measure }).lines[0].height)
  const selection = { anchor: { blockId: 'formula', offset: 0 }, focus: { blockId: 'formula', offset: 0 } }
  const scene = sceneFromDocument(documentModel, layout, { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }, { selection, focused: false, caretVisible: false, composing: false, images: new Map() })
  const textCommands = scene.commands.filter(command => command.kind === 'text' && ['H', '2', 'O'].includes(command.text))
  assert.equal(textCommands.length, 3)
  assert.ok(textCommands[1].y > textCommands[0].y)
  assert.ok(textCommands[2].y < textCommands[0].y)
})
