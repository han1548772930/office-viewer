import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { blockNumberingDefinition, numberingDefinitionFromParts } from '../src/features/document/model/document-numbering.ts'
import { paragraphListMarkers } from '../src/features/document/model/document-lists.ts'
import { documentListSelectionRanges, selectDocumentListMarker, documentListNestingMenuState, executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentCommandFromRibbon } from '../src/components/document/document-ribbon.ts'
import { documentListMarkerHighlight, documentListMarkerBounds, hitDocumentListMarker } from '../src/features/document/layout/document-list-marker-hit.ts'

const prefixId = 'docs-list.command.set-prefix-suffix', typeId = 'docs-list.command.set-glyph-type', symbolId = 'docs-list.command.set-glyph-symbol'
function fixture() {
  const native = numberingDefinitionFromParts({ abstractNumId: 7, levels: [
    { ilvl: 0, format: 'decimal', start: 1, text: '%1.' }, { ilvl: 1, format: 'lowerLetter', start: 1, text: '%2)' },
    { ilvl: 2, format: 'upperRoman', start: 1, text: '%3)' },
  ] }, { numId: 9, levelStartOverrides: { 0: 4 } })
  const item = (id, level, list = 'shared') => ({ ...createParagraph(id), id, type: 'numbered', level,
    metadata: { numberingListId: list, numberingDefinition: native } })
  const model = { ...createBlankDocument(), blocks: [item('a', 0), item('child', 1), createParagraph('plain'), item('b', 0), item('other', 0, 'separate')] }
  const point = { blockId: 'a', offset: 0 }, selection = { anchor: point, focus: point }
  const run = command => executeDocumentCommand(model, selection, command)
  const labels = () => [...paragraphListMarkers(model.blocks).values()].map(entry => entry.marker)
  return { model, selection, run, labels, native }
}

test('item and level marker changes keep the same ordinal stream and preserve unused levels', () => {
  const { model, run, labels, native } = fixture()
  run(documentCommandFromRibbon(typeId, { mode: 'item', glyphType: 6 }))
  assert.deepEqual(labels(), ['IV.', 'a)', '5.', '4.'])
  run({ id: prefixId, mode: 'level', prefix: '第', suffix: '项' })
  assert.deepEqual(labels(), ['第IV项', 'a)', '第5项', '4.'])
  run({ id: prefixId, prefix: '(', suffix: ')' })
  assert.deepEqual(labels(), ['(IV)', '(a)', '(5)', '4.'])
  const updated = blockNumberingDefinition(model.blocks[0])
  assert.equal(updated.levels[2].text, '%3)')
  assert.equal(updated.instance.levelStartOverrides[0], 4)
  assert.equal(native.levels[0].text, '%1.')
  assert.equal(numberingDefinitionFromParts(updated.abstract, updated.instance).levels[0].text, '(%1)')
})

test('strict marker payloads, symbol conversion and scoped nesting use the editor command path', () => {
  const { model, run, labels } = fixture()
  for (const [id, params] of [[symbolId, { symbol: '' }], [typeId, { glyphType: 400 }], [prefixId, { prefix: '', suffix: '.', mode: 'wrong' }]]) {
    assert.equal(documentCommandFromRibbon(id, params), undefined)
    assert.throws(() => run({ id, ...params }))
  }
  run({ id: symbolId, symbol: '★', mode: 'level' })
  assert.deepEqual(labels(), ['★', 'a)', '★', '4.'])
  assert.throws(() => run({ id: prefixId, prefix: 'x', suffix: 'y' }))
  run({ id: typeId, glyphType: 4, mode: 'item' })
  assert.equal(labels()[0], 'D')
  run({ id: 'docs-list.command.demote', mode: 'item' })
  assert.equal(model.blocks[0].level, 1)
  assert.equal(model.blocks[3].level, 0)
  run({ id: 'docs-list.command.promote', mode: 'level' })
  assert.equal(model.blocks[1].level, 0)
})

test('denial at a later item prevents a partial marker change', () => {
  const { model, selection, run } = fixture()
  model.permissionRules = [{ id: 'lock', scope: 'paragraph', targetId: 'b', action: 'edit', effect: 'deny', userIds: [] }]
  const before = JSON.stringify(model)
  assert.deepEqual(documentListNestingMenuState(model, selection, { documentId: model.id, userId: 'local-user' }).markerModes, ['item'])
  assert.throws(() => run({ id: symbolId, symbol: '●' }))
  assert.equal(JSON.stringify(model), before)
})

test('marker hit follows first-line bounds, measured width, vertical clipping and fallback width', () => {
  const line = { marker: '1.', markerStyle: { x: 10, width: 12 }, x: 38, y: 10, width: 110, height: 18 }
  const hit = (x, y) => hitDocumentListMarker({ lines: [line] }, x, y)
  assert.deepEqual(documentListMarkerBounds(line), { x: 10, y: 10, width: 36, height: 18 })
  assert.equal(hit(45, 10), line)
  assert.equal(hit(46, 10), undefined)
  line.markerStyle.width = 57
  assert.equal(hit(66, 10), line)
  line.clip = { x: 12, y: 17, width: 42, height: 5 }
  assert.equal(hit(13, 16), undefined)
  assert.equal(hit(13, 17), line)
  assert.equal(hit(54, 17), undefined)
  line.checklist = { checked: false }
  assert.equal(hit(13, 17), undefined)
})

test('repeated marker clicks select an item, context preserves whole list and respects other levels', () => {
  const { model } = fixture()
  const select = (id, mode, previous) => selectDocumentListMarker(model, { blockId: id, offset: 0 }, mode, previous)
  const level = select('a', 'click')
  assert.deepEqual([...level.members.keys()], ['a', 'b'])
  const item = select('b', 'click', level)
  assert.deepEqual([...item.members.keys()], ['b'])
  assert.equal(select('b', 'context', item).mode, 'item')
  assert.equal(select('child', 'context', item).mode, 'level')
  const list = select('a', 'list', item)
  assert.equal(select('child', 'context', list).mode, 'list')
  assert.equal(select('other', 'context', list).mode, 'level')
  assert.deepEqual([...list.members.keys()], ['a', 'child', 'b'])
})

test('marker commands retain an unrelated text selection and reject stale object identities', () => {
  const { model, selection, run, labels } = fixture()
  const before = structuredClone(selection)
  assert.deepEqual(run({ id: typeId, mode: 'item', glyphType: 6, markerBlockId: 'b' }), before)
  assert.deepEqual(labels(), ['4.', 'a)', 'V.', '4.'])
  assert.throws(() => run({ id: typeId, mode: 'item', glyphType: 4, markerBlockId: 'removed' }))
  assert.deepEqual(run({ id: 'doc.command.restart-list-numbering', start: 7, markerBlockId: 'b' }), before)
  assert.deepEqual(labels(), ['4.', 'a)', 'VII.', '4.'])
})

test('screen-space marker highlight follows glyph kind and minimum width', () => {
  const line = { marker: '1.', markerStyle: { x: 10, width: 12 }, x: 38, y: 10, width: 110, height: 20 }
  assert.equal(documentListMarkerHighlight(line, 'numbered', 1).width, 23)
  assert.equal(documentListMarkerHighlight(line, 'bullet', 0.5).width, 16)
  assert.equal(documentListMarkerHighlight(line, 'numbered', 0.1).width, 36)
})

test('query returns separate paragraph ranges, honors view denial and defaults to item', () => {
  const { model } = fixture(), context = { documentId: model.id, userId: 'reader' }
  const ranges = mode => documentListSelectionRanges(model, { markerBlockId: 'a', mode }, context)
  assert.deepEqual(ranges().map(range => range.focus.offset), [1])
  assert.deepEqual(ranges('list').map(range => range.focus.blockId), ['a', 'child', 'b'])
  assert.deepEqual(ranges('level').map(range => range.focus.blockId), ['a', 'b'])
  model.permissionRules = [{ id: 'hide', scope: 'paragraph', targetId: 'child', action: 'view', effect: 'deny', userIds: [] }]
  assert.throws(() => ranges('list'), { code: 'DOCUMENT_PERMISSION_DENIED' })
  assert.equal(ranges('level').length, 2)
})

test('release start command clamps at one while the original native command still accepts zero', () => {
  const { labels, run } = fixture(), id = 'docs-list.command.set-start-number'
  run(documentCommandFromRibbon(id, { startNumber: 0 }))
  assert.equal(labels()[0], '1.')
  run({ id: 'doc.command.restart-list-numbering', start: 0 })
  assert.equal(labels()[0], '0.')
  run({ id, markerBlockId: 'b', startNumber: 7 })
  assert.equal(labels()[2], '7.')
  run({ id, markerBlockId: 'b', restartFromPrevious: true })
  assert.equal(labels()[2], '1.')
  assert.equal(documentCommandFromRibbon(id, { startNumber: 1.5 }), undefined)
})

import { documentListClipboardData } from '../src/features/document/services/document-clipboard.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'

test('list copy retains only the selected paragraphs and refuses a single inaccessible paragraph', () => {
  const { model } = fixture(), context = { documentId: model.id, userId: 'reader' }
  const ranges = documentListSelectionRanges(model, { markerBlockId: 'a', mode: 'level' }, context)
  const data = documentListClipboardData(model, ranges, context)
  assert.equal(data.text, 'a\nb')
  assert.doesNotMatch(data.html, />plain<|>child<|>other</)
  assert.throws(() => documentListClipboardData(model, [...ranges].reverse(), context))
  model.permissionRules = [{ id: 'deny-copy', scope: 'paragraph', targetId: 'a', action: 'copy', effect: 'deny', userIds: [] }]
  assert.throws(() => documentListClipboardData(model, ranges, context))
})

test('list text highlight skips intervening paragraphs and follows inactive theme, not printed paper', () => {
  const { model } = fixture(), context = { documentId: model.id, userId: 'reader' }
  const ranges = documentListSelectionRanges(model, { markerBlockId: 'a', mode: 'level' }, context)
  const layout = layoutDocument(model, { measure: text => text.length * 8 })
  const draw = (focused, printing = false) => sceneFromDocument(model, layout,
    { width: 1100, height: 1400, scrollLeft: 0, scrollTop: 0, zoom: 100 }, {
      selection: ranges[1], listTextRanges: ranges, focused, printing, caretVisible: true, composing: false, images: new Map(),
      interactionTheme: { selection: '#912ace', inactiveSelection: '#98ceaa' },
    }).commands.filter(c => c.kind === 'rect' && c.fill === (focused ? '#912ace' : '#98ceaa'))
  const active = draw(true)
  assert.equal(active.length, 2)
  assert.ok(active[1].y > active[0].y + 2 * active[0].height)
  assert.deepEqual(draw(false).map(rect => rect.y), active.map(rect => rect.y))
  assert.deepEqual(draw(true, true), [])
})

import { applyDocumentEditorCommand } from '../src/api/document-editor-commands.ts'
import { runText } from '../src/features/document/model/document-model.ts'
import { documentPrintSelectionPlan, projectDocumentPrintSelection } from '../src/features/document/printing/document-print-selection.ts'

test('multi-range input, deletion and paste replace each member in a single draft', () => {
  for (const [command, expected] of [[{ id: 'doc.command.insert-text', text: '新' }, '新'],
    [{ id: 'doc.command.delete', direction: -1 }, ''], [{ id: 'doc.command.paste-blocks', blocks: [createParagraph('P')] }, 'P']]) {
    const { model } = fixture(), context = { documentId: model.id, userId: 'editor' }
    const listSelection = { markerBlockId: 'a', mode: 'level' }
    const ranges = documentListSelectionRanges(model, listSelection, context)
    const next = applyDocumentEditorCommand(model, { unitId: model.id, command: { ...command, listSelection }, selection: ranges[1] }, context)
    assert.equal(next.focus.blockId, 'b')
    assert.deepEqual(model.blocks.map(block => runText(block.runs)), [expected, 'child', 'plain', expected, 'other'])
  }
})

test('denied or stale list selection leaves every member untouched', () => {
  const { model } = fixture(), context = { documentId: model.id, userId: 'editor' }
  const listSelection = { markerBlockId: 'a', mode: 'level' }
  const ranges = documentListSelectionRanges(model, listSelection, context)
  const edit = selection => applyDocumentEditorCommand(model, { unitId: model.id, selection,
    command: { id: 'doc.command.insert-text', text: 'changed', listSelection } }, context)
  assert.throws(() => edit(ranges[0]))
  model.permissionRules = [{ id: 'deny-a', scope: 'paragraph', targetId: 'a', action: 'edit', effect: 'deny', userIds: [] }]
  const original = JSON.stringify(model)
  assert.throws(() => edit(ranges[1]))
  assert.equal(JSON.stringify(model), original)
})

test('selection output freezes disjoint list members and rejects reordered, mixed and stale input', () => {
  const { model } = fixture(), context = { documentId: model.id, userId: 'reader' }
  const ranges = documentListSelectionRanges(model, { markerBlockId: 'a', mode: 'level' }, context)
  const plan = (members, selection) => documentPrintSelectionPlan(model, selection, undefined, 1, undefined, members)
  const layout = layoutDocument(model, { measure: text => text.length * 8 })
  const output = projectDocumentPrintSelection(layout, plan(ranges))
  assert.deepEqual(output.pageContent.flatMap(page => page.lines.map(line => line.target.blockId)), ['a', 'b'])
  assert.throws(() => plan(ranges, ranges[0]))
  assert.throws(() => plan([...ranges].reverse()))
  assert.throws(() => plan([ranges[0], ranges[0]]))
  model.blocks[3].runs = createParagraph('longer').runs
  assert.throws(() => plan(ranges))
})

test('empty numbered members print their actual marker while a text range ending at that item does not', () => {
  const { model } = fixture()
  for (const i of [0, 3]) model.blocks[i].runs = createParagraph('').runs
  const ranges = documentListSelectionRanges(model, { markerBlockId: 'a', mode: 'level' }, { documentId: model.id, userId: 'reader' })
  const layout = layoutDocument(model, { measure: text => text.length * 8 })
  const plan = documentPrintSelectionPlan(model, undefined, undefined, 1, undefined, ranges)
  const output = projectDocumentPrintSelection(layout, plan)
  assert.deepEqual(output.lines.map(line => [line.target.blockId, line.marker]), [['a', '4.'], ['b', '5.']])
  const text = { anchor: { blockId: model.blocks[2].id, offset: 1 }, focus: { blockId: 'b', offset: 0 } }
  assert.equal(projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, text)).lines.some(line => line.target.blockId === 'b'), false)
})


test('picture bullets retain their paragraph in a disjoint print selection, including an empty item', () => {
  const { model, native } = fixture()
  native.levels[0].pictureBullet = { src: 'data:image/png;base64,AA==', widthPx: 12, heightPx: 12 }
  model.blocks[3].runs = createParagraph('').runs
  const ranges = documentListSelectionRanges(model, { markerBlockId: 'a', mode: 'level' }, { documentId: model.id, userId: 'reader' })
  const layout = layoutDocument(model, { measure: text => text.length * 8 })
  const plan = documentPrintSelectionPlan(model, undefined, undefined, 1, undefined, ranges)
  const projected = projectDocumentPrintSelection(layout, plan)
  assert.deepEqual(projected.images.map(image => image.listMarkerTarget.blockId), ['a', 'b'])
  assert.deepEqual(layout.images.map(image => image.listMarkerTarget.blockId), ['a', 'b', 'other'])
  const text = { anchor: { blockId: model.blocks[2].id, offset: 1 }, focus: { blockId: 'b', offset: 0 } }
  assert.deepEqual(projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, text)).images, [])
})


test('picture markers use the translated first line for hit, clipping, highlighting and empty item printing', () => {
  const { model, native } = fixture()
  native.levels[0].pictureBullet = { src: 'data:image/png;base64,AA==', widthPx: 45, heightPx: 12 }
  model.blocks[3].runs = createParagraph('').runs
  const layout = layoutDocument(model, { measure: text => text.length * 8 })
  const image = layout.images.find(image => image.listMarkerTarget?.blockId === 'b')
  const line = hitDocumentListMarker(layout, image.x + 44, image.y + 6)
  assert.equal(line.target.blockId, 'b')
  assert.equal(line.markerStyle.picture, true)
  assert.equal(documentListMarkerBounds(line).x, image.x)
  assert.deepEqual(documentListMarkerHighlight(line, 'numbered', 2), documentListMarkerHighlight(line, 'bullet', 2))
  const clipped = { ...line, clip: { x: image.x + 6, y: image.y, width: 4, height: 8 } }
  assert.equal(hitDocumentListMarker({ lines: [clipped] }, image.x + 5, image.y), undefined)
  assert.equal(documentListMarkerHighlight(clipped, 'bullet', 0.5).width, 4)
  const ranges = documentListSelectionRanges(model, { markerBlockId: 'a', mode: 'level' }, { documentId: model.id, userId: 'reader' })
  const projected = projectDocumentPrintSelection(layout, documentPrintSelectionPlan(model, undefined, undefined, 1, undefined, ranges))
  assert.deepEqual(projected.lines.map(line => line.target.blockId), ['a', 'b'])
})

test('glyph overrides suppress inherited picture and number patterns through serialization and subsequent edits', () => {
  for (const command of [{ id: symbolId, symbol: '★' }, { id: typeId, glyphType: 4 }]) {
    const { model, run, native } = fixture()
    const picture = { format: 'bullet', pictureBullet: { src: 'data:image/png;base64,AA==' }, pictureBulletId: 0,
      minimumDigits: 4, customFormat: '0001' }
    Object.assign(native.abstract.levels[0], picture)
    Object.assign(native.levels[0], picture)
    run({ ...command, mode: 'item' })
    if (command.id === typeId) run({ id: prefixId, mode: 'item', prefix: '(', suffix: ')' })
    const saved = JSON.parse(JSON.stringify(blockNumberingDefinition(model.blocks[0])))
    const restored = numberingDefinitionFromParts(saved.abstract, saved.instance)
    for (const key of ['pictureBullet', 'pictureBulletId', 'minimumDigits', 'customFormat']) {
      assert.equal(restored.levels[0][key], undefined)
      assert.deepEqual(saved.abstract.levels[0][key], picture[key])
    }
    assert.equal(restored.levels[0].text, command.id === typeId ? '(%1)' : '★')
    assert.equal(restored.levels[0].start, 4)
    assert.equal(restored.levels[1].text, '%2)')
    assert.equal(blockNumberingDefinition(model.blocks[3]).levels[0].pictureBulletId, 0)
  }
})
