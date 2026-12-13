import assert from 'node:assert/strict'
import { afterEach, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import * as domain from '../src/domain/model.ts'
import * as model from '../src/features/document/model/document-model.ts'

const studios = new Set(), copy = value => structuredClone(value)
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
const paragraph = (id, text = id) => ({ ...model.createParagraph(text), id })
function open(input = { ...domain.createBlankDocument(), id: 'section-facade', blocks: [paragraph('a', 'Alpha'), paragraph('tail', 'Tail')] }) {
  const studio = new OfficeStudio({ document: input, currentUserId: 'owner' }); studios.add(studio); studio.activateDocument(input.id)
  return { studio, document: new FDocument(studio, input.id) }
}

test('section descriptors are detached, stable and distinguish explicit overrides from nominal effective geometry', () => {
  const { document } = open(), section = document.getSection(0)
  assert.equal(document.getSections().length, 1); assert.equal(section.getIndex(), 0)
  assert.equal(document.getSectionAt(section.getRange().startOffset).getId(), section.getId())
  assert.equal(document.getSectionAt(section.getRange().endOffset), null)
  const config = section.getConfig(), setup = section.getEffectivePageSetup(); config.marginLeft = -1
  assert.ok(section.getEffectivePageSetup().margins.left >= 0)
  assert.equal(setup.contentSize.width, setup.pageSize.width - setup.margins.left - setup.margins.right)
  assert.equal(section.describe().sectionId, section.getId()); assert.equal(section.describe().columnCount, 1)
})

test('section columns and page setup share production history and public save/reopen', () => {
  const { studio, document } = open(), section = document.getSection(0)
  assert.equal(section.setPageSetup({ pageSize: { width: 800, height: 1000 }, marginLeft: 100, marginRight: 100, marginTop: 80, marginBottom: 80 }), true)
  assert.equal(section.setColumns(2, { gap: 20, widths: [290, 290], separator: true }), true)
  assert.deepEqual(section.getColumns(), [{ width: 290, paddingEnd: 20 }, { width: 290, paddingEnd: 0 }])
  assert.equal(section.describe().columnSeparatorType, 2)
  assert.equal(studio.editor.history.units[document.id].undo.length, 2)
  const reopened = open(document.save()).document.getSection(0)
  assert.deepEqual(reopened.getColumns(), section.getColumns()); assert.deepEqual(reopened.getEffectivePageSetup(), section.getEffectivePageSetup())
  assert.equal(document.undo(), true); assert.equal(section.getColumns().length, 0)
  assert.equal(document.redo(), true); assert.equal(section.getColumns().length, 2)
  assert.equal(section.setColumnProperties([]), true); assert.equal(section.getColumns().length, 0)
})

test('middle-text section insertion keeps the original paragraph and following section identities without inserting a CR', () => {
  const { document } = open(), following = document.getSection(0), paragraph = document.getParagraph('a')
  const inserted = document.insertSectionBreak(2, { nextSectionType: 3 })
  assert.ok(inserted); assert.equal(inserted.getIndex(), 0); assert.equal(following.getIndex(), 1)
  assert.equal(document.getBody().dataStream, 'Al\npha\rTail\r\n')
  assert.equal(paragraph.getText(), 'pha'); assert.equal(following.getConfig().sectionType, 3)
  assert.equal(document.getSectionAt(0).getId(), inserted.getId())
  assert.equal(document.getSectionAt(3).getId(), following.getId())
  assert.equal(open(document.save()).document.getSections().length, 2)
})

test('removing a nonfinal section preserves the following descriptor and rejoining paragraph identity through undo/redo', () => {
  const { studio, document } = open(), original = document.getSection(0), inserted = document.insertSectionBreak(2)
  const before = document.getBody().dataStream
  assert.equal(inserted.remove(), true); assert.equal(original.getIndex(), 0)
  assert.equal(document.getBody().dataStream, 'Alpha\rTail\r\n'); assert.equal(document.getParagraph('a').getText(), 'Alpha')
  assert.throws(() => inserted.getConfig(), /not found/); assert.equal(original.remove(), false)
  assert.equal(studio.editor.history.units[document.id].undo.length, 2)
  assert.equal(document.undo(), true); assert.equal(document.getBody().dataStream, before); assert.equal(inserted.getIndex(), 0)
  assert.equal(document.redo(), true); assert.equal(original.getIndex(), 0)
})

test('six header/footer variants create real segments and independently link/unlink the second section', () => {
  const { document } = open(), first = document.getSection(0), next = document.insertSectionBreak(document.getParagraph('tail').getInfo().startOffset)
  // The newly inserted descriptor is before the boundary; the original descriptor follows it.
  const leading = document.getSection(0), trailing = document.getSection(1)
  assert.equal(next.getId(), leading.getId()); assert.equal(first.getId(), trailing.getId())
  for (const kind of ['Header', 'Footer']) for (const variant of ['default', 'first', 'even']) {
    const id = leading['ensure' + kind](variant)
    document.appendParagraph(kind + '-' + variant, id)
    assert.equal(trailing['set' + kind + 'LinkedToPrevious'](true, variant), true)
    assert.equal(trailing['get' + kind + 'Id'](variant), id)
    assert.equal(trailing['is' + kind + 'LinkedToPrevious'](variant), true)
    assert.equal(trailing['set' + kind + 'LinkedToPrevious'](false, variant), true)
    const independent = trailing['get' + kind + 'Id'](variant)
    assert.notEqual(independent, id); assert.equal(trailing['is' + kind + 'LinkedToPrevious'](variant), false)
    assert.ok(document.findParagraphByText(kind + '-' + variant, independent))
  }
  assert.equal(leading.setHeaderLinkedToPrevious(true), false)
  assert.equal(trailing.setHeaderFooterOptions({ useFirstPageHeaderFooter: 1, evenAndOddHeaders: 1 }), true)
  assert.equal(trailing.getConfig().useFirstPageHeaderFooter, 1)
  assert.deepEqual(open(document.save()).document.getSection(1).describe().headerFooter, trailing.describe().headerFooter)
})

test('top-level section insertion accepts a structural gap and rejects an interior table offset atomically', () => {
  const table = model.createTable(1, 1), input = { ...domain.createBlankDocument(), id: 'section-facade', blocks: [
    { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }, paragraph('tail', 'Tail'),
  ] }
  const { document } = open(input), before = copy(document.getModel()), range = document.getBody().tables[0]
  assert.throws(() => document.insertSectionBreak(range.startIndex + 1), /顶层/); assert.deepEqual(document.getModel(), before)
  const section = document.insertSectionBreak(range.startIndex)
  assert.ok(section); assert.equal(document.getModel().blocks.some(block => block.id === 'table'), true)
})

test('invalid geometry and modern document section calls preserve the model and history', () => {
  const { studio, document } = open(), section = document.getSection(0), before = copy(document.getModel())
  for (const apply of [() => section.setColumns(0), () => section.setColumns(2, { widths: [100] }), () => section.setColumns(2, { gap: -1 }),
    () => section.setColumnProperties([{ width: 1e6, paddingEnd: 0 }]), () => section.setPageSetup({ pageNumberStart: 0 }),
    () => section.setPageSetup({ pageSize: { width: -1 } }), () => section.setSectionType(9)]) {
    assert.throws(apply); assert.deepEqual(document.getModel(), before)
  }
  assert.equal(studio.editor.history.units[document.id].undo.length, 0)
  const modern = copy(before); modern.metadata.documentFlavor = 2
  const other = open(modern).document
  assert.deepEqual(other.getSections(), []); assert.equal(other.getSection(0), null)
  assert.throws(() => other.insertSectionBreak(0), /traditional/)
})

test('legacy local zero flavor and public unspecified keep flavor and section queries consistent', () => {
  const legacy = { ...domain.createBlankDocument(), id: 'section-facade', blocks: [paragraph('a', 'Text')], metadata: { documentFlavor: 0 } }
  const old = open(legacy).document
  assert.equal(old.isTraditional(), true); assert.equal(old.getSections().length, 1)
  const explicit = open({ id: 'section-facade', documentStyle: { documentFlavor: 0 }, body: { dataStream: 'Text\r\n', paragraphs: [{ startIndex: 4, paragraphId: 'a' }] } }).document
  assert.equal(explicit.isTraditional(), false); assert.deepEqual(explicit.getSections(), [])
})

test('section descriptors and header configuration reads cannot bypass hidden-story view permissions', () => {
  const { document } = open(), header = document.ensurePageHeader()
  document.appendParagraph('Hidden', header)
  const hidden = document.findParagraphByText('Hidden', header).getId()
  document.setPermissionRules([{ id: 'hidden', scope: 'paragraph', targetId: hidden, action: 'view', effect: 'deny', userIds: [] }])
  assert.throws(() => document.getSections(), /permission denied/)
  assert.throws(() => document.getHeaderFooterOptions(), /permission denied/)
})

test('section permission blocks actual column/layout edits and BeforeCommandExecute cannot redirect section patches', async () => {
  const { studio, document } = open(), section = document.getSection(0)
  await section.getPermission().setReadOnly()
  const before = copy(document.getModel()); assert.throws(() => section.setColumns(2)); assert.deepEqual(document.getModel(), before)
  await section.getPermission().setEditable()
  const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.section-api') event.params.patch.marginLeft = 0 })
  assert.throws(() => section.setPageSetup({ marginLeft: 100 }), /改变/)
  listener.dispose()
})


test('native grid kind follows the original public section when a new first section is inserted', () => {
  const input = { ...domain.createBlankDocument(), id: 'native-grid', blocks: [paragraph('a', 'Alpha'), paragraph('tail')],
    metadata: { source: { sectionLayout: [{ sectionPropertiesXml: '<w:sectPr><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>' }] },
      officeSectionLayoutOwners: { version: 1, ids: ['first'] }, univerBodyFirstSectionSource: { gridType: 1, officeStudio: { nativeGridType: 1 } } } }
  const { document, studio } = open(input), original = document.getSection(0)
  const owners = () => document.getModel().metadata.officeSectionLayoutOwners
  assert.equal(original.setGridType(0), true)
  assert.equal(original.getGridType(), 0)
  assert.equal(original.getConfig().officeStudio.nativeGridType, 1)
  for (const gridType of [-1, 4, 0.5, '1', null]) assert.throws(() => original.update({ gridType }), /网格类型/)
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true); assert.equal(original.getGridType(), 1)
  assert.equal(document.redo(), true)
  const inserted = document.insertSectionBreak(2, { gridType: 3 })
  assert.equal(inserted.getGridType(), 3); assert.equal(original.getGridType(), 0)
  const local = document.getModel().blocks.find(item => item.type === 'sectionBreak').id
  assert.notEqual(local, 'first'); assert.deepEqual(owners().ids, [local])
  const reopened = open(document.save()).document
  assert.equal(reopened.getSection(1).getConfig().officeStudio.nativeGridType, 1)
  assert.deepEqual(reopened.getModel().metadata.officeSectionLayoutOwners.ids, [local])
  assert.equal(inserted.remove(), true); assert.deepEqual(owners().ids, ['first'])
  assert.equal(document.undo(), true); assert.deepEqual(owners().ids, [local])
})

test('only deliberate deletion records a removed native section index', () => {
  const marker = { ...paragraph('later'), type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage', setup: {} },
    metadata: { univerBodySectionSource: { gridType: 2 } } }
  const { document } = open({ ...domain.createBlankDocument(), id: 'retire-grid', blocks: [paragraph('a'), marker, paragraph('tail')],
    metadata: { source: { sectionLayout: [{}, {}, {}] }, officeSectionLayoutOwners: { version: 1, ids: ['first', null, 'later'] } } })
  assert.equal(document.getSection(0).remove(), true)
  assert.equal(document.getSection(0).getGridType(), 2)
  assert.deepEqual(document.getModel().metadata.officeSectionLayoutOwners, { version: 1, ids: [null, null, 'first'], removed: [0] })
  assert.equal(document.undo(), true)
  assert.deepEqual(document.getModel().metadata.officeSectionLayoutOwners, { version: 1, ids: ['first', null, 'later'] })
})


for (const native of [true, false]) test(`pre-index native sources survive a new first section, reader IDs ${native}`, () => {
  const original = native ? 'doc-section-break-9' : 'reader-id'
  const marker = { ...paragraph('local'), type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage', setup: {} },
    metadata: { source: { id: original } } }
  const { document } = open({ ...domain.createBlankDocument(), id: 'legacy-owners', blocks: [paragraph('a', 'Alpha'), marker, paragraph('tail')],
    metadata: { source: { documentId: 'doc', sectionLayout: [{}, { startNodeIndex: 9 }],
      blocks: [{ id: original, details: { sectionBreak: { type: 'nextPage' } } }] } } })
  const first = document.getSection(0), inserted = document.insertSectionBreak(2)
  const moved = document.getModel().blocks.find(block => block.type === 'sectionBreak').id
  assert.equal(first.getIndex(), 1)
  assert.deepEqual(document.getModel().metadata.officeSectionLayoutOwners.ids, [moved, 'local'])
  assert.equal(inserted.remove(), true)
  assert.deepEqual(document.getModel().metadata.officeSectionLayoutOwners.ids, ['first', 'local'])
})


test('editing both native dimensions is one public section transaction and survives a snapshot', () => {
  const { document, studio } = open({ ...domain.createBlankDocument(), id: 'section-grid-dimensions', blocks: [paragraph('a', 'A')] })
  const section = document.getSection(0)
  assert.equal(section.update({ gridType: 2, charSpace: -1.5, linePitch: 24 }), true)
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true)
  assert.equal(section.getLinePitch(), undefined)
  assert.equal(document.redo(), true)
  const restored = open(document.save()).document.getSection(0)
  assert.deepEqual([restored.getGridType(), restored.getCharSpace(), restored.getLinePitch()], [2, -1.5, 24])
  assert.equal(restored.setCharSpace(0), true)
  assert.equal(restored.setLinePitch(27.2), true)
  assert.deepEqual([restored.getCharSpace(), restored.getLinePitch()], [0, 27.2])
  for (const value of [null, '2', 1e12]) assert.throws(() => restored.update({ linePitch: value }))
})
