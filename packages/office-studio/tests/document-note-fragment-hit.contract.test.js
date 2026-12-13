import { documentNoteArrivalCurrent } from '../src/features/document/controllers/document-note-canvas.ts'
import { documentImageAtPoint } from '../src/features/document/controllers/document-image-canvas.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { test } from 'vitest'
import assert from 'node:assert/strict'
import { activeDocumentNoteFragment, documentNoteControlAtPoint, hitTestDocumentNoteRegion } from '../src/features/document/layout/document-note-hit.ts'
import { documentFlowContentFragments } from '../src/features/document/layout/document-note-layout-common.ts'
import { documentLayoutForBlockHost } from '../src/features/document/layout/document-auxiliary-layout.ts'

function notes() {
  const host = { kind: 'note', noteKind: 'endnote', noteId: 'a' }
  const column = (index, y) => ({ index, x: 10 + 100 * index, y, width: 90, height: 100 })
  const page = { index: 0, x: 0, y: 0, width: 210, height: 220, content: { x: 10, y: 10, width: 190, height: 200 },
    sections: [{ fragment: 2, columns: [column(0, 10), column(1, 10)] }, { fragment: 3, columns: [column(0, 110)] }] }
  const right = { page: 0, x: 110, y: 30, width: 60, height: 18, column: 1, sectionFragment: 2 }
  const next = { ...right, x: 10, y: 130, column: 0, sectionFragment: 3 }
  const line = { ...right, target: { blockId: 'text' }, start: 0, end: 0, baseline: 42, glyphs: [] }
  const result = { lines: [line], dividers: [], cells: [], images: [{ ...next, blockId: 'photo' }],
    sourceBreaks: [{ ...right, blockId: 'break' }], structureFragments: [{ ...next, blockId: 'container' }] }
  const auxiliaryContent = documentFlowContentFragments(result, { pages: [page] }, host, 'body')
  return { host, layout: { auxiliaryContent, pages: [page], lines: [], cells: [], pageContent: [],
    sourceBreaks: [{ blockId: 'body-break' }], structureFragments: [{ blockId: 'body-container' }] } }
}

test('same-page note fragments follow the section before the column and cannot borrow another caret', () => {
  const { layout, host } = notes()
  assert.deepEqual(layout.auxiliaryContent.map(item => [item.columns[0].index, item.continuedBefore, item.continuedAfter]),
    [[1, false, true], [0, true, false]])
  assert.equal(hitTestDocumentNoteRegion(layout, 120, 33).point.blockId, 'text')
  const photo = hitTestDocumentNoteRegion(layout, 20, 133)
  assert.deepEqual(photo.host, host)
  assert.equal(photo.point, undefined)
  assert.equal(hitTestDocumentNoteRegion(layout, 105, 33), undefined)
  const scoped = documentLayoutForBlockHost(layout, host)
  assert.deepEqual(scoped.sourceBreaks.map(item => item.blockId), ['break'])
  assert.deepEqual(scoped.structureFragments.map(item => item.blockId), ['container'])
  layout.pages[0].isParityBlank = true
  assert.equal(hitTestDocumentNoteRegion(layout, 120, 33), undefined)
})

test('one note layout with multiple columns accepts the pointed column and excludes the gutter', () => {
  const { layout } = notes(), [content] = layout.auxiliaryContent
  Object.assign(content, { x: 10, width: 190, columns: layout.pages[0].sections[0].columns })
  assert.equal(hitTestDocumentNoteRegion(layout, 120, 33).point.blockId, 'text')
  assert.equal(hitTestDocumentNoteRegion(layout, 20, 33).point, undefined)
  assert.equal(hitTestDocumentNoteRegion(layout, 105, 33), undefined)
})

test('the drag endpoint is local to the active note and an image-only fragment remains directly hittable', () => {
  const { layout, host } = notes()
  const model = createBlankDocument()
  model.blocks = [{ ...createParagraph(''), id: 'photo', type: 'image', runs: [], metadata: {
    image: { src: 'data:image/png;base64,AA==', width: 60, height: 18, wrappingStyle: 'inFrontOfText' } } }]
  const photo = layout.auxiliaryContent[1].images[0]
  Object.assign(photo, { objectImage: true, host })
  assert.equal(activeDocumentNoteFragment(layout, host, 120, 33).region.point.blockId, 'text')
  assert.equal(activeDocumentNoteFragment(layout, host, 105, 33), undefined)
  assert.equal(activeDocumentNoteFragment(layout, { ...host, noteId: 'other' }, 20, 133), undefined)
  const hit = activeDocumentNoteFragment(layout, host, 20, 133)
  assert.equal(hit.region.point, undefined)
  assert.equal(documentImageAtPoint(model, hit.fragment, 20, 133), photo)
  photo.clip = { x: 40, y: 130, width: 20, height: 18 }
  assert.equal(documentImageAtPoint(model, hit.fragment, 20, 133), undefined)
  photo.drawingGroupId = 'group'
  assert.equal(documentImageAtPoint(model, hit.fragment, 45, 133), undefined)
})


test('column projections cannot reintroduce another column via auxiliary or page content', () => {
  const { layout, host } = notes(), [content] = layout.auxiliaryContent
  Object.assign(content, { x: 10, width: 190, columns: layout.pages[0].sections[0].columns })
  const { fragment } = activeDocumentNoteFragment(layout, host, 20, 33)
  const [local] = fragment.auxiliaryContent
  assert.deepEqual(local.columns.map(column => column.index), [0])
  assert.equal(local.width, 90)
  assert.deepEqual(local.lines, [])
  assert.deepEqual(local.sourceBreaks, [])
  assert.equal(local.lines, fragment.pageContent[0].lines)
  assert.equal(content.lines.length, 1)
  assert.equal(content.columns.length, 2)
})

test('note image arrival accepts the host transition and rejects stale or inspection sessions', () => {
  const { host } = notes()
  const before = { valid: true, generation: 4, modelRevision: 8, location: { kind: 'body' } }
  const current = { ...before, generation: 5, location: { kind: 'body', host } }
  assert.equal(documentNoteArrivalCurrent(host, before, current), true)
  for (const stale of [undefined, before, { ...current, valid: false }, { ...current, modelRevision: 9 },
    { ...current, location: { kind: 'body', host, stored: true } },
    { ...current, location: { kind: 'body', host: { ...host, noteId: 'b' } } }]) {
    assert.equal(documentNoteArrivalCurrent(host, before, stale), false)
  }
})


test('inactive note controls retain cell and fragment identity and repeated headers do not become editable markers', () => {
  const { layout, host } = notes(), [content] = layout.auxiliaryContent
  const line = content.lines[0]
  Object.assign(line, { tableCellId: 'cell', markerStyle: { x: 110, width: 16, picture: true } })
  const area = { x: 110, y: 30, width: 60, height: 18, page: 0, column: 1, sectionFragment: 2,
    depth: 0, host, tableId: 'table', repeatedHeader: false }
  const cell = { ...area, sectionId: line.sectionId, cellId: 'cell', row: 0, columnIndex: 0 }
  const table = { ...area, sectionId: line.sectionId, sourceStart: 0, sourceEnd: 18, columnWidths: [60], rows: [] }
  content.cells = [cell]
  content.tableFragments = [table]
  const duplicate = { ...line, sectionId: 'previous', target: { blockId: 'previous-text' } }
  content.lines = [duplicate]
  assert.equal(documentNoteControlAtPoint(layout, 120, 33).kind, 'table')
  content.lines = [duplicate, line]
  const marker = documentNoteControlAtPoint(layout, 120, 33)
  assert.equal(marker.kind, 'marker')
  assert.equal(marker.point.blockId, 'text')
  assert.equal(marker.point.pageAffinity, 0)
  assert.equal(documentNoteControlAtPoint(layout, 105, 33), undefined)
  table.repeatedHeader = cell.repeatedHeader = line.repeatedHeader = true
  const repeated = documentNoteControlAtPoint(layout, 120, 33)
  assert.equal(repeated.kind, 'table')
  assert.equal(repeated.cellHit.cell, cell)
  assert.notEqual(repeated.key, marker.key)
  table.sourceStart = 40
  assert.notEqual(documentNoteControlAtPoint(layout, 120, 33).key, repeated.key)
  table.repeatedHeader = cell.repeatedHeader = false
  content.lines = []
  assert.equal(documentNoteControlAtPoint(layout, 120, 33).kind, 'table')
})


test('first note table gesture keeps the physical strip, input generation and device-specific seam ownership', () => {
  const { layout, host } = notes(), [content] = layout.auxiliaryContent
  const area = { x: 110, y: 30, width: 60, height: 18, page: 0, column: 1, sectionFragment: 2,
    depth: 0, host, tableId: 'table', repeatedHeader: false }
  content.cells = ['a', 'b'].map((cellId, columnIndex) => ({ ...area, x: 110 + 30 * columnIndex,
    width: 30, cellId, row: 0, columnIndex }))
  const table = { ...area, sourceStart: 0, sourceEnd: 18, columnWidths: [30, 30],
    rows: [{ row: 0, y: 30, height: 18 }] }
  content.tableFragments = [table]
  const line = content.lines[0]
  Object.assign(line, { width: 30, tableCellId: 'a' })
  // A separate section can repeat the same column and cell identities. Only
  // geometry from the section carried by the actual line may supply a caret.
  assert.equal(documentNoteControlAtPoint(layout, 120, 33, 'desktop').point, undefined)
  assert.equal(line.sectionId, 'body')
  for (const item of [table, ...content.cells]) item.sectionId = line.sectionId
  const desktop = documentNoteControlAtPoint(layout, 120, 33, 'desktop')
  assert.equal(desktop.point.blockId, 'text')
  assert.equal(documentNoteControlAtPoint(layout, 140, 33, 'touch').cellHit.cell.cellId, 'a')
  const second = documentNoteControlAtPoint(layout, 140, 33, 'desktop')
  assert.equal(second.cellHit.cell.cellId, 'b')
  assert.equal(second.point, undefined)
  content.cells[0].x += 1
  assert.notEqual(documentNoteControlAtPoint(layout, 120, 33, 'desktop').key, desktop.key)
  table.repeatedHeader = line.repeatedHeader = content.cells[0].repeatedHeader = true
  assert.equal(documentNoteControlAtPoint(layout, 120, 33, 'touch').point, undefined)
  const before = { valid: true, generation: 4, modelRevision: 8, location: { kind: 'body' } }
  const later = { ...before, generation: 6, location: { kind: 'body', host } }
  assert.equal(documentNoteArrivalCurrent(host, before, later), false)
})
