import assert from 'node:assert/strict'
import { test } from 'vitest'
import { DOCUMENT_BODY_TOKENS as token } from '../src/api/document-body-types.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { normalizeDocumentColumnGroupBody as normalize, rebaseDocumentColumnOffset } from '../src/features/document/model/document-column-normalization.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'

const group = (...texts) => token.groupStart + texts.map(text => token.columnStart + text + token.columnEnd).join('') + token.groupEnd
const range = (columnGroupId, stream, part) => ({ columnGroupId, startIndex: stream.indexOf(part), endIndex: stream.indexOf(part) + part.length - 1 })

test('peeling nested markers rebases inclusive ranges and exclusive text spans in UTF-16 without editing the source', () => {
  const inner = group('A😀\r', 'B\r'), outer = group(inner + 'C\r', 'D\r'), dataStream = outer + '\n'
  const st = dataStream.indexOf('😀'), ed = dataStream.indexOf('B') + 1
  const input = { dataStream, columnGroups: [range('inner', dataStream, inner), { ...range('outer', dataStream, outer),
    gap: { v: -2 }, columns: [{ columnId: 'existing', widthRatio: 0, vendor: true }] }],
    paragraphs: [{ startIndex: dataStream.indexOf('\r'), paragraphId: 'first' }], sectionBreaks: [{ startIndex: dataStream.length - 1 }],
    customRanges: [{ startIndex: st, endIndex: ed - 1, rangeId: 'comment' }], textRuns: [{ st, ed }],
    renderedPageBreaks: [ed], officeStudio: { flowBreaks: [{ startIndex: ed }] } }
  const original = structuredClone(input)
  const { body, removedGroupIds, repairedGroupIds, removedOffsets } = normalize(input)
  assert.deepEqual(input, original)
  assert.deepEqual(removedGroupIds, ['inner'])
  assert.deepEqual(repairedGroupIds, ['outer'])
  assert.equal(body.dataStream, group('A😀\rB\rC\r', 'D\r') + '\n')
  assert.deepEqual(body.columnGroups, [{ ...range('outer', body.dataStream, body.dataStream.slice(0, -1)), gap: { v: 12 }, layout: 'fixed', responsive: 'stack',
    columns: [{ columnId: 'existing', widthRatio: 1, vendor: true }, { columnId: 'outer-column-2', widthRatio: 1 }] }])
  const from = body.dataStream.indexOf('😀'), to = body.dataStream.indexOf('B') + 1
  assert.deepEqual(body.textRuns, [{ st: from, ed: to }])
  assert.deepEqual(body.customRanges, [{ startIndex: from, endIndex: to - 1, rangeId: 'comment' }])
  assert.equal(body.paragraphs[0].startIndex, body.dataStream.indexOf('\r'))
  assert.equal(body.sectionBreaks[0].startIndex, body.dataStream.length - 1)
  assert.equal(body.officeStudio.flowBreaks[0].startIndex, to)
  assert.deepEqual(body.renderedPageBreaks, [to])
  assert.equal(rebaseDocumentColumnOffset(ed, removedOffsets), to)
  assert.deepEqual(normalize(body).body, body)
})

test('invalid counts and unmatched columns preserve text, empty groups recover a paragraph, ambiguous boundaries fail', () => {
  for (const text of [group('Z\r'), group('Z\r', '', '', '', '', ''), token.groupStart + token.columnStart + 'Z\r' + token.groupEnd]) {
    const result = normalize({ dataStream: text + '\n', columnGroups: [range('z', text, text)] })
    assert.equal(result.body.dataStream, 'Z\r\n')
    assert.deepEqual(result.body.columnGroups, [])
  }
  const dataStream = group(), record = range('blank', dataStream, dataStream)
  const { body } = normalize({ dataStream, columnGroups: [record] })
  assert.equal(body.dataStream, '\r\n')
  assert.equal(body.paragraphs[0].startIndex, 0)
  assert.equal(body.sectionBreaks[0].startIndex, 1)
  assert.throws(() => normalize({ dataStream, columnGroups: [record, { ...record }] }), RangeError)
  assert.throws(() => normalize({ dataStream: token.groupStart + dataStream + token.groupEnd,
    columnGroups: [{ ...record, endIndex: 2 }, { ...record, startIndex: 1, endIndex: 3 }] }), RangeError)
})

test('tree normalization keeps the selected paragraph and rolls back on permission denial', () => {
  const model = createBlankDocument(), p = createParagraph('A')
  model.blocks = [p]
  const point = { blockId: p.id, offset: 1 }, selection = { anchor: point, focus: point }
  executeDocumentCommand(model, selection, { id: 'doc.command.wrap-column-group', columnGroupId: 'outer', blockIds: [p.id], columnCount: 2 })
  const wrapper = model.blocks[0], inner = structuredClone(wrapper)
  inner.id = 'nested'
  inner.columns.columns = [{ ...inner.columns.columns[0], id: 'nested-1', blocks: [p] }]
  wrapper.columns.columns[0].blocks = [inner]
  wrapper.columns.columns[0].widthRatio = -1
  wrapper.columns.gap = -2
  const damaged = structuredClone(model), command = { id: 'doc.command.normalize-column-groups' }
  assert.throws(() => executeDocumentCommand(model, selection, command, { documentId: model.id, userId: 'viewer', readOnly: true }))
  assert.deepEqual(model, damaged)
  const next = executeDocumentCommand(model, selection, command)
  assert.deepEqual(next.focus, point)
  assert.equal(model.blocks[0].columns.gap, 12)
  assert.equal(model.blocks[0].columns.columns[0].widthRatio, 1)
  assert.equal(model.blocks[0].columns.columns[0].blocks[0].id, p.id)
  const repaired = structuredClone(model)
  executeDocumentCommand(model, next, command)
  assert.deepEqual(model, repaired)
})

test('raw DOCX blocks, exclusions and decorations follow a stripped one-column group', () => {
  const dataStream = group('A😀B\r') + '\n', startIndex = dataStream.indexOf('😀'), endIndex = dataStream.indexOf('B')
  const source = { dataStream, columnGroups: [range('one', dataStream, dataStream.slice(0, -1))],
    docxRawBlocks: [{ startIndex, endIndex, xml: '<w:r/>' }], customDecorations: [{ startIndex, endIndex, id: 'mark' }],
    docxExportExcludedRanges: [{ start: startIndex, end: endIndex + 1 }] }
  const { body } = normalize(source)
  assert.deepEqual(body.customDecorations, [{ startIndex: 1, endIndex: 3, id: 'mark' }])
  assert.deepEqual(body.docxRawBlocks, [{ startIndex: 1, endIndex: 3, xml: '<w:r/>' }])
  assert.deepEqual(body.docxExportExcludedRanges, [{ start: 1, end: 4 }])
  assert.equal(source.customDecorations[0].startIndex, startIndex)
  assert.throws(() => normalize({ ...source, customDecorations: [{ startIndex: 0, endIndex: 0 }] }), RangeError)
})

test('metadata-only column repair materializes fixed and stack defaults once and preserves authored alternatives', () => {
  const dataStream = group('a\r', 'b\r'), base = { ...range('g', dataStream, dataStream), gap: { v: 0 },
    columns: ['left', 'right'].map(columnId => ({ columnId, widthRatio: 1 })) }
  const result = normalize({ dataStream, columnGroups: [base] })
  assert.deepEqual(result.repairedGroupIds, ['g'])
  assert.deepEqual(result.body.columnGroups, [{ ...base, layout: 'fixed', responsive: 'stack' }])
  assert.deepEqual(normalize(result.body).repairedGroupIds, [])
  const explicit = { ...base, layout: 'auto', responsive: 'shrink' }
  assert.deepEqual(normalize({ dataStream, columnGroups: [explicit] }).body.columnGroups, [explicit])
})

test('flattening retains standalone DOCX XML offsets and stable equal-range order', () => {
  const dataStream = group('AB\r') + '\n', offset = dataStream.indexOf('A')
  const item = (rangeId, startIndex) => ({ rangeId, startIndex, endIndex: offset + 1 })
  const { body } = normalize({ dataStream, columnGroups: [range('g', dataStream, dataStream.slice(0, -1))],
    docxRawBlocks: [{ startIndex: offset + 1, xml: '<w:customXml/>' }],
    customRanges: [item('last', offset + 1), item('inner', offset), item('outer', offset)],
    textRuns: [{ st: offset + 1, ed: offset + 2 }, { st: offset, ed: offset + 1 }] })
  assert.deepEqual(body.docxRawBlocks, [{ startIndex: 1, xml: '<w:customXml/>' }])
  assert.deepEqual(body.customRanges.map(item => item.rangeId), ['inner', 'outer', 'last'])
  assert.deepEqual(body.textRuns, [{ st: 0, ed: 1 }, { st: 1, ed: 2 }])
})

test('rebased sections and source decorations keep source order at identical positions', () => {
  const broken = group('A\r'), dataStream = broken + 'B\r\n', a = dataStream.indexOf('A'), b = dataStream.indexOf('B')
  const entries = [b, a, a].map((startIndex, order) => ({ startIndex, endIndex: startIndex, order }))
  const input = { dataStream, columnGroups: [range('x', dataStream, broken)], sectionBreaks: entries.map(({ startIndex }) => ({ startIndex })),
    customDecorations: entries, docxRawBlocks: entries.map(({ startIndex, order }) => ({ startIndex, xml: String(order) })),
    docxExportExcludedRanges: entries.map(({ startIndex }) => ({ start: startIndex, end: startIndex + 1 })) }
  const { body } = normalize(input)
  assert.deepEqual(body.customDecorations.map(item => item.order), [1, 2, 0])
  assert.deepEqual(body.docxRawBlocks.map(item => item.xml), ['1', '2', '0'])
  assert.deepEqual(body.docxExportExcludedRanges.map(item => [item.start, item.end]), [[0, 1], [0, 1], [2, 3]])
  assert.deepEqual(body.sectionBreaks.map(item => item.startIndex), [0, 0, 2])
  assert.equal(input.customDecorations[0].startIndex, b)
})


test('missing column identities reserve later authored names and reject competing stored identities atomically', () => {
  const left = group('L\r', 'M\r'), right = group('N\r', 'R\r'), dataStream = left + right + '\n'
  const input = { dataStream, columnGroups: [range('left', dataStream, left), { ...range('right', dataStream, right),
    columns: [{ columnId: 'left-column-1', widthRatio: 2 }, { columnId: 'left-column-1-2', widthRatio: 3 }] }] }
  const original = structuredClone(input), { body } = normalize(input)
  assert.deepEqual(body.columnGroups[0].columns.map(item => item.columnId), ['left-column-1-3', 'left-column-2'])
  assert.deepEqual(body.columnGroups[1].columns, input.columnGroups[1].columns)
  assert.deepEqual(normalize(body).body, body)
  assert.deepEqual(input, original)
  input.columnGroups[0].columns = [{ columnId: 'left-column-1' }]
  const damaged = structuredClone(input)
  assert.throws(() => normalize(input), RangeError)
  assert.deepEqual(input, damaged)
})

test('tree normalization applies the same fixed/stack defaults and never overwrites an authored sibling id', () => {
  const model = createBlankDocument(), p = model.blocks[0], point = { blockId: p.id, offset: 0 }
  const selection = { anchor: point, focus: point }, command = { id: 'doc.command.normalize-column-groups' }
  executeDocumentCommand(model, selection, { id: 'doc.command.wrap-column-group', columnGroupId: 'g', blockIds: [p.id], columnCount: 2 })
  const group = model.blocks[0].columns
  delete group.layout; delete group.responsive; delete group.columns[0].id
  group.columns[1].id = 'g-column-1'
  const next = executeDocumentCommand(model, selection, command)
  const fixed = model.blocks[0].columns
  assert.equal(fixed.layout, 'fixed'); assert.equal(fixed.responsive, 'stack')
  assert.deepEqual(fixed.columns.map(column => column.id), ['g-column-1-2', 'g-column-1'])
  assert.deepEqual(next.focus, point)
  fixed.columns[0].id = fixed.columns[1].id
  const damaged = structuredClone(model)
  assert.throws(() => executeDocumentCommand(model, next, command), RangeError)
  assert.deepEqual(model, damaged)
})
