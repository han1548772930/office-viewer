import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { documentTextFields, setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { readDocumentReview } from '../src/features/document/services/document-review.ts'
import { getDocumentMailMergeData, normalizeDocumentMailMergeData, documentMailMergeDataFromRows, setDocumentMailMergeData } from '../src/features/document/services/document-mail-merge-data.ts'
import { documentMailMergeFieldInstruction, evaluateDocumentMailMergeField } from '../src/features/document/services/document-mail-merge-fields.ts'
import { generateDocumentMailMerge, insertDocumentMailMergeField, prepareDocumentMailMergeRecord } from '../src/features/document/services/document-mail-merge.ts'
import { readDocumentMailMergeConnectionData } from '../src/features/document/services/document-mail-merge-connection.ts'
import { bindDocumentMailMergeFieldMappings } from '../src/features/document/services/document-mail-merge-field-mapping.ts'
import { documentMailMergeDataFromWorkbook, importDocumentMailMergeData } from '../src/features/document/services/document-mail-merge-import.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'

// Drafts only: runtime, browser, native Office and performance validation are deferred.
const data = { version: 1, fields: ['Name', 'Amount', 'Code'], records: [['Alice', 12.5, '001'], ['', 0, '002'], ['Bob', false, null]] }
const context = { documentId: 'template', userId: 'editor' }
function evaluate(instruction, recordIndex = 0, sequence = 1) {
  return evaluateDocumentMailMergeField({ field: instruction.split(' ')[0], instruction }, { data, recordIndex, sequence, locale: 'en-US' })
}
function fixture(instruction = 'MERGEFIELD Name') {
  const model = createBlankDocument(); model.id = 'template'; model.name = 'Letter'
  const paragraph = createParagraph('Dear «Name»!'); paragraph.id = 'p'; model.blocks = [paragraph]
  setDocumentTextFields(paragraph, [{ id: 'name', field: instruction.split(' ')[0], instruction, cachedResult: '«Name»', startOffset: 5, endOffset: 11 }])
  return model
}
test('recipient validation retains zero, false, leading zeros and ordered field columns', () => {
  assert.deepEqual(normalizeDocumentMailMergeData(data), data)
  assert.deepEqual(documentMailMergeDataFromRows([['Name', 'Code'], ['A', '001']]).records, [['A', '001']])
  assert.throws(() => normalizeDocumentMailMergeData({ ...data, fields: ['A', 'a'] }))
  assert.throws(() => normalizeDocumentMailMergeData({ ...data, records: [['A']] }))
  assert.throws(() => normalizeDocumentMailMergeData({ ...data, records: [['A', Infinity, 'x']] }))
})

test('spreadsheet recipients use the real used range and retain number and 1904 date presentation', async () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]; workbook.date1904 = true
  const put = (row, col, value, numberFormat) => {
    const cell = createCell(row, col, value)
    if (numberFormat) cell.authoredStyle.numberFormat = numberFormat
    sheet.cells[cell.id] = cell
  }
  put(2, 3, 'Code'); put(2, 4, 'Date'); put(3, 3, 7, '000'); put(3, 4, 0, 'yyyy-mm-dd')
  const before = JSON.stringify(workbook)
  const result = await documentMailMergeDataFromWorkbook(workbook, { worksheet: sheet.name, locale: 'en-US' }, 'editor', () => {})
  assert.deepEqual(result.fields, ['Code', 'Date']); assert.deepEqual(result.records, [['007', '1904-01-01']])
  assert.equal(JSON.stringify(workbook), before)
})

test('a separate workbook header retains the first recipient and pads to its column count', async () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  for (const cell of [createCell(2, 3, 'Alice'), createCell(3, 3, 'Bob')]) sheet.cells[cell.id] = cell
  const options = { fields: ['Name', 'Optional'] }
  const result = await documentMailMergeDataFromWorkbook(workbook, options, 'editor', () => {})
  assert.deepEqual(result.fields, options.fields)
  assert.deepEqual(result.records, [['Alice', ''], ['Bob', '']])
  const overflow = createCell(3, 5, 'extra'); sheet.cells[overflow.id] = overflow
  await assert.rejects(documentMailMergeDataFromWorkbook(workbook, options, 'editor', () => {}), RangeError)
})

test('recipient workbook import uses the supplied instance parser and always releases its client', async () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  for (const cell of [createCell(0, 0, 'Name'), createCell(1, 0, 'Alice')]) sheet.cells[cell.id] = cell
  const file = new File(['fixture'], 'recipients.xlsx'), controller = new AbortController()
  let disposed = 0, current = true, fail = false
  const check = () => { if (!current) throw new Error('stale recipients') }
  const factory = () => ({
    async parse(source, options) {
      assert.equal(source, file); assert.equal(options.unitId, 'template'); assert.equal(options.baseRevision, 7)
      assert.equal(options.signal, controller.signal); assert.equal(options.isCurrent(), true)
      if (fail) current = false
      return { kind: 'workbook', model: workbook }
    }, dispose() { disposed++ },
  })
  const result = await importDocumentMailMergeData(file, {}, 'template', 7, { signal: controller.signal }, check, 'editor', factory)
  assert.deepEqual(result.records, [['Alice']]); assert.equal(disposed, 1)
  fail = true
  await assert.rejects(importDocumentMailMergeData(file, {}, 'template', 7, { signal: controller.signal }, check, 'editor', factory), /stale/)
  assert.equal(disposed, 2)
})

test('native header import aborts before the data read and does not publish stale data', async () => {
  const connection = { source: 'https://example.test/data.xlsx', headerSource: 'https://example.test/columns.csv', worksheet: 'Data' }
  const controller = new AbortController()
  let reads = 0
  await assert.rejects(readDocumentMailMergeConnectionData(connection, { signal: controller.signal }, () => {}, async (source, options) => {
    assert.equal(source, connection.headerSource); assert.equal(options.worksheet, undefined)
    reads++; controller.abort(); return { ...data, records: [] }
  }), error => error.name === 'AbortError')
  assert.equal(reads, 1)
  let current = true
  await assert.rejects(readDocumentMailMergeConnectionData(connection, {}, () => { if (!current) throw new Error('stale template') }, async (source, options) => {
    if (source === connection.headerSource) return { ...data, records: [] }
    assert.deepEqual(options.fields, data.fields); assert.equal(options.worksheet, 'Data')
    current = false; return data
  }), /stale template/)
})

test('a Word connection declaring headerless data requires independent field names', async () => {
  const connection = { source: 'https://example.test/data.csv', firstRowHeader: false }
  const read = async (_source, options) => ({ version: 1, fields: options.fields, records: [['first']] })
  await assert.rejects(readDocumentMailMergeConnectionData(connection, {}, () => {}, () => assert.fail('read without header')))
  assert.deepEqual((await readDocumentMailMergeConnectionData(connection, { fields: ['Name'] }, () => {}, read)).records, [['first']])
})

test('spreadsheet recipients reject unreadable ranges, sparse over-budget extents and cancellation', async () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  for (const cell of [createCell(0, 0, 'Name'), createCell(1, 0, 'A')]) sheet.cells[cell.id] = cell
  sheet.rangeProtectionRules = [{ id: 'private', ownerUserId: 'other', viewState: 'noOneElseCanView', editState: 'onlyOwnerCanEdit', allowedUserIds: [],
    ranges: [{ startRow: 1, endRow: 1, startCol: 0, endCol: 0 }] }]
  await assert.rejects(documentMailMergeDataFromWorkbook(workbook, {}, 'editor', () => {}))
  sheet.rangeProtectionRules = []
  const distant = createCell(100_001, 0, 'outside'); sheet.cells[distant.id] = distant
  await assert.rejects(documentMailMergeDataFromWorkbook(workbook, {}, 'editor', () => {}))
  delete sheet.cells[distant.id]
  const controller = new AbortController(); controller.abort()
  await assert.rejects(documentMailMergeDataFromWorkbook(workbook, { signal: controller.signal }, 'editor', () => {}), error => error.name === 'AbortError')
})
test('merge values apply conditional affixes and Word number/general switches', () => {
  assert.equal(evaluate('MERGEFIELD Name \\b "Hello " \\f "!"'), 'Hello Alice!')
  assert.equal(evaluate('MERGEFIELD Name \\b "Hello " \\f "!"', 1), '')
  assert.equal(evaluate('MERGEFIELD Amount \\# "0.00"'), '12.50')
  assert.equal(evaluate('MERGEFIELD Amount', 1), '0')
  assert.equal(evaluate('MERGEFIELD Amount', 2), 'false')
  assert.equal(evaluate('MERGEFIELD Name \\* UPPER'), 'ALICE')
  assert.equal(evaluate('MERGEFIELD name'), 'Alice')
})
test('record and output sequence are independent when filtering recipients', () => {
  assert.equal(evaluate('MERGEREC', 2, 1), '3'); assert.equal(evaluate('MERGESEQ', 2, 1), '1')
})
test('IF evaluates typed operands, nested merge fields and wildcards without evaluating scripts', () => {
  assert.equal(evaluate('IF { MERGEFIELD Amount } > "10" "high" "low"'), 'high')
  assert.equal(evaluate('IF { MERGEFIELD Name } = "A*" "yes" "no"'), 'yes')
  assert.equal(evaluate('IF "1" = "1" "globalThis.alert()" "no"'), 'globalThis.alert()')
  assert.equal(evaluate('IF "a" = "b" "true"'), '')
  assert.equal(evaluate('IF "a\nb" = "a?b" "yes" "no"'), 'yes')
  assert.equal(evaluate('IF "😀" = "?" "yes" "no"'), 'yes')
  assert.throws(() => evaluate('IF { INCLUDETEXT x } = "x" "yes" "no"'))
  assert.throws(() => evaluate('MERGEFIELD Missing'))
  assert.throws(() => evaluate('MERGEFIELD Name \\unknown "x"'))
})
test('a native connection binds declared mappings to header columns without renaming ordinary merge fields', async () => {
  const fieldMappings = [{ mappedName: 'First Name', column: 1 }, { mappedName: 'Department', column: null }]
  const imported = await readDocumentMailMergeConnectionData({ source: 'https://example.test/data.csv',
    headerSource: 'https://example.test/header.csv', fieldMappings }, {}, () => {}, (source, { fields }) => {
    if (source.endsWith('header.csv')) return Promise.resolve({ version: 1, fields: ['FirstName', 'Given name'], records: [] })
    assert.deepEqual(fields, ['FirstName', 'Given name'])
    return Promise.resolve({ version: 1, fields, records: [['Plain', 'Alice'], ['Other', null]] })
  })
  assert.deepEqual(imported.fieldMappings, [{ name: 'First Name', column: 'Given name' }, { name: 'Department', column: null }])
  const template = fixture('IF { MERGEFIELD First_Name \\m } = "Alice" { MERGEFIELD FirstName } { MERGEFIELD Department \\m \\b "dept " }')
  assert.equal(runText(prepareDocumentMailMergeRecord(template, imported, { recordIndex: 0, keepFields: true }, context).model.blocks[0].runs), 'Dear Plain!')
  const empty = prepareDocumentMailMergeRecord(template, imported, { recordIndex: 1 }, context).model
  assert.equal(runText(empty.blocks[0].runs), 'Dear !')
  assert.equal(documentTextFields(empty.blocks[0]).length, 0)
  assert.equal(runText(template.blocks[0].runs), 'Dear «Name»!')
  assert.throws(() => prepareDocumentMailMergeRecord(fixture('MERGEFIELD FirstName \\m'), { version: 1, fields: ['FirstName'],
    records: [['Should not use this column']] }, { recordIndex: 0 }, context), /不存在映射字段/)
  assert.throws(() => evaluate('MERGEFIELD Name \\b \\m'), /缺少参数/)
})

test('Word positional mappings retain empty fields and distinguish stored headers from aliases', () => {
  const fields = ['Mapped only', 'Direct'], mappings = Array.from({ length: 30 }, () => ({ column: null }))
  mappings[2] = { column: 0, mappedName: 'Last Name' } // Word ignores this cached slot label.
  mappings[4] = { column: 1 }
  mappings[29] = { column: 999 } // Out-of-range OOXML references identify the first column.
  const bound = bindDocumentMailMergeFieldMappings(mappings, fields)
  assert.equal(bound.find(item => item.name === 'First Name').column, 'Mapped only')
  assert.equal(bound.find(item => item.name === 'Last Name').column, 'Direct')
  assert.equal(bound.find(item => item.name === 'Department').column, 'Mapped only')
  assert.equal(bound.find(item => item.name === 'Middle Name').column, null)
  assert.throws(() => bindDocumentMailMergeFieldMappings([{ mappedName: 'First Name', column: 0 },
    { mappedName: 'First_Name', column: 1 }], fields), /映射有冲突/)
  assert.throws(() => normalizeDocumentMailMergeData({ ...data, fieldMappings: [{ name: 'First Name', column: 'Missing' }] }), /来源列不存在/)
})

test('saved mapping survives reopening the stored recipient data and is stripped from generated copies', () => {
  const template = fixture('MERGEFIELD First_Name \\m \\f "?"')
  const input = { ...data, fieldMappings: [{ name: 'First Name', column: 'Name' }] }
  setDocumentMailMergeData(template, input)
  const stored = getDocumentMailMergeData(template, { open: xml => ({ resolve: () => ({ value: xml.match(/<data>(.*?)<\/data>/u)[1] }), dispose() {} }) })
  assert.deepEqual(stored, input)
  const out = prepareDocumentMailMergeRecord(template, stored, { recordIndex: 0 }, context)
  assert.equal(runText(out.model.blocks[0].runs), 'Dear Alice?!')
  assert.deepEqual(out.model.customXmlParts, [])
  assert.equal(template.customXmlParts.length, 1)
})

test('quoted merge field names escape their literal code characters', () => {
  assert.equal(documentMailMergeFieldInstruction('Full "Name"'), 'MERGEFIELD "Full \\"Name\\""')
  assert.throws(() => documentMailMergeFieldInstruction('line\nbreak'))
})
test('preview resolves each fresh template and leaves all template content untouched', () => {
  const source = fixture(), before = JSON.stringify(source)
  const empty = prepareDocumentMailMergeRecord(source, data, { recordIndex: 1, keepFields: true }, context)
  const next = prepareDocumentMailMergeRecord(source, data, { recordIndex: 2, keepFields: true }, context)
  assert.equal(runText(empty.model.blocks[0].runs), 'Dear !')
  assert.equal(documentTextFields(empty.model.blocks[0])[0].endOffset, 5)
  assert.equal(runText(next.model.blocks[0].runs), 'Dear Bob!')
  assert.equal(documentTextFields(next.model.blocks[0])[0].instruction, 'MERGEFIELD Name')
  assert.equal(JSON.stringify(source), before)
})
test('output materializes merge fields into text and removes recipient data from generated documents', () => {
  const source = fixture(); setDocumentMailMergeData(source, data)
  const output = prepareDocumentMailMergeRecord(source, data, { recordIndex: 0 }, context)
  assert.equal(runText(output.model.blocks[0].runs), 'Dear Alice!')
  assert.equal(documentTextFields(output.model.blocks[0]).length, 0)
  assert.equal(output.model.customXmlParts.length, 0)
  assert.notEqual(output.model.id, source.id)
  assert.equal(source.customXmlParts.length, 1)
})
test('a multi-line merge result relocates pending field and tail revisions without creating a merge-author entry', () => {
  const source = fixture(), author = { blockId: 'p', author: 'Template author' }
  setDocumentRevisionState(source, { version: 1, tracking: true, unresolved: [], changes: [
    { ...author, id: 'field-insertion', kind: 'insertion', startOffset: 5, endOffset: 11 },
    { ...author, id: 'tail-deletion', kind: 'deletion', startOffset: 11, endOffset: 11, runs: createParagraph('?').runs },
    { ...author, id: 'tail-insertion', kind: 'insertion', startOffset: 11, endOffset: 12 },
  ] })
  const before = JSON.stringify(source)
  const output = prepareDocumentMailMergeRecord(source, { version: 1, fields: ['Name'], records: [['Al\n🙂']] }, { recordIndex: 0 }, context).model
  assert.deepEqual(output.blocks.map(block => runText(block.runs)), ['Dear Al', '🙂!'])
  const tail = output.blocks[1].id
  assert.deepEqual(readDocumentReview(output, context, true).items.map(item =>
    [item.kind, item.text, item.author, item.selection.anchor.blockId, item.selection.anchor.offset, item.selection.focus.offset]), [
    ['insertion', 'Al', author.author, 'p', 5, 7], ['insertion', '🙂', author.author, tail, 0, 2],
    ['deletion', '?', author.author, tail, 2, 2], ['insertion', '!', author.author, tail, 2, 3],
  ])
  assert.equal(documentRevisionState(output).changes[0].id, 'field-insertion')
  assert.equal(JSON.stringify(source), before)
})

test('merge field cache updates rebase header revision owners without altering body revisions', () => {
  const source = fixture(), header = source.blocks[0]
  header.id = 'header'
  source.blocks = [{ ...createParagraph('Body'), id: 'body' }]
  const content = projectDocumentStoryBlocks({ blocks: [header], runs: [], paragraphs: [] }).content
  source.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'Dear «Name»!', storyContent: { header: content } } }
  setDocumentRevisionState(source, { version: 1, tracking: true, unresolved: [], changes: [
    { id: 'body-addition', kind: 'insertion', blockId: 'body', author: 'Body author', startOffset: 0, endOffset: 4 },
    { id: 'header-field', kind: 'insertion', blockId: 'header', author: 'Template author', startOffset: 5, endOffset: 11 },
    { id: 'header-tail', kind: 'insertion', blockId: 'header', author: 'Template author', startOffset: 11, endOffset: 12 },
  ] })
  const before = JSON.stringify(source)
  const output = prepareDocumentMailMergeRecord(source, { version: 1, fields: ['Name'], records: [['Al\n🙂']] }, { recordIndex: 0 }, context).model
  const items = readDocumentReview(output, context, true).items
  assert.deepEqual(items.map(item => [item.text, item.host?.story]), [['Body', undefined], ['Al', 'header'], ['🙂', 'header'], ['!', 'header']])
  assert.equal(JSON.stringify(source), before)
})

test('merge and field insertion reject denied scopes without publishing partial changes', () => {
  const source = fixture(); source.permissionRules = [{ id: 'no', scope: 'entity', targetId: 'name', action: 'edit', effect: 'deny', userIds: ['editor'] }]
  const before = JSON.stringify(source)
  assert.throws(() => prepareDocumentMailMergeRecord(source, data, { recordIndex: 0 }, context))
  assert.equal(JSON.stringify(source), before)
  source.permissionRules = [{ id: 'no', scope: 'paragraph', targetId: 'p', action: 'edit', effect: 'deny', userIds: ['editor'] }]
  assert.throws(() => insertDocumentMailMergeField(source, { anchor: { blockId: 'p', offset: 0 }, focus: { blockId: 'p', offset: 0 } }, 'Code', context))
})
test('a locked source field retains its cached result and native identity', () => {
  const source = fixture(); const [field] = documentTextFields(source.blocks[0]); setDocumentTextFields(source.blocks[0], [{ ...field, locked: true }])
  const output = prepareDocumentMailMergeRecord(source, data, { recordIndex: 0 }, context)
  assert.equal(output.updatedFields, 0); assert.equal(runText(output.model.blocks[0].runs), 'Dear «Name»!')
  assert.equal(documentTextFields(output.model.blocks[0])[0].id, 'name')
})

test('document copy restrictions block generated recipients while allowing a detached preview', () => {
  const source = fixture()
  source.permissionRules = [{ id: 'no-copy', scope: 'document', action: 'copy', effect: 'deny', userIds: ['editor'] }]
  assert.throws(() => prepareDocumentMailMergeRecord(source, data, { recordIndex: 0 }, context))
  assert.equal(prepareDocumentMailMergeRecord(source, data, { recordIndex: 0, keepFields: true }, context).updatedFields, 1)
})

test('an empty adjacent locked field does not become a parent of an empty merge field', () => {
  const source = fixture(); source.blocks[0].runs = [{ text: 'Dear !' }]
  setDocumentTextFields(source.blocks[0], [
    { id: 'locked', field: 'DOCVARIABLE', instruction: 'DOCVARIABLE x', locked: true, startOffset: 5, endOffset: 5,
      metadata: { source: { parentFieldId: null, beginSequence: 0 } } },
    { id: 'name', field: 'MERGEFIELD', instruction: 'MERGEFIELD Name', startOffset: 5, endOffset: 5,
      metadata: { source: { parentFieldId: null, beginSequence: 1 } } },
  ])
  const result = prepareDocumentMailMergeRecord(source, data, { recordIndex: 0 }, context)
  assert.equal(result.updatedFields, 1); assert.equal(runText(result.model.blocks[0].runs), 'Dear Alice!')
})

test('updating a merge parent replaces old nested result definitions as one detached result', () => {
  const source = fixture('IF "1" = "1" "new" "old"')
  const parent = documentTextFields(source.blocks[0])[0]
  setDocumentTextFields(source.blocks[0], [
    { ...parent, metadata: { source: { parentFieldId: null } } },
    { id: 'nested', field: 'MERGEFIELD', instruction: 'MERGEFIELD MissingOldCache', startOffset: 6, endOffset: 9,
      metadata: { source: { parentFieldId: 'name' } } },
  ])
  const before = JSON.stringify(source), output = prepareDocumentMailMergeRecord(source, data, { recordIndex: 0, keepFields: true }, context)
  assert.equal(runText(output.model.blocks[0].runs), 'Dear new!')
  assert.deepEqual(documentTextFields(output.model.blocks[0]).map(field => field.id), ['name'])
  assert.equal(JSON.stringify(source), before)
  const fields = documentTextFields(source.blocks[0]); fields[1].locked = true; setDocumentTextFields(source.blocks[0], fields)
  const locked = prepareDocumentMailMergeRecord(source, data, { recordIndex: 0 }, context)
  assert.equal(locked.updatedFields, 0); assert.equal(documentTextFields(locked.model.blocks[0]).length, 2)
})
test('generation preserves requested recipient order and aborts before returning a partial result', async () => {
  const source = fixture('MERGESEQ'), progress = []
  const output = await generateDocumentMailMerge(source, data, { recordIndices: [2, 0], onProgress: (...value) => progress.push(value) }, context)
  assert.deepEqual(output.map(item => item.recordIndex), [2, 0]); assert.deepEqual(progress, [[1, 2], [2, 2]])
  assert.equal(runText(output[1].model.blocks[0].runs), 'Dear 2!')
  const controller = new AbortController()
  await assert.rejects(generateDocumentMailMerge(source, data, { signal: controller.signal, onProgress: () => controller.abort() }, context), error => error.name === 'AbortError')
  await assert.rejects(generateDocumentMailMerge(source, data, { maxOutputBytes: 1 }, context))
  await assert.rejects(generateDocumentMailMerge(source, data, { recordIndices: [1, 1] }, context))
})

test('a saved Word recipient exclusion removes the matching whole record after the two native inputs are read', async () => {
  const connection = { source: 'https://example.test/data.csv', headerSource: 'https://example.test/header.csv',
    recipientSelection: { hashes: new Map([[1_124_178, false]]) } }
  const header = { version: 1, fields: ['One', 'Empty', 'Two'], records: [] }
  const data = { ...header, records: [['BC', '', 'D'], ['AB', '', 'C'], ['AA', '', 'A']] }
  const read = async source => source === connection.headerSource ? header : data
  const filtered = await readDocumentMailMergeConnectionData(connection, {}, () => {}, read)
  assert.deepEqual(filtered.records, [data.records[0], data.records[2]])
  assert.equal(data.records.length, 3)
  await assert.rejects(readDocumentMailMergeConnectionData({ ...connection,
    recipientSelection: { hashes: new Map([[42, false]]) } }, {}, () => {}, read), /不匹配/)
})
