import assert from 'node:assert/strict'
import { afterAll, beforeAll, test, vi } from 'vitest'
import { MailMergeRustTestWorker } from './helpers/document-mail-merge-rust.js'
import { parseDocumentMailMergeQuery, applyDocumentMailMergeQuery } from '../src/features/document/services/document-mail-merge-query.ts'
import { readDocumentMailMergeConnectionData } from '../src/features/document/services/document-mail-merge-connection.ts'

// Deferred: SQL file selection, production XML import and native DOCX reopening
// are separate integration/browser contracts, not implied by these drafts.
const data = { version: 1, fields: ['Name', 'Active', 'Amount', 'Region'], records: [
  ['Alice', 1, 12, 'East'], ['Bob', 0, 20, 'West'], ['Cara', 1, 12, 'East'], ['Dana', 1, null, null], ['Eve', 1, 7, 'West'],
] }
const apply = source => applyDocumentMailMergeQuery(data, parseDocumentMailMergeQuery(source), () => {})
beforeAll(() => vi.stubGlobal('Worker', MailMergeRustTestWorker))
afterAll(() => vi.unstubAllGlobals())

test('native file query evaluates precedence, nulls, stable ordering and quoted identifiers', async () => {
  const source = 'SELECT * FROM [Sheet 1$] WHERE Active=1 AND (Region IN (\'East\',\'North\') OR Amount BETWEEN 5 AND 10) ORDER BY Amount DESC, Name ASC'
  const query = parseDocumentMailMergeQuery(source)
  assert.equal(query.table, 'Sheet 1$')
  assert.deepEqual((await apply(source)).records, [data.records[0], data.records[2], data.records[4]])
  assert.deepEqual((await apply('SELECT * FROM source WHERE Amount IS NULL OR Region IS NULL')).records, [data.records[3]])
  assert.deepEqual((await apply('SELECT * FROM source WHERE NOT (Amount = 12) ORDER BY Amount DESC')).records, [data.records[1], data.records[4]])
  assert.deepEqual((await apply('SELECT * FROM source WHERE Amount NOT IN (12,NULL)')).records, [], 'unknown SQL comparison does not become true under NOT')
  assert.deepEqual((await apply('SELECT * FROM source WHERE Active=1 ORDER BY Amount DESC')).records,
    [data.records[0], data.records[2], data.records[4], data.records[3]], 'ties retain source order and descending nulls sort last')
})

test('query LIKE uses SQL wildcards and data cannot introduce executable syntax', async () => {
  assert.deepEqual((await apply("SELECT * FROM source WHERE Name LIKE 'a%' OR Name LIKE 'C_ra'")).records, [data.records[0], data.records[2]])
  const adversarial = { version: 1, fields: ['Name'], records: [["O'Brien"], ['%abc'], ['DROP TABLE source']] }
  const quoted = await applyDocumentMailMergeQuery(adversarial, parseDocumentMailMergeQuery("SELECT * FROM source WHERE Name='O''Brien'"), () => {})
  assert.deepEqual(quoted.records, [adversarial.records[0]])
  const wildcard = await applyDocumentMailMergeQuery(adversarial, parseDocumentMailMergeQuery("SELECT * FROM source WHERE Name LIKE '%b%'"), () => {})
  assert.deepEqual(wildcard.records, [adversarial.records[0], adversarial.records[1], adversarial.records[2]])
  for (const query of ['SELECT * FROM source; DELETE FROM source', 'SELECT Name FROM source', 'SELECT * FROM a JOIN b ON a.id=b.id', "SELECT * FROM source WHERE Name='open"]) {
    assert.throws(() => parseDocumentMailMergeQuery(query))
  }
  await assert.rejects(apply('SELECT * FROM source WHERE Missing=1'), /列不存在/)
})

test('explicit native import applies query before publishing the bounded recipient set and honors cancellation', async () => {
  const original = structuredClone(data), query = parseDocumentMailMergeQuery('SELECT * FROM source WHERE Active=1 ORDER BY Name DESC')
  const selected = await readDocumentMailMergeConnectionData({ source: 'https://example.test/recipients.csv', query }, {}, () => {}, async () => data)
  assert.deepEqual(selected.records, [data.records[4], data.records[3], data.records[2], data.records[0]])
  assert.deepEqual(data, original)
  let calls = 0
  const large = { version: 1, fields: data.fields, records: Array.from({ length: 1024 }, (_, index) => ['Name', 1, index, 'East']) }
  await assert.rejects(applyDocumentMailMergeQuery(large, parseDocumentMailMergeQuery('SELECT * FROM source ORDER BY Amount DESC'), () => {
    if (++calls > 2) throw new Error('cancelled')
  }), /cancelled/)
  assert.equal(large.records[0][2], 0, 'failed work leaves the original row ordering untouched')
})

test('Rust query preserves locale accents, typed coercion, scalar LIKE and multiple ordering keys', async () => {
  const source = { version: 1, fields: ['Name', 'Value'], records: [
    ['alice', '10'], ['ALICE', '2'], ['álice', 2], ['a😀z', true], ['a👩‍💻z', ''], ['z', null],
  ] }
  const run = async sql => (await applyDocumentMailMergeQuery(source, parseDocumentMailMergeQuery(sql), () => {})).records
  assert.deepEqual(await run("SELECT * FROM source WHERE Name='Alice'"), source.records.slice(0, 2), 'accent collation ignores case but preserves accents')
  assert.deepEqual(await run("SELECT * FROM source WHERE Value < '2'"), [source.records[0], source.records[3], source.records[4]])
  assert.deepEqual(await run('SELECT * FROM source WHERE Value < 2'), [source.records[3], source.records[4]])
  assert.deepEqual(await run("SELECT * FROM source WHERE Name LIKE 'a_z'"), [source.records[3]], 'underscore consumes one Unicode scalar')
  assert.deepEqual(await run("SELECT * FROM source WHERE Name='Alice' ORDER BY Name DESC, Value DESC"), [source.records[1], source.records[0]])
})
