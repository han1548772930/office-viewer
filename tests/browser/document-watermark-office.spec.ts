import { expect, test, type Page } from '@playwright/test'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { inflateRawSync } from 'node:zlib'
import { fileURLToPath } from 'node:url'
import { join } from 'node:path'
import type { DocumentWatermarkPageAnchorPlan } from '../../packages/office-studio/src/features/document/watermark/document-watermark-page-anchors'
import type { WasmTaskMetrics } from '../../packages/office-studio/src/platform/wasm/task-protocol'

type StoryBlockSummary = { type: string; text: string; children: StoryBlockSummary[][] }
type NoteSummary = { id: string; text: string; blocks: StoryBlockSummary[];
  references: Array<{ blockPath: number[]; textOffset: number; ordinal: number }> }
type NoteKind = 'footnote' | 'endnote'
type DefaultWordDecorations = Record<NoteKind, Array<'separator' | 'continuationSeparator'>>
type Summary = {
  text: string[]; tables: unknown[]; controls: Array<{ id: string; type: string; alias?: string; tag?: string;
    dataBinding?: { xpath?: string; storeItemID?: string } }>
  notes: Record<NoteKind, NoteSummary[]>
  decorations: Record<NoteKind, Record<'separator' | 'continuationSeparator' | 'continuationNotice', StoryBlockSummary[]>>
  watermark?: unknown
}
type ExportResult = {
  id: string; bytes: number[]; baselineBytes: number[]; unchanged: boolean
  source: Summary; first: Summary; after: Summary; plan: DocumentWatermarkPageAnchorPlan
  pages: Array<{ index: number; sectionId: string; pageNumber: number; isParityBlank: boolean }>; coveredPages: number[]
  warnings: unknown[][]; diagnostics: Array<Array<{ code: string; severity: string; message: string }>>
  metrics: Record<'baseline' | 'write' | 'again' | 'firstParse' | 'afterParse', WasmTaskMetrics>
}
type ReopenResult = { summary: Summary; diagnostics: unknown[]; metrics: WasmTaskMetrics; pages: unknown[] }
type FixtureWindow = { documentWatermarkOffice: {
  lastExport?: Partial<ExportResult>
  exportCase(id: string): Promise<ExportResult>; reopen(bytes: number[], id: string): Promise<ReopenResult>
} }

const caseIds = ['text-subset', 'image-subset', 'user-subset', 'middle-empty', 'trailing-empty',
  'odd-parity-blank', 'logical-reset', 'exact-tall-table', 'atleast-tall-table', 'bound-repeated-header',
  'empty-column-minimum', 'footnote-break', 'endnote-break', 'footnote-separator', 'endnote-notice']
const wordReportPath = process.env.OFFICE_DOCS_WORD_REPORT
const fixturePath = process.env.OFFICE_DOCS_BASE_URL
  ? '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/document-watermark-office.html', import.meta.url)).replaceAll('\\', '/')
  : '/packages/office-studio/tests/fixtures/document-watermark-office.html'

async function fixture(page: Page): Promise<void> {
  await page.goto(fixturePath)
  await page.waitForFunction(() => 'documentWatermarkOffice' in window)
}
function expectNoteGraph(actual: Summary, expected: Summary, defaults?: DefaultWordDecorations): void {
  for (const kind of ['footnote', 'endnote'] as const) {
    expect(actual.notes[kind]).toHaveLength(expected.notes[kind].length)
    expect(new Set(actual.notes[kind].map(note => note.id)).size).toBe(actual.notes[kind].length)
    const matched = new Set<string>()
    for (const source of expected.notes[kind]) {
      // Native Office note IDs may be renumbered. The author reference path
      // identifies the same record and must still resolve to its actual ID.
      const targets = actual.notes[kind].filter(note => JSON.stringify(note.references) === JSON.stringify(source.references))
      expect(targets).toHaveLength(1)
      const target = targets[0]!
      expect(matched.has(target.id)).toBe(false); matched.add(target.id)
      expect(target.text).toBe(source.text)
      expect(target.blocks).toEqual(source.blocks)
    }
    const decorations = { ...actual.decorations[kind] }
    for (const decoration of defaults?.[kind] ?? []) {
      if (expected.decorations[kind][decoration].length === 0) {
        expect(decorations[decoration]).toEqual([{ type: 'paragraph', text: '', children: [] }])
        decorations[decoration] = []
      }
    }
    expect(decorations).toEqual(expected.decorations[kind])
  }
}
function zipParts(bytes: Buffer): Map<string, string> {
  const minimum = Math.max(0, bytes.length - 65_557)
  let end = bytes.length - 22
  while (end >= minimum && bytes.readUInt32LE(end) !== 0x06054b50) end--
  if (end < minimum) throw new Error('DOCX has no ZIP central directory')
  let cursor = bytes.readUInt32LE(end + 16)
  const count = bytes.readUInt16LE(end + 10), parts = new Map<string, string>()
  for (let index = 0; index < count; index++) {
    if (bytes.readUInt32LE(cursor) !== 0x02014b50) throw new Error('Invalid DOCX ZIP directory')
    const method = bytes.readUInt16LE(cursor + 10), size = bytes.readUInt32LE(cursor + 20)
    const nameLength = bytes.readUInt16LE(cursor + 28), extraLength = bytes.readUInt16LE(cursor + 30)
    const commentLength = bytes.readUInt16LE(cursor + 32)
    const name = bytes.subarray(cursor + 46, cursor + 46 + nameLength).toString('utf8')
    if (name.endsWith('.xml') && (name.startsWith('word/') || name === 'customXml/officeDocumentWatermark.xml')) {
      const local = bytes.readUInt32LE(cursor + 42)
      if (bytes.readUInt32LE(local) !== 0x04034b50) throw new Error('Invalid DOCX ZIP local header')
      const offset = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28)
      const compressed = bytes.subarray(offset, offset + size)
      if (method !== 0 && method !== 8) throw new Error(`Unsupported DOCX ZIP method ${method}`)
      parts.set(name, (method === 8 ? inflateRawSync(compressed) : compressed).toString('utf8'))
    }
    cursor += 46 + nameLength + extraLength + commentLength
  }
  return parts
}

if (!wordReportPath) for (const id of caseIds) test(`${id}: production layout and two native DOCX roundtrips`, async ({ page }, info) => {
  await fixture(page)
  let exportFailure: string | undefined
  const value = await page.evaluate(id => (window as unknown as FixtureWindow).documentWatermarkOffice.exportCase(id), id)
    .catch(async error => {
      exportFailure = String(error)
      const partial = await page.evaluate(() => (window as unknown as FixtureWindow).documentWatermarkOffice.lastExport)
      if (!partial) throw error
      return partial as ExportResult
    })
  const bytes = Buffer.from(value.bytes), baseline = Buffer.from(value.baselineBytes), parts = zipParts(bytes)
  const native = await page.evaluate(xmls => {
    const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const bookmarks: Array<{ name: string; part: string }> = [], controlIds: string[] = []
    const references: Array<{ name: string; cache: string }> = [], lockedPictures: boolean[] = []
    for (const [part, xml] of xmls) {
      if (!part.startsWith('word/')) continue
      const root = new DOMParser().parseFromString(xml, 'application/xml')
      if (root.getElementsByTagName('parsererror').length) throw new Error(`Invalid native XML: ${part}`)
      const nodes = [...root.getElementsByTagName('*')].filter(node => node.namespaceURI === w)
      const stack: Array<{ instruction: string; locked: boolean }> = []
      for (const node of nodes) {
        if (node.localName === 'bookmarkStart') {
          const name = node.getAttributeNS(w, 'name') ?? ''
          if (name.startsWith('_OfficeWatermarkPage_')) bookmarks.push({ name, part })
        }
        if (node.localName === 'sdtPr') {
          const nativeId = [...node.children].find(child => child.namespaceURI === w && child.localName === 'id')?.getAttributeNS(w, 'val')
          if (nativeId) controlIds.push(nativeId)
        }
        if (node.localName === 'fldSimple') {
          const instruction = node.getAttributeNS(w, 'instr')?.trim() ?? ''
          const name = /^REF\s+(\S+)/u.exec(instruction)?.[1]
          if (name) references.push({ name, cache: [...node.getElementsByTagNameNS(w, 't')].map(text => text.textContent ?? '').join('') })
        }
        if (node.localName === 'fldChar') {
          const type = node.getAttributeNS(w, 'fldCharType')
          if (type === 'begin') stack.push({ instruction: '', locked: ['1', 'true', 'on'].includes(node.getAttributeNS(w, 'fldLock') ?? '') })
          else if (type === 'end') {
            const field = stack.pop()
            if (field?.instruction.trimStart().startsWith('INCLUDEPICTURE')) lockedPictures.push(field.locked)
          }
        } else if (node.localName === 'instrText' && stack.length) stack.at(-1)!.instruction += node.textContent ?? ''
      }
      if (stack.length) throw new Error(`Unbalanced native field events: ${part}`)
    }
    return { bookmarks, controlIds: controlIds.sort(), references, lockedPictures }
  }, [...parts])
  const conditional = value.plan.anchors.filter(anchor => anchor.carrier === 'headerPageField')
  expect(native.bookmarks).toHaveLength(conditional.length)
  const expectedBookmarks = native.bookmarks.map((bookmark, index) => {
    const anchor = conditional[index]!
    return { ...bookmark, physicalPage: (anchor.noteReferenceSource?.sourcePageIndex ?? anchor.noteDecorationSource?.sourcePageIndex ?? anchor.pageIndex) + 1,
      logicalPage: anchor.noteReferenceSource?.sourcePageNumber ?? anchor.noteDecorationSource?.sourcePageNumber ?? anchor.pageNumber }
  })
  const sourceXml = parts.get('customXml/officeDocumentWatermark.xml')
  expect(sourceXml).toBeDefined()
  const base64 = /<documentWatermarks\b[^>]*>([^<]*)<\/documentWatermarks>/u.exec(sourceXml!)?.[1]
  expect(base64).toBeDefined()
  const nativeSource = JSON.parse(Buffer.from(base64!, 'base64').toString('utf8')) as {
    author: unknown; projections: unknown[]; unprojectedRules?: string[]; pageFlows?: unknown[]
  }
  const { bytes: _bytes, baselineBytes: _baseline, ...result } = value
  const contract = { ...result, exportFailure, fileName: `exported-${id}.docx`, baselineFileName: `baseline-${id}.docx`,
    sha256: createHash('sha256').update(bytes).digest('hex'), baselineSha256: createHash('sha256').update(baseline).digest('hex'),
    expectedBookmarks, nativeControlIds: native.controlIds, referenceFields: native.references,
    nativeProjections: nativeSource.projections.length, nativePageFlows: nativeSource.pageFlows?.length ?? 0 }
  await mkdir(info.outputDir, { recursive: true })
  await writeFile(info.outputPath(contract.fileName), bytes)
  await writeFile(info.outputPath(contract.baselineFileName), baseline)
  await writeFile(info.outputPath('contract.json'), JSON.stringify(contract, null, 2), 'utf8')
  const artifactDir = fileURLToPath(new URL(`../../test-results/document-watermark-office/artifacts/${id}/`, import.meta.url))
  await mkdir(artifactDir, { recursive: true })
  await writeFile(join(artifactDir, contract.fileName), bytes)
  await writeFile(join(artifactDir, contract.baselineFileName), baseline)
  await writeFile(join(artifactDir, 'contract.json'), JSON.stringify(contract, null, 2), 'utf8')
  await info.attach('production-contract', { path: info.outputPath('contract.json'), contentType: 'application/json' })

  if (exportFailure) throw new Error(exportFailure)

  expect(value.unchanged).toBe(true)
  expect(value.plan.unprojectedPages).toEqual([])
  const projected = new Set([...value.plan.anchors.map(anchor => anchor.pageIndex + 1),
    ...(value.plan.headerScopes ?? []).flatMap(scope => scope.pageIndices.map(index => index + 1)),
    ...(value.plan.blankPages ?? []).map(page => page.pageIndex + 1)])
  expect([...projected].sort((a, b) => a - b)).toEqual(value.coveredPages)
  expect(value.pages.length).toBeGreaterThanOrEqual(Math.max(...value.coveredPages))
  if (['text-subset', 'image-subset', 'user-subset', 'middle-empty', 'trailing-empty', 'odd-parity-blank', 'logical-reset'].includes(id)) {
    expect(value.pages).toHaveLength(3)
  }
  if (id === 'odd-parity-blank') expect(value.pages.map(page => page.isParityBlank)).toEqual([false, true, false])
  if (id === 'logical-reset') expect(value.pages.map(page => page.pageNumber)).toEqual([1, 11, 12])
  expect(value.first.watermark).toEqual(nativeSource.author)
  expect(value.after.watermark).toEqual(value.first.watermark)
  expect(value.first.text).toEqual(value.source.text)
  expect(value.after.text).toEqual(value.first.text)
  expect(value.first.tables).toEqual(value.source.tables)
  expect(value.after.tables).toEqual(value.first.tables)
  expect(value.first.controls).toEqual(value.source.controls)
  expect(value.after.controls).toEqual(value.first.controls)
  expectNoteGraph(value.first, value.source)
  expect(value.after.notes).toEqual(value.first.notes)
  expectNoteGraph(value.after, value.first)
  expect(value.warnings).toEqual([[], [], []])
  expect(value.diagnostics.flat().filter(item => item.severity === 'error' || item.code === 'DOCX_WATERMARK_NATIVE_CHANGED'
    || item.message.startsWith('DOCX_WATERMARK_NATIVE_CHANGED:'))).toEqual([])
  expect(nativeSource.projections.length).toBeGreaterThan(0)
  expect(nativeSource.unprojectedRules ?? []).toEqual([])
  expect(new Set(native.controlIds).size).toBe(native.controlIds.length)
  expect(native.lockedPictures.every(locked => locked)).toBe(true)
  for (const name of ['write', 'again'] as const) expect(value.metrics[name].boundary.outputCopies).toBe(1)
  for (const name of ['firstParse', 'afterParse'] as const) expect(value.metrics[name].transport.inputTransfers).toBe(1)
})

async function wordDefaultDecorations(page: Page, parts: Map<string, string>): Promise<DefaultWordDecorations> {
  return page.evaluate((noteParts) => {
    const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const result: DefaultWordDecorations = { footnote: [], endnote: [] }
    const parser = new DOMParser()
    for (const [kind, xml] of noteParts) {
      if (!xml) continue
      const native = parser.parseFromString(xml, 'application/xml')
      for (const note of native.getElementsByTagNameNS(ns, kind)) {
        const type = note.getAttributeNS(ns, 'type')
        if (type !== 'separator' && type !== 'continuationSeparator') continue
        const paragraph = note.firstElementChild
        const properties = paragraph?.firstElementChild
        const spacing = properties?.firstElementChild
        const run = paragraph?.lastElementChild
        const marker = run?.firstElementChild
        // Word SaveAs2 supplies these standard separator rules in empty stories.
        if (note.children.length === 1 && paragraph?.localName === 'p' && paragraph.children.length === 2
          && properties?.localName === 'pPr' && properties.children.length === 1
          && spacing?.localName === 'spacing' && spacing.attributes.length === 2
          && spacing.getAttributeNS(ns, 'line') === '240' && spacing.getAttributeNS(ns, 'lineRule') === 'auto'
          && run?.localName === 'r' && run.children.length === 1 && marker?.namespaceURI === ns
          && marker.localName === type && marker.attributes.length === 0 && marker.children.length === 0
          && !note.textContent?.trim()) result[kind].push(type)
      }
    }
    return result
  }, (['footnote', 'endnote'] as const).map(kind => [kind, parts.get(`word/${kind}s.xml`)] as const))
}

if (wordReportPath) {
  const report = JSON.parse(await readFile(wordReportPath, 'utf8')) as { cases: Array<{ id: string; status: string;
    contractPath: string; roundtripPath?: string; pageCount?: number }> }
  for (const row of report.cases) test(`${row.id}: production parser reopens Word Fields.Update and SaveAs2 output`, async ({ page }, info) => {
    expect(row.roundtripPath, `Word matrix case status: ${row.status}`).toBeDefined()
    const contract = JSON.parse(await readFile(row.contractPath, 'utf8')) as { source: Summary }
    const bytes = await readFile(row.roundtripPath!)
    await fixture(page)
    const result = await page.evaluate(({ bytes, id }) => (window as unknown as FixtureWindow).documentWatermarkOffice.reopen(bytes, id),
      { bytes: [...bytes], id: `${row.id}-word-reopen` })
    await mkdir(info.outputDir, { recursive: true })
    await writeFile(info.outputPath('word-reopen.json'), JSON.stringify(result, null, 2), 'utf8')
    expect(result.summary.watermark).toEqual(contract.source.watermark)
    expect(result.diagnostics.filter(value => {
      const diagnostic = value as { message?: string }
      return /DOCX_WATERMARK_(?:PAGE_FLOW_NATIVE_CHANGED|NATIVE_CHANGED|PROJECTION_CHANGED|PACKAGE_NOT_EQUIVALENT)/u.test(diagnostic.message ?? '')
    })).toEqual([])
    for (const text of contract.source.text) expect(result.summary.text.some(value => value.includes(text))).toBe(true)
    // The COM matrix verifies native w:id. Word can remove the editor's private ID attribute.
    const controlSemantics = (controls: Summary['controls']) => controls.map(({ id: _id, ...control }) => control)
      .sort((a, b) => (a.tag ?? '').localeCompare(b.tag ?? ''))
    expect(new Set(result.summary.controls.map(control => control.id)).size).toBe(result.summary.controls.length)
    expect(controlSemantics(result.summary.controls)).toEqual(controlSemantics(contract.source.controls))
    expectNoteGraph(result.summary, contract.source, await wordDefaultDecorations(page, zipParts(bytes)))
    expect(result.pages).toHaveLength(row.pageCount!)
    expect(result.metrics.transport.inputTransfers).toBe(1)
  })
}
