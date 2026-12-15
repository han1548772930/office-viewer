import { describe, expect, it } from 'vitest'
import { runNativePdf } from '../src/features/pdf/pdf-native-client.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

const object = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1],
  body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'First' }, { id: 'last', text: 'Last' }] } }), id: 'object', basisRotation: 0 as const }
const metrics = { elapsedMs: 1, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 1 },
  transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }

function workerHarness() {
  let deliver!: (context: WasmTaskControl) => void
  const sent = new Promise<WasmTaskControl>(resolve => { deliver = resolve })
  const worker = {
    onmessage: null as ((event: MessageEvent) => void) | null,
    onerror: null, onmessageerror: null, terminated: 0,
    postMessage(data: { context: WasmTaskControl }) { deliver(data.context) },
    terminate() { this.terminated++ },
  }
  return { worker, sent, create: () => worker as unknown as Worker,
    replyInspection: (context: WasmTaskControl, inspection: Record<string, unknown>) => worker.onmessage?.({ data: { context, ...inspection, metrics } } as MessageEvent),
    replyReplacement: (context: WasmTaskControl, replacements: unknown) => worker.onmessage?.({ data: { context, replacements, metrics } } as MessageEvent),
    reply: (context: WasmTaskControl, records: unknown) => worker.onmessage?.({ data: { context, records, metrics } } as MessageEvent) }
}

describe('PDF content layout Worker boundary', () => {
  it('returns auto-fit metrics and validates native records through the existing layout boundary', async () => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentAutoFitLayout', source: null,
      input: { object: { ...object, autoFit: 'resizeShape' }, width: 200, height: 54, autoFit: { maximumHeight: 300, zoom: 1 } } }, {})
    const records = [{ id: 'first', bounds: [0, 0, 1, .5] }], autoFit = { requiredHeight: 120, appliedHeight: 120, overflow: false }
    h.replyInspection(await h.sent, { records, autoFit })
    expect(await result).toEqual({ records, ...autoFit })
    expect(h.worker.terminated).toBe(1)
  })
  it.each([
    { minimum: 180, requiredHeight: 100, appliedHeight: 180, zoom: 1, overflow: false },
    { minimum: 0, requiredHeight: 300.3, appliedHeight: 300, zoom: 1, overflow: false },
    { minimum: 0, requiredHeight: 300.3, appliedHeight: 300, zoom: 4, overflow: true },
  ])('retains the authored minimum and zoom-dependent page-bottom feedback %j', async value => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentAutoFitLayout', source: null,
      input: { object: { ...object, autoFit: 'resizeShape', autoFitMinHeight: value.minimum }, width: 200, height: 54,
        autoFit: { maximumHeight: 300, zoom: value.zoom } } }, {})
    const records = [{ id: 'first', bounds: [0, 0, 1, .5] }]
    const autoFit = { requiredHeight: value.requiredHeight, appliedHeight: value.appliedHeight, overflow: value.overflow }
    h.replyInspection(await h.sent, { records, autoFit })
    expect(await result).toEqual({ records, ...autoFit })
    expect(h.worker.terminated).toBe(1)
  })
  it.each([undefined, null, {}, { requiredHeight: NaN, appliedHeight: 100, overflow: false },
    { requiredHeight: 100, appliedHeight: 0, overflow: false }, { requiredHeight: 100, appliedHeight: 301, overflow: false },
    { requiredHeight: 100, appliedHeight: Infinity, overflow: false }, { requiredHeight: 100, appliedHeight: 100, overflow: 'false' },
    { requiredHeight: 100, appliedHeight: 90, overflow: false }, { requiredHeight: 100, appliedHeight: 100, overflow: true },
    { requiredHeight: 350, appliedHeight: 300, overflow: false },
  ])('rejects old modules or invalid auto-fit metrics %j', async autoFit => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentAutoFitLayout', source: null,
      input: { object: { ...object, autoFit: 'resizeShape' }, width: 200, height: 54, autoFit: { maximumHeight: 300, zoom: 1 } } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.replyInspection(await h.sent, { records: [{ id: 'first', bounds: [0, 0, 1, .5] }], autoFit })
    await rejected
    expect(h.worker.terminated).toBe(1)
  })
  it('refuses an auto-fit result whose native record belongs to another story', async () => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentAutoFitLayout', source: null,
      input: { object: { ...object, autoFit: 'resizeShape' }, width: 200, height: 54, autoFit: { maximumHeight: 300, zoom: 1 } } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.replyInspection(await h.sent, { records: [{ id: 'another', bounds: [0, 0, 1, .5] }],
      autoFit: { requiredHeight: 120, appliedHeight: 120, overflow: false } })
    await rejected
  })
  const fragment = { start: 0, end: 5, text: 'First', bounds: [0, 0, .6, .2], fontName: 'Courier', fontSize: 12,
    bold: true, italic: false, underline: true, strikeout: false, textColor: [1, 0, 0] }
  const glyph = { start: 0, end: 1, line: 0, displayText: 'F', origin: [0, .15], bounds: [0, 0, .1, .2],
    leading: [0, 0, 0, .2], trailing: [.1, 0, .1, .2] }
  const textMarker = { kind: 'text', text: '1.', origin: [.05, .15], fontName: 'Courier', fontSize: 12,
    bold: false, italic: false, color: [0, 0, 1] }
  const polygonMarker = { kind: 'polygon', points: [[.02, .05], [.04, .07], [.02, .09]],
    closed: true, fill: [0, 0, 1], stroke: null, lineWidth: 1 }
  it('retains native list markers separately from editable UTF16 text and includes their editor slot', async () => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const records = [{ id: 'first', bounds: [.1, 0, 1, .5], editorBounds: [0, 0, 1, .5], markers: [textMarker, polygonMarker],
      textRuns: [{ ...fragment, bounds: [.1, 0, .6, .2], baseline: 'superscript', textBackgroundColor: [1, 1, 0] }] }]
    h.reply(await h.sent, records)
    expect(await result).toEqual(records)
    expect(h.worker.terminated).toBe(1)
    expect(h.worker.onmessage).toBeNull()
  })
  it.each([
    { editorBounds: [.2, 0, 1, .5] }, { editorBounds: [0, 0, Infinity, .5] },
    { markers: [{ ...textMarker, text: '' }] }, { markers: [{ ...textMarker, text: 'x'.repeat(8193) }] },
    { markers: [{ ...textMarker, origin: [NaN, 0] }] }, { markers: [{ ...textMarker, fontName: '字'.repeat(342) }] },
    { markers: [{ ...textMarker, fontSize: 0 }] }, { markers: [{ ...textMarker, bold: 'false' }] },
    { markers: [{ ...textMarker, horizontalScale: Infinity }] }, { markers: [{ ...textMarker, horizontalScale: '125' }] },
    { markers: [{ ...polygonMarker, points: [[0, 0]] }] }, { markers: [{ ...polygonMarker, points: Array(65).fill([0, 0]) }] },
    { markers: [{ ...polygonMarker, points: [[0, 0], [Infinity, 1]] }] }, { markers: [{ ...polygonMarker, fill: null }] },
    { markers: [{ ...polygonMarker, fill: [1, -1, 0] }] }, { markers: [{ ...polygonMarker, lineWidth: 0 }] },
    { markers: [{ kind: 'unknown' }] }, { markers: Array(129).fill(textMarker) },
  ])('rejects invalid marker geometry, styles and oversized record arrays %j', async patch => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, [{ id: 'first', bounds: [.1, 0, 1, .5], ...patch }])
    await rejected
    expect(h.worker.terminated).toBe(1)
    expect(h.worker.onmessage).toBeNull()
  })
  it('does not coerce an object into a baseline enum at the Worker boundary', async () => {
    let coerced = 0
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [{ ...fragment,
      baseline: { toString() { coerced++; return 'normal' } } }] }])
    await rejected
    expect(coerced).toBe(0)
    expect(h.worker.terminated).toBe(1)
  })
  it('enforces the logical layout byte budget across many individually valid fragments', async () => {
    const text = 'x'.repeat(16_384), input = { ...object, body: { kind: 'paragraph' as const, blocks: [{ id: 'first', text }] } }
    const textRuns = Array.from({ length: text.length }, (_, start) => ({ ...fragment, start, end: start + 1, text: 'x', fontName: 'A'.repeat(1024) }))
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object: input, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], textRuns }])
    await rejected
    expect(h.worker.terminated).toBe(1)
  })
  it('preserves clipped glyphs, RTL visual order and unclipped native caret segments', async () => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const records = [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [{ ...fragment, glyphs: [
      { ...glyph, start: 2, end: 3, displayText: 'r', origin: [-2, 3], leading: [.5, -2, .5, 3] },
      { ...glyph, start: 1, end: 2, displayText: 'i', trailing: [2, .2, -1, .2] },
    ] }], textCarets: [{ offset: 5, line: 1, bounds: [0, .3, 0, .5] }] }]
    h.reply(await h.sent, records)
    expect(await result).toEqual(records)
  })
  it.each([
    { start: -1 }, { end: 2, displayText: 'Fi' }, { end: 6 }, { displayText: 'Other' }, { line: 65_537 },
    { origin: [NaN, 0] }, { bounds: [0, 0, 0, .2] }, { bounds: [0, 0, .1, .6] },
    { leading: [0, 0, .1, .2] }, { trailing: [0, 0, 0, 0] },
  ])('rejects invalid glyph geometry or source mapping %j', async patch => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [{ ...fragment, glyphs: [{ ...glyph, ...patch }] }] }])
    await rejected
    expect(h.worker.terminated).toBe(1)
  })
  it('accepts scalar surrogate pairs and tabs while refusing a cut surrogate or overlapping glyph', async () => {
    const input = { ...object, body: { kind: 'paragraph' as const, blocks: [{ id: 'first', text: '😀\t' }] } }
    const valid = [{ ...glyph, start: 0, end: 2, displayText: '😀' }, { ...glyph, start: 2, end: 3, displayText: '    ' }]
    for (const glyphs of [valid, [{ ...valid[0], end: 1, displayText: '\ud83d' }], [valid[0], valid[0]]]) {
      const h = workerHarness()
      const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object: input, width: 200, height: 80 } }, {})
      const records = [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [{ ...fragment, end: 3, text: '😀\t', glyphs }] }]
      const checked = glyphs === valid ? expect(result).resolves.toEqual(records) : expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
      h.reply(await h.sent, records)
      await checked
    }
  })
  it.each([
    { offset: -1 }, { offset: 6 }, { line: -.5 }, { line: 65_537 }, { bounds: [0, 0, Infinity, 0] }, { bounds: [0, 0, .1, .1] },
  ])('rejects malformed empty-line caret %j', async patch => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], textCarets: [{ offset: 0, line: 0, bounds: [0, 0, 0, .2], ...patch }] }])
    await rejected
  })
  it('bounds glyph and caret result arrays before iterating them', async () => {
    for (const record of [
      { textRuns: [{ ...fragment, glyphs: Array(65_537).fill(glyph) }] },
      { textCarets: Array(65_538).fill({ offset: 0, line: 0, bounds: [0, 0, 0, .2] }) },
    ]) {
      const h = workerHarness()
      const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
      const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
      h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], ...record }])
      await rejected
    }
  })
  it('preserves styled native fragments in visual order while allowing clipped text gaps', async () => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const records = [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [
      { ...fragment, start: 3, end: 5, text: 'st', italic: true }, { ...fragment, end: 2, text: 'Fi' },
    ] }]
    h.reply(await h.sent, records)
    expect(await result).toEqual(records)
    expect(h.worker.terminated).toBe(1)
  })
  it.each([
    { start: -1 }, { start: .5 }, { end: 6 }, { end: 0 }, { text: 'Other' }, { bounds: [0, 0, 1, .8] },
    { fontName: '' }, { fontName: ' \t\n ' }, { fontName: 'A'.repeat(1025) }, { fontName: '字'.repeat(342) },
    { fontSize: Infinity }, { fontSize: 0 }, { bold: 'true' }, { textColor: [1, -1, 0] },
    { horizontalScale: NaN }, { horizontalScale: '100' }, { horizontalScale: null }, { charSpacing: Infinity }, { charSpacing: {} },
    { baseline: 'upper' }, { baseline: null }, { textBackgroundColor: [1, 2, 0] }, { textBackgroundColor: '#ffff00' },
  ])('rejects an invalid native text fragment %j', async patch => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [{ ...fragment, ...patch }] }])
    await rejected
    expect(h.worker.terminated).toBe(1)
  })
  it.each(['A'.repeat(1024), `${'字'.repeat(341)}A`])('accepts font names within the public UTF-8 byte limit', async fontName => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const records = [{ id: 'first', bounds: [0, 0, 1, .5], textRuns: [{ ...fragment, fontName }] }]
    h.reply(await h.sent, records)
    expect(await result).toEqual(records)
    expect(h.worker.terminated).toBe(1)
  })
  it('rejects overlapping fragments and a UTF-16 surrogate cut even when the claimed slice matches', async () => {
    for (const surrogate of [false, true]) {
      const h = workerHarness()
      const input = surrogate ? { ...object, body: { kind: 'paragraph' as const, blocks: [{ id: 'first', text: 'A😀B' }] } } : object
      const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object: input, width: 200, height: 80 } }, {})
      const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
      const textRuns = surrogate ? [{ ...fragment, start: 1, end: 2, text: '\ud83d' }]
        : [fragment, { ...fragment, start: 1, end: 3, text: 'ir' }]
      h.reply(await h.sent, [{ id: 'first', bounds: [0, 0, 1, .5], textRuns }])
      await rejected
      expect(h.worker.terminated).toBe(1)
    }
  })
  it('accepts bounded visible records without binary copies and releases its Worker', async () => {
    const h = workerHarness(), reported: unknown[] = []
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } },
      { onMetrics: value => reported.push(value) })
    const context = await h.sent
    expect(context).toMatchObject({ kind: 'layout', protocolVersion: 2, unitId: 'pdf', baseRevision: 4 })
    const records = [{ id: 'first', bounds: [0, 0, 1, .5], textBounds: [.1, .1, .9, .4], textColor: [1, 0, 0], fill: null }]
    h.reply(context, records)
    expect(await result).toEqual(records)
    expect(reported).toEqual([metrics])
    expect(h.worker.terminated).toBe(1)
    expect(h.worker.onmessage).toBeNull()
  })
  it.each([
    [{ id: 'foreign', bounds: [0, 0, 1, 1] }],
    [{ id: 'first', bounds: [0, 0, 1, .5] }, { id: 'first', bounds: [0, .5, 1, 1] }],
    [{ id: 'first', bounds: [0, 0, Infinity, 1] }],
    [{ id: 'first', bounds: [0, .5, 1, .4] }],
    [{ id: 'first', bounds: [0, 0, 1, .5], textBounds: [0, .1, 1, .8] }],
    [{ id: 'first', bounds: [0, 0, 1, .5], textColor: [1, -1, 0] }],
    [{ id: 'first', bounds: [0, 0, 1, .5], fill: '#fff' }],
  ].map(records => ({ records })))('rejects invalid record layouts and releases the failed task: %j', async ({ records }) => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.reply(await h.sent, records)
    await rejected
    expect(h.worker.terminated).toBe(1)
  })
  it('rejects another revision and terminates a cancelled layout', async () => {
    const stale = workerHarness()
    const result = runNativePdf(stale.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, {})
    const rejected = expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    stale.reply({ ...await stale.sent, baseRevision: 5 }, [])
    await rejected
    const h = workerHarness(), controller = new AbortController()
    const cancelled = runNativePdf(h.create, 'pdf', 4, { type: 'contentLayout', source: null, input: { object, width: 200, height: 80 } }, { signal: controller.signal })
    const aborted = expect(cancelled).rejects.toMatchObject({ name: 'AbortError' })
    await h.sent
    controller.abort()
    await aborted
    expect(h.worker.terminated).toBe(1)
  })
})

describe('PDF destination inspection protocol', () => {
  it.each([
    { kind: 'xyz', left: .25, top: .75, zoom: 2 }, { kind: 'fit-width', top: null },
    { kind: 'xyz', left: NaN, top: 0, zoom: null }, { kind: 'fit-rectangle', bounds: [0, 0, 1, 0] },
  ])('checks both bookmark and link views without releasing malformed data: %j', async destination => {
    const accepted = destination.kind === 'fit-width' || destination.kind === 'xyz' && Number.isFinite(destination.left)
    for (const useOutline of [false, true]) {
      const h = workerHarness(), source = new Blob(['%PDF-1.7\n%%EOF\n'])
      const result = runNativePdf(h.create, 'pdf', 4, { type: 'inspect', source }, {})
      const inspection = { pages: [{ width: 600, height: 800, rotation: 0 }],
        information: { version: '1.7', byteLength: source.size, title: null, subject: null, author: null, keywords: null,
          creator: null, producer: null, creationDate: null, modificationDate: null, tagged: false, fastWebView: false, signed: false, permissions: null },
        outline: useOutline ? [{ id: 'bookmark', parentId: null, title: 'View', expanded: false, sourceIndex: 0, destination }] : [],
        links: useOutline ? [] : [{ id: 'link', sourceIndex: 0, ordinal: 0, bounds: [0, 0, .2, .2], target: { kind: 'page', sourceIndex: 0, destination } }],
        annotations: [], fields: [], contentObjects: [] }
      const checked = accepted ? expect(result).resolves.toMatchObject(inspection) : expect(result).rejects.toMatchObject({ code: 'PDF_INVALID' })
      h.replyInspection(await h.sent, inspection)
      await checked
      expect(h.worker.terminated).toBe(1)
    }
  })
})

describe('PDF source-indexed page label inspection protocol', () => {
  it.each([
    { pageLabels: ['前言-iv', '附录'], valid: true }, { pageLabels: ['', ''], valid: true },
    { pageLabels: ['one'], valid: false }, { pageLabels: ['one', 2], valid: false },
    { pageLabels: ['x'.repeat(1025), ''], valid: false }, { pageLabels: ['章'.repeat(345), ''], valid: false },
  ])('requires bounded strings for every source page', async ({ pageLabels, valid }) => {
    const h = workerHarness(), source = new Blob(['%PDF-1.7\n%%EOF\n'])
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'inspect', source }, {})
    const information = { version: '1.7', byteLength: source.size, title: null, subject: null, author: null,
      keywords: null, creator: null, producer: null, creationDate: null, modificationDate: null, tagged: false,
      fastWebView: false, signed: false, permissions: null, pageLabels }
    const checked = valid ? expect(result).resolves.toMatchObject({ information: { pageLabels } })
      : expect(result).rejects.toMatchObject({ code: 'PDF_INVALID' })
    h.replyInspection(await h.sent, { information, pages: Array.from({ length: 2 }, () => ({ width: 200, height: 300, rotation: 0 })),
      outline: [], links: [], annotations: [], fields: [], contentObjects: [] })
    await checked
  })
})

describe('PDF structured replacement Worker boundary', () => {
  it.each(['valid', 'missing', 'wrong query', 'intervening object', 'second insertion'])('split replacement %s', async mode => {
    const h = workerHarness()
    const objects = [{ id: '1', sourceObjectId: 'native-text-a', text: '😀ab' },
      ...(mode === 'intervening object' ? [{ id: '3', text: 'gap' }] : []),
      { id: '2', sourceObjectId: 'native-text-b', text: 'cd!' }]
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'replace', source: new Blob(), pages: [{ sourceIndex: 0,
      edits: [{ query: mode === 'wrong query' ? 'abce' : 'abcd', replacement: 'Z', matchCase: true, wholeWord: false,
        unmanagedSourceOnly: true, joinAdjacentShows: true, joinFontChanges: true, joinTextStyles: true }], objects }] }, {})
    const extra = mode === 'second insertion' ? 'Z' : ''
    const response = [{ count: 0, objects: [
      { id: '1', text: '😀Z', count: 1, edits: [{ start: 2, end: 4, text: 'Z', joinId: 1 }] },
      ...(mode === 'missing' ? [] : [{ id: '2', text: extra + '!', count: 1, edits: [{ start: 0, end: 2, text: extra, joinId: 1 }] }]),
    ] }]
    const checked = mode === 'valid' ? expect(result).resolves.toEqual(response)
      : expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.replyReplacement(await h.sent, response)
    await checked
  })
  const source = '😀a middle a'
  const edits = [{ start: 2, end: 3, text: 'Z' }, { start: 11, end: 12, text: 'Z' }]
  it.each([
    { label: 'exact disjoint UTF16 ranges', edits, text: '😀Z middle Z', accepted: true },
    { label: 'overlapping ranges', edits: [edits[0], { start: 2, end: 3, text: 'Z' }], text: '😀Z middle Z', accepted: false },
    { label: 'out of bounds', edits: [edits[0], { start: 11, end: 13, text: 'Z' }], text: '😀Z middle Z', accepted: false },
    { label: 'surrogate cut', edits: [{ start: 1, end: 3, text: 'Z' }, edits[1]], text: '\ud83dZ middle Z', accepted: false },
    { label: 'mismatched replay', edits, text: '😀Z changed Z', accepted: false },
    { label: 'mismatched inserted text', edits: [edits[0], { start: 11, end: 12, text: 'Q' }], text: '😀Z middle Q', accepted: false },
  ])('$label', async ({ edits, text, accepted }) => {
    const h = workerHarness()
    const result = runNativePdf(h.create, 'pdf', 4, { type: 'replace', source: null, pages: [{ sourceIndex: null,
      edits: [{ query: 'a', replacement: 'Z', matchCase: true, wholeWord: false }], objects: [{ id: '1', text: source }] }] }, {})
    const response = [{ count: 0, objects: [{ id: '1', text, count: 2, edits }] }]
    const checked = accepted ? expect(result).resolves.toEqual(response) : expect(result).rejects.toMatchObject({ code: 'WASM_PROTOCOL_MISMATCH' })
    h.replyReplacement(await h.sent, response)
    await checked
    expect(h.worker.terminated).toBe(1)
  })
})


describe('PDF painted bounds Worker contract', () => {
  const request = { type: 'render', source: null, input: { boundsOnly: true, dpi: 144, includeAnnotations: false,
    page: { width: 400, height: 600, rotation: 0, sourceIndex: null } } } as const
  it.each([{ box: [], result: null }, { box: [.25, .15, .65, .5], result: [.25, .15, .65, .5] }])(
    'admits a bounds-only result with no raster transfer %j', async ({ box, result }) => {
      const h = workerHarness(), pending = runNativePdf(h.create, 'pdf', 1, request, {})
      h.replyInspection(await h.sent, { paintedBounds: box })
      expect(await pending).toEqual(result)
    })
  it.each([{ paintedBounds: [0, 0, 1, NaN] }, { paintedBounds: [.5, .2, .5, .8] }, { paintedBounds: [-1, 0, 1, 1] },
    { paintedBounds: [], bytes: new Uint8Array(4) }, { width: 1, height: 1, bytes: new Uint8Array(4) }])(
    'rejects invalid extents and legacy pixel payloads %j', async reply => {
      const h = workerHarness(), pending = runNativePdf(h.create, 'pdf', 1, request, {})
      const rejected = expect(pending).rejects.toMatchObject({ code: 'PDF_INVALID' })
      h.replyInspection(await h.sent, reply)
      await rejected
    })
})
