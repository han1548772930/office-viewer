// Implementation-stage drafts. Runtime, browser and Office acceptance remain deferred.
import assert from 'node:assert/strict'
import { onTestFinished, test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { ChartThemeRegistry } from '../src/features/charts/chart-theme-registry.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { encodeDocumentChartPatch, patchDocumentChart } from '../src/features/document/charts/document-chart-patch.ts'
import { prepareDocumentChartResourceEdit } from '../src/features/document/charts/document-chart-resources.ts'
import { documentChartSettingsDraft, documentChartWithSettings, documentChartReplacementPatch, DocumentChartSettingsComputer } from '../src/features/document/charts/document-chart-settings.ts'
import { drawDocumentChart, documentChartRenderInput } from '../src/features/document/charts/document-chart-render.ts'
import { DocumentChartRenderOwner } from '../src/features/document/charts/document-chart-render-owner.ts'
import { projectChartRecords } from '../src/features/charts/chart-record-projection.ts'

const copy = value => structuredClone(value)
const copyHistory = value => ({ ...value, undo: value.undo.map(entry => ({ ...entry })), redo: value.redo.map(entry => ({ ...entry })) })
function definition(background = '#172554', primary = '#f97316') {
  return { version: 1, themeName: 'night', theme: { backgroundColor: background, color: [primary], visualMapColor: [primary],
    titleColor: '#f8fafc', subtitleColor: '#cbd5e1', textColorShow: true, textColor: '#e2e8f0', markTextColor: '#ffffff',
    legendTextColor: '#e2e8f0', borderColor: primary, borderWidth: 1, lineWidth: 2, symbolSize: 6, symbol: 'circle',
    symbolBorderWidth: 1, lineSmooth: false, axisSeperateSetting: false, tooltipAxisColor: '#cbd5e1',
    axes: [{ type: 'category', name: 'x', axisLineShow: true, axisLineColor: '#94a3b8', axisTickShow: true,
      axisTickColor: '#94a3b8', axisLabelShow: true, axisLabelColor: '#e2e8f0', splitLineShow: true,
      splitLineColor: ['#475569'], splitAreaShow: false, splitAreaColor: ['#1e293b'] }] } }
}
function fixture() {
  const model = createBlankDocument(); model.id = 'docs-theme'
  const paragraph = model.blocks[0], run = paragraph.runs[0]
  setDocumentChartAtom(run, 'drawing-theme')
  const chart = normalizeDocumentCharts([{ id: 'drawing-theme', type: 'column', theme: 'night', title: 'Sales', revision: 0,
    data: { fields: ['Region', 'Sales'], records: [['North', 10], ['South', 20]] }, categoryField: 0, valueFields: [1],
    legend: { visible: true, position: 'bottom' }, xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' },
    geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 420, height: 260 }),
    placement: { anchor: { paragraphId: paragraph.id, runId: run.id }, wrappingStyle: 'inline' } }], model)[0]
  model.charts = [chart]
  return { model, chart }
}
function themes(background, primary) {
  const registry = new ChartThemeRegistry(); registry.registerTheme('night', definition(background, primary))
  onTestFinished(() => registry.dispose()); return registry
}
function prepared(chart) {
  return { source: chart.data, data: projectChartRecords(chart.data, documentChartRenderInput(chart)), statistics: {}, prepared: true }
}

test('a chart preparation uses its supplied compute owner and retains the document cancellation identity', async () => {
  const { chart, model } = fixture(), inputs = [], revisions = [], failure = new Error('factory task cancelled')
  let disposed = 0
  const client = { setDocumentRevision: (...args) => { revisions.push(args) },
    submit: (_task, context) => { inputs.push(context); return { promise: Promise.reject(failure) } }, dispose: () => { disposed++ } }
  const options = [], computer = new DocumentChartSettingsComputer(64 * 1024 * 1024, config => { options.push(config); return client })
  const controller = new AbortController()
  // Force the actual large-data projection path without changing chart meaning.
  chart.data.records = Array.from({ length: 100_001 }, (_, index) => [`Region ${index}`, index])
  try {
    await assert.rejects(computer.prepare(chart, controller.signal, () => {}, model.id), error => error === failure)
    assert.equal(options.length, 1); assert.equal(options[0].maxPendingTasks, 2)
    assert.deepEqual(revisions, [[model.id, 1]])
    assert.equal(inputs[0].documentId, model.id); assert.equal(inputs[0].signal, controller.signal)
  } finally { computer.dispose() }
  assert.equal(disposed, 1)
})

test('Docs chart normalization retains a detached theme name and rejects invalid author values', () => {
  const { chart } = fixture(), normalized = normalizeDocumentCharts([chart])[0]
  assert.equal(normalized.theme, 'night'); assert.notEqual(normalized, chart)
  for (const theme of ['', '   ', 1, null, 'x'.repeat(4097)]) assert.throws(() => normalizeDocumentCharts([{ ...chart, theme }]))
  assert.equal(normalizeDocumentCharts([{ ...chart, theme: 'unregistered-theme' }])[0].theme, 'unregistered-theme')
})

test('theme patches and complete settings preserve or explicitly clear the author without changing the data source', () => {
  const { chart } = fixture(), before = copy(chart), patch = encodeDocumentChartPatch({ theme: undefined })
  assert.deepEqual(patch, { patch: {}, clear: [['theme']] })
  const cleared = patchDocumentChart(chart, patch)
  assert.equal(cleared.theme, undefined); assert.equal(cleared.revision, 1); assert.deepEqual(cleared.data, chart.data)
  const draft = documentChartSettingsDraft(chart)
  assert.equal(draft.config.theme, 'night')
  draft.config.theme = 'paper'
  const replacement = documentChartWithSettings(chart, draft)
  assert.equal(replacement.theme, 'paper')
  delete replacement.theme
  const complete = patchDocumentChart(chart, encodeDocumentChartPatch(documentChartReplacementPatch(chart, replacement)))
  assert.equal(complete.theme, undefined); assert.deepEqual(chart, before)
})

test('multiple drawings of one logical chart receive the same theme change and reset', () => {
  const { chart } = fixture(), shared = id => ({ ...copy(chart), id, metadata: { publicChartIds: { chartId: 'shared-chart', dataSourceId: 'shared-data' } } })
  const before = { charts: [shared('a'), shared('b')] }, after = copy(before)
  after.charts[0] = patchDocumentChart(after.charts[0], encodeDocumentChartPatch({ theme: 'paper' }))
  prepareDocumentChartResourceEdit(before, after)
  assert.deepEqual(after.charts.map(chart => chart.theme), ['paper', 'paper'])
  assert.deepEqual(after.charts.map(chart => chart.revision), [1, 1])
  const cleared = copy(after)
  cleared.charts[0] = patchDocumentChart(cleared.charts[0], encodeDocumentChartPatch({ theme: undefined }))
  prepareDocumentChartResourceEdit(after, cleared)
  assert.ok(cleared.charts.every(chart => !Object.hasOwn(chart, 'theme')))
  assert.deepEqual(before.charts.map(chart => chart.theme), ['night', 'night'])
})

test('Canvas commands use runtime defaults while explicit author colors and save data remain authoritative', () => {
  const { chart } = fixture(), before = copy(chart), registry = themes()
  const commands = drawDocumentChart(chart, {}, registry)
  assert.equal(commands[0].fill, 'rgba(23, 37, 84, 1)')
  assert.ok(commands.some(command => command.fill === 'rgba(249, 115, 22, 1)'))
  const explicit = { ...chart, palette: ['#16a34a'], options: { appearance: { background: '#fef3c7' } } }
  const authored = drawDocumentChart(explicit, {}, registry)
  assert.equal(authored[0].fill, 'rgba(254, 243, 199, 1)'); assert.ok(authored.some(command => command.fill === 'rgba(22, 163, 74, 1)'))
  assert.equal(drawDocumentChart(chart)[0].fill, 'rgba(255, 255, 255, 1)'); assert.deepEqual(chart, before)
})

test('owner preparation aborts old theme work and rebuilds for re-registration and runtime replacement', async () => {
  const { model, chart } = fixture(), registry = themes(), replacement = themes('#fef3c7', '#16a34a'), jobs = []
  let nextStarted
  const spy = vi.spyOn(DocumentChartSettingsComputer.prototype, 'prepare').mockImplementation((chart, signal, current) => new Promise(resolve => {
    jobs.push({ chart, signal, current, resolve }); nextStarted?.(); nextStarted = undefined
  }))
  let published = 0
  const owner = new DocumentChartRenderOwner(() => { published++ }, message => { throw Error(message) })
  onTestFinished(() => { owner.dispose(); spy.mockRestore() })
  const before = copy(chart)
  owner.sync(model, [chart], undefined, registry)
  registry.registerTheme('night', definition('#312e81', '#a855f7'))
  const secondStarted = new Promise(resolve => { nextStarted = resolve })
  owner.sync(model, [chart], undefined, registry)
  assert.equal(jobs[0].signal.aborted, true); assert.equal(owner.sources().size, 0)
  jobs[0].resolve(prepared(jobs[0].chart)); await secondStarted
  assert.equal(published, 0)
  jobs[1].resolve(prepared(jobs[1].chart)); await owner.ready()
  assert.equal(owner.sources().get(chart.id)[0].fill, 'rgba(49, 46, 129, 1)'); assert.equal(published, 1)
  owner.sync(model, [chart], undefined, replacement)
  assert.equal(owner.sources().size, 0)
  jobs[2].resolve(prepared(jobs[2].chart)); await owner.ready()
  assert.equal(owner.sources().get(chart.id)[0].fill, 'rgba(254, 243, 199, 1)'); assert.equal(published, 2)
  assert.deepEqual(chart, before)
})

test('an owner refuses cached or in-flight scenes after an unsynchronized theme revision changes', async () => {
  const { model, chart } = fixture(), registry = themes(), spy = vi.spyOn(DocumentChartSettingsComputer.prototype, 'prepare').mockImplementation(async chart => prepared(chart))
  const owner = new DocumentChartRenderOwner(() => {}, () => {})
  onTestFinished(() => { owner.dispose(); spy.mockRestore() })
  owner.sync(model, [chart], undefined, registry); await owner.ready()
  assert.equal(owner.sources().size, 1)
  registry.registerTheme('night', definition('#312e81', '#a855f7'))
  assert.equal(owner.sources().size, 0)
  await assert.rejects(owner.ready(), /主题已变化/)
  owner.sync(model, [chart], undefined, registry); await owner.ready()
  assert.equal(owner.sources().get(chart.id)[0].fill, 'rgba(49, 46, 129, 1)')
})

test('public chart author, builder, content history and reopened snapshots retain themes while registration stays runtime-local', async () => {
  const model = createBlankDocument(); model.id = 'docs-theme-facade'
  const studio = new OfficeStudio({ document: model }), api = FOffice.newAPI(studio)
  onTestFinished(() => studio.dispose()); api.setActiveKind('document')
  const document = api.getActiveDocument(); api.registerTheme('night', definition())
  const info = document.newChart('column').setSource([['Region', 'Sales'], ['North', 10]]).setTheme('night').build()
  const chart = await document.insertChart(info)
  assert.ok(chart); assert.equal(chart.getTheme(), 'night'); assert.equal(chart.getInfo().config.theme, 'night')
  assert.equal(chart.toBuilder().build().config.theme, 'night'); assert.equal(chart.getRenderCommands()[0].fill, 'rgba(23, 37, 84, 1)')
  const revision = document.getModelRevision(), history = copyHistory(studio.editor.history.units[document.id])
  api.registerTheme('night', definition('#312e81', '#a855f7'))
  assert.equal(chart.getRenderCommands()[0].fill, 'rgba(49, 46, 129, 1)')
  assert.equal(document.getModelRevision(), revision); assert.deepEqual(studio.editor.history.units[document.id], history)
  await chart.setTheme('paper'); assert.equal(chart.getTheme(), 'paper')
  document.undo(); assert.equal(chart.getTheme(), 'night'); document.redo(); assert.equal(chart.getTheme(), 'paper')
  const snapshot = document.getSnapshot(), peer = new OfficeStudio(), peerApi = FOffice.newAPI(peer)
  onTestFinished(() => peer.dispose())
  const reopened = peerApi.createDocument(snapshot), saved = reopened.getCharts()[0]
  assert.equal(saved.getTheme(), 'paper'); assert.equal(saved.getRenderCommands()[0].fill, 'rgba(255, 255, 255, 1)')
  await saved.update({ theme: undefined }); assert.equal(saved.getTheme(), undefined)
})
