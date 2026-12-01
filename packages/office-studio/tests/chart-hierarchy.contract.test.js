import { describe, test } from 'vitest'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { chartHierarchyData, chartHierarchyNumber, chartHierarchyResultAsync, chartHierarchyTokenKey, createChartHierarchyPlanSteps } from '../src/features/charts/chart-hierarchy-data.ts'
import { decodeChartHierarchySteps, executeChartHierarchyTaskSteps } from '../src/features/charts/chart-hierarchy-compute.ts'
import { chartHierarchySourceFormatter } from '../src/features/charts/chart-hierarchy-format.ts'
import { consumeChartPreparationSync } from '../src/features/charts/chart-compute-lifecycle.ts'
import { projectChartRecords, projectChartRecordsAsync } from '../src/features/charts/chart-record-projection.ts'
import { estimateChartTaskMemory, isChartStatisticsParams, validateChartTask } from '../src/compute/chart-tasks.ts'
import { readChartStatisticsOutput } from '../src/compute/chart-results.ts'
import { TREEMAP_RECORDS, treemapFixture } from './fixtures/chart-treemap-fixtures.js'
import { addChartHierarchyField, chartHierarchySettingsMapping, moveChartHierarchyField, removeChartHierarchyField, replaceChartHierarchyField, setChartHierarchySettingsMapping, setChartHierarchyWeightField } from '../src/features/charts/chart-hierarchy-settings.ts'
import { createChartSettingsDraft, chartSettingsPatch } from '../src/features/charts/chart-settings-draft.ts'
import { updateChart } from '../src/features/charts/chart-engine.ts'
import { sunburstFixture } from './fixtures/chart-sunburst-fixtures.js'
import { chartContentTooltipText, chartSunburstContentTooltip, chartTreemapContentTooltip } from '../src/features/charts/chart-content-tooltip.ts'
import { ChartNativeHierarchyTooltipBinding } from '../src/features/charts/echarts-hierarchy-tooltip.ts'
import { createChartTreemapPointerRuntime, chartTreemapEChartsData, chartTreemapTooltip } from '../src/features/charts/echarts-treemap-option.ts'
import { createChartSunburstPointerRuntime, chartSunburstEChartsData, chartSunburstTooltip } from '../src/features/charts/echarts-sunburst-option.ts'

describe('hierarchy', () => {
  // P26 contract drafts. No test, compiler, Worker, WASM, browser or benchmark ran.
  const shared = JSON.parse(readFileSync(new URL('../../../tests/fixtures/chart-hierarchy.json', import.meta.url), 'utf8')).cases
  const consume = steps => consumeChartPreparationSync(steps)
  const binding = (depth = 2, valueField = depth) => ({ type: 'treemap', categoryField: 0, valueFields: [valueField], options: { mapping: { hierarchyIndexes: Array.from({ length: depth }, (_, index) => index) } } })
  const source = (records = TREEMAP_RECORDS) => ({ fields: ['Region', 'Category', 'Weight'], records })
  function numericFixture(fixture) {
    const rows = fixture.rows.length, columns = fixture.depth * 2 + 1, values = new Float64Array(rows * columns), states = new Uint8Array(values.length)
    fixture.rows.forEach((row, r) => {
      if (row.weight !== null) { values[r] = row.weight; states[r] = 1 }
      row.keys.forEach((key, depth) => {
        if (key === null) return
        for (const column of [depth + 1, fixture.depth + depth + 1]) { const offset = column * rows + r; values[offset] = key; states[offset] = 1 }
      })
    })
    return { kind: 'chartStatistics', values, states, categoryIds: new Uint32Array(rows), params: { rowCount: rows, columnCount: columns, categoryCount: rows ? 1 : 0,
      series: [{ field: fixture.depth, seriesPosition: 0, column: 0 }], jobs: [{ kind: 'hierarchy', seriesIndex: 0, slot: 0,
        hierarchyColumns: Array.from({ length: fixture.depth }, (_, depth) => depth + 1), labelColumns: Array.from({ length: fixture.depth }, (_, depth) => fixture.depth + depth + 1),
        keyCount: fixture.keyCount, labelCount: fixture.keyCount }] } }
  }
  function copy(output) { return { ...output, values: new Float64Array(output.values), indices: new Uint32Array(output.indices), segments: output.segments.map(segment => ({ ...segment })) } }
  function prepare(records = source(), chart = binding()) {
    const plan = consume(createChartHierarchyPlanSteps(records, chart)), output = consume(executeChartHierarchyTaskSteps(plan.task))
    return { plan, output, result: consume(decodeChartHierarchySteps(plan, output)) }
  }

  for (const fixture of shared) test(`portable numeric hierarchy and the shared Rust fixture: ${fixture.name}`, () => {
    const task = numericFixture(fixture), output = consume(executeChartHierarchyTaskSteps(task))
    assert.deepEqual(Array.from(output.values), fixture.values); assert.deepEqual(Array.from(output.indices), fixture.indices)
    assert.equal(output.segments[0].validSampleCount, fixture.validSampleCount); assert.equal(output.segments[0].available, fixture.available)
    assert.ok(readChartStatisticsOutput(output, task.params))
  })

  test('typed identities distinguish equal labels, -0, whitespace, booleans and dates, while numeric strings stay invalid weights', () => {
    const records = [[1, 3], ['1', 2], [-0, 4], [0, 5], [true, 6], ['true', 7], [' ', 8], ['', 9], [new Date(1234), 10], [new Date(5678), 11], ['Ignored', '100']]
    const input = { fields: ['Name', 'Weight'], records, formattedRecords: records.map(([name, value]) => [name instanceof Date ? 'Same date label' : String(name), String(value)]) }
    const nodes = chartHierarchyData(input, binding(1)), values = new Map(nodes.map(node => [node.id, node.value]))
    assert.equal(values.get(JSON.stringify(['number:-0'])), 4); assert.equal(values.get(JSON.stringify(['number:0'])), 5)
    assert.equal(values.get(JSON.stringify(['number:1'])), 3); assert.equal(values.get(JSON.stringify(['string:"1"'])), 2)
    assert.equal(values.get(JSON.stringify(['boolean:true'])), 6); assert.equal(values.get(JSON.stringify(['string:"true"'])), 7)
    assert.equal(values.get(JSON.stringify(['string:" "'])), 17)
    assert.equal(nodes.filter(node => node.name === 'Same date label').length, 2)
    assert.equal(values.has(JSON.stringify(['string:"Ignored"'])), false)
    assert.equal(chartHierarchyNumber('3'), null); assert.equal(chartHierarchyNumber(Infinity), null); assert.equal(chartHierarchyTokenKey(-0), 'number:-0')
  })

  test('blank carry follows ancestor scope and invalid-weight rows update later scope before they are rejected', () => {
    const records = [[null, 'Bad', 'Leaf', 10], ['A', 'B', 'L1', 5], [null, null, 'L2', 7], ['C', null, 'Leak', 10],
      [null, 'D', null, 3], ['C', 'D', 'Seed', 'invalid'], [null, null, null, 4], ['C', 'E', null, -2]]
    const data = chartHierarchyData({ fields: ['Root', 'Group', 'Leaf', 'Weight'], records }, binding(3))
    assert.deepEqual(data.map(node => [node.name, node.value]), [['A', 12], ['C', 7]])
    assert.deepEqual(data[0].children[0].children.map(node => [node.name, node.value]), [['L2', 7], ['L1', 5]])
    assert.equal(data[1].children[0].selfValue, 3); assert.deepEqual(data[1].children[0].children[0].path, ['C', 'D', 'Seed'])
    assert.equal(data[1].children[0].children[0].value, 4)
  })

  test('signed duplicate paths retain parent-owned values, prune non-positive descendants and decouple root palette order from weight order', () => {
    const { result } = prepare(), [north, south] = result.nodes
    assert.deepEqual(result.nodes.map(node => [node.name, node.value, node.selfValue, node.paletteIndex]), [['North', 13, -5, 1], ['South', 9, 3, 0]])
    assert.deepEqual(north.children.map(node => [node.name, node.value]), [['Leaf B', 12], ['Leaf C', 6]])
    assert.deepEqual(south.children.map(node => [node.name, node.value]), [['Leaf A', 6]])
    assert.deepEqual(result.paletteOrder, [south.id, north.id])
    const empty = prepare(source([['A', 'B', -2], [null, null, 2], ['C', null, 0]]))
    assert.deepEqual(empty.result.nodes, []); assert.match(empty.result.diagnostic, /最终为正/)
  })

  test('source number inference retains decimal grouping, unit spaces and percentages, and applies to signed self totals', () => {
    assert.equal(chartHierarchySourceFormatter('$1,234.50 USD')(12345.25), '$12,345.25 USD')
    assert.equal(chartHierarchySourceFormatter('1\u202f234,50 EUR')(12345.25), '12\u202f345,25 EUR')
    assert.equal(chartHierarchySourceFormatter('12.50%')(0.375), '37.50%')
    assert.equal(chartHierarchySourceFormatter('1e+20'), undefined)
    const input = source(), formattedRecords = input.records.map(row => row.map((value, index) => index === 2 ? `$${Number(value).toFixed(2)} USD` : String(value ?? '')))
    const { result } = prepare({ ...input, formattedRecords })
    assert.equal(result.nodes[0].formattedValue, '$13.00 USD'); assert.equal(result.nodes[0].formattedSelfValue, '$-5.00 USD')
  })

  test('hierarchy defaults select one strict numeric field and disjoint ordered roles reject malformed authoring', () => {
    const input = { fields: ['Root', 'Leaf', 'String number', 'Weight', 'Other'], records: [['A', 'B', '20', 3, 4]] }
    const chart = { ...binding(), valueFields: [] }, projected = projectChartRecords(input, chart)
    assert.deepEqual(projected.series.map(series => series.field), [3]); assert.deepEqual(projected.sourceNumericFields, [3, 4])
    for (const options of [{ hierarchyIndexes: [] }, { hierarchyIndexes: [0, 0] }, { hierarchyIndexes: [0, 2] }]) {
      assert.throws(() => prepare(source(), { ...binding(), options: { mapping: options } }))
    }
    assert.throws(() => prepare(source(), { ...binding(), valueFields: [1, 2] }))
  })

  test('materialized decoder rejects bad identity, parent preorder, totals, source creation order and root palette tuples', () => {
    const { plan, output } = prepare(), bad = [
      candidate => { candidate.indices[2] = 0 },
      candidate => { candidate.indices[3] = plan.keys.length },
      candidate => { candidate.indices[4] = plan.labels.length },
      candidate => { candidate.indices[5] = 0xffff_ffff },
      candidate => { candidate.values[0]++ },
      candidate => { candidate.indices[candidate.indices.length - 1] = candidate.indices[candidate.indices.length - 2] },
      candidate => { candidate.segments[0].validSampleCount = 0 },
      candidate => { candidate.segments[0].available = false },
    ]
    for (const mutate of bad) { const candidate = copy(output); mutate(candidate); assert.throws(() => consume(decodeChartHierarchySteps(plan, candidate)), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH') }
    const parameters = structuredClone(plan.task.params); parameters.jobs[0].labelColumns[0] = parameters.jobs[0].hierarchyColumns[0]
    assert.equal(isChartStatisticsParams(parameters), false)
    assert.throws(() => consume(decodeChartHierarchySteps({ ...plan, labels: plan.labels.slice(1) }, output)), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  })

  test('only numeric buffers transfer, retained dictionaries decode after detachment and the consumed input cannot be reused', async () => {
    const plan = consume(createChartHierarchyPlanSteps(source(), binding())), keys = [...plan.keys], labels = [...plan.labels]
    const moved = structuredClone(plan.task, { transfer: [plan.task.values.buffer, plan.task.states.buffer, plan.task.categoryIds.buffer] })
    assert.equal(plan.task.values.byteLength, 0); assert.equal(plan.task.states.byteLength, 0); assert.equal(plan.task.categoryIds.byteLength, 0)
    assert.deepEqual(plan.keys, keys); assert.deepEqual(plan.labels, labels)
    const output = consume(executeChartHierarchyTaskSteps(moved)), decoded = consume(decodeChartHierarchySteps(plan, output))
    assert.equal(decoded.nodes[0].value, 13); assert.throws(() => validateChartTask(plan.task))
    let submits = 0
    const result = await projectChartRecordsAsync(source(), binding(), { runChartTask: async task => { submits++; assert.equal(task.params.jobs[0].kind, 'hierarchy'); return consume(executeChartHierarchyTaskSteps(task)) } })
    assert.equal(submits, 1); assert.equal(result.hierarchy[0].value, 13)
  })

  test('retained source admission, cancellation and revision checks prevent a partial or stale hierarchy result', async () => {
    const plan = consume(createChartHierarchyPlanSteps(source(), binding())), bytes = estimateChartTaskMemory(plan.task.params)
    assert.ok(bytes.estimatedPeakBytes - bytes.inputBytes * 2 - bytes.outputBytes * 2 >= source().records.length * 2 * 256)
    assert.throws(() => consumeChartPreparationSync(createChartHierarchyPlanSteps(source(), binding(), { memoryBudgetBytes: 1 }), { memoryBudgetBytes: 1 }), error => error.code === 'COMPUTE_MEMORY_LIMIT')
    const controller = new AbortController(), large = source(Array.from({ length: 10000 }, (_, index) => ['A', 'B' + index, 1]))
    const pending = chartHierarchyResultAsync(large, binding(), { signal: controller.signal })
    setTimeout(() => controller.abort(), 0)
    await assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED')
    await assert.rejects(() => chartHierarchyResultAsync(source(), binding(), { assertCurrent: () => { throw Object.assign(new Error('new revision'), { code: 'COMPUTE_STALE_RESULT' }) } }), error => error.code === 'COMPUTE_STALE_RESULT')
  })
})

describe('hierarchy settings', () => {
  // Ordered hierarchy UI/model drafts. They have not been executed.
  const json = value => JSON.parse(JSON.stringify(value))

  test('add, replace, move, remove and weight changes preserve root-to-leaf order and detached inputs', () => {
    const fields = [0, 1], config = { type: 'sunburst', categoryField: 0, valueFields: [4] }
    setChartHierarchySettingsMapping(config, fields, 4, 5); fields.reverse()
    assert.deepEqual(chartHierarchySettingsMapping(config, 5), { hierarchyIndexes: [0, 1], valueIndex: 4 })
    addChartHierarchyField(config, 2, 5); moveChartHierarchyField(config, 2, -1, 5)
    assert.deepEqual(config.options.mapping.hierarchyIndexes, [0, 2, 1])
    replaceChartHierarchyField(config, 0, 3, 5); removeChartHierarchyField(config, 1, 5)
    assert.deepEqual(config.options.mapping.hierarchyIndexes, [3, 1])
    setChartHierarchyWeightField(config, 0, 5); assert.deepEqual(config.valueFields, [0])
  })

  test('invalid add/replace/move/remove/weight roles reject atomically, including removal of the last hierarchy', () => {
    const config = { type: 'sunburst', categoryField: 0, valueFields: [3], options: { mapping: { hierarchyIndexes: [0, 1] } } }, before = json(config)
    for (const action of [() => addChartHierarchyField(config, 1, 4), () => addChartHierarchyField(config, 3, 4),
      () => addChartHierarchyField(config, 4, 4), () => replaceChartHierarchyField(config, 0, 1, 4),
      () => replaceChartHierarchyField(config, 4, 2, 4), () => moveChartHierarchyField(config, 0, -1, 4),
      () => moveChartHierarchyField(config, 1, 1, 4), () => moveChartHierarchyField(config, 0, 0, 4),
      () => removeChartHierarchyField(config, -1, 4), () => setChartHierarchyWeightField(config, 0, 4),
      () => setChartHierarchySettingsMapping(config, [], 3, 4), () => setChartHierarchySettingsMapping(config, [0, 1], 3, 2)]) {
      assert.throws(action); assert.deepEqual(config, before)
    }
    removeChartHierarchyField(config, 1, 4); const one = json(config)
    assert.throws(() => removeChartHierarchyField(config, 0, 4), /至少保留/); assert.deepEqual(config, one)
    const empty = { type: 'treemap' }
    assert.throws(() => setChartHierarchySettingsMapping(empty, [0], 0, 2)); assert.deepEqual(empty, { type: 'treemap' })
  })

  test('both production hierarchy types hold draft changes until one update and retain independent type settings', () => {
    for (const fixture of [treemapFixture, sunburstFixture]) {
      const { workbook, chart } = fixture(), before = json(chart), draft = createChartSettingsDraft(chart)
      moveChartHierarchyField(draft.config, 0, 1, 3)
      assert.deepEqual(draft.config.options.mapping.hierarchyIndexes, [1, 0]); assert.deepEqual(json(chart), before)
      updateChart(workbook, chart, chartSettingsPatch(draft))
      assert.equal(chart.revision, before.revision + 1); assert.deepEqual(chart.options.mapping.hierarchyIndexes, [1, 0])
      assert.deepEqual(chart.valueFields, [2]); assert.equal(chart.type, before.type)
    }
  })
})

describe('hierarchy tooltip', () => {
  // Written only. These semantic/lifecycle contracts have not run.
  class MouseEvents {
    listeners = new Map()
    removed = []
    on(name, handler) { const group = this.listeners.get(name) ?? new Set(); group.add(handler); this.listeners.set(name, group) }
    off(name, handler) { this.removed.push([name, handler]); this.listeners.get(name)?.delete(handler) }
    emit(name, params) { for (const handler of this.listeners.get(name) ?? []) handler(params) }
    count() { return [...this.listeners.values()].reduce((sum, group) => sum + group.size, 0) }
  }
  const context = { fieldName: 'Weight', total: 22 }
  const semanticNode = { name: 'South', path: ['South'], value: 9, selfValue: 3, formattedSelfValue: '3 个', children: [{ name: 'Leaf', value: 6 }] }
  const treemapItem = { id: '__univer_treemap_residual__:South', value: 3, semanticNode }
  const sunburstItem = { value: 3, semanticPath: ['South'], semanticSelfValue: 3, semanticChildValue: 6 }
  const rawEvent = (mode, data, index = 4) => ({ componentType: 'series', seriesType: mode, seriesIndex: 0, dataIndex: index, data })

  test('Treemap residuals preserve owning paths, signed semantic totals and source formatting without rewriting facts', () => {
    const before = structuredClone(treemapItem)
    assert.deepEqual(chartTreemapContentTooltip(treemapItem, context), { title: 'South', lines: ['Weight: 9', '自身数值: 3 个', '子节点合计: 6'] })
    const signed = { semanticNode: { name: '<North>', path: ['<North>', 'Leaf\nA'], value: 13, selfValue: -5, children: [{ value: 18 }] } }
    assert.equal(chartContentTooltipText(chartTreemapContentTooltip(signed, context)), '<North> / Leaf\nA\nWeight: 13\n自身数值: -5\n子节点合计: 18')
    assert.equal(chartTreemapContentTooltip({ semanticNode: { name: 'Leaf', value: 0 } }, context).lines.length, 1)
    assert.deepEqual(treemapItem, before)
  })

  test('Sunburst residuals use their positive own value and whole-chart weight for percentages, keeping signed parent facts', () => {
    assert.deepEqual(chartSunburstContentTooltip(sunburstItem, context), { title: 'South', lines: ['Weight: 3 (13.6%)', '自身数值: 3', '子节点合计: 6'] })
    const branch = { ...sunburstItem, value: 13, semanticPath: ['North'], semanticSelfValue: -5, semanticChildValue: 18, formattedValue: '13 个' }
    assert.equal(chartSunburstContentTooltip(branch, context).lines[0], 'Weight: 13 个 (59.1%)')
    assert.equal(chartSunburstContentTooltip(branch, { ...context, format: '0.00' }).lines[0], 'Weight: 13.00 (59.1%)')
    assert.equal(chartSunburstContentTooltip({ ...sunburstItem, value: 0, semanticChildValue: 0 }, { ...context, total: 0 }).lines[0], 'Weight: 0 (0.0%)')
  })

  test('malformed or nonfinite raw native facts produce no content, retaining plain-text labels for valid data', () => {
    for (const bad of [null, [], {}, { semanticNode: { name: 'Bad', value: Infinity } }, { semanticNode: { name: 'Bad', value: 1, path: [1] } },
      { semanticNode: { name: 'Bad', value: 1, selfValue: NaN } }, { semanticNode: { name: 'Bad', value: 1, formattedValue: {} } },
      { semanticNode: { name: 'Bad', value: 1e308, selfValue: -1e308, children: [{}] } }]) {
      assert.equal(chartTreemapContentTooltip(bad, context), undefined)
    }
    for (const bad of [null, [], {}, { ...sunburstItem, value: NaN }, { ...sunburstItem, semanticPath: [null] }, { ...sunburstItem, semanticChildValue: Infinity }]) {
      assert.equal(chartSunburstContentTooltip(bad, context), undefined)
    }
    assert.equal(chartContentTooltipText(), '')
  })

  test('native item events supply exact indices and mode-isolated facts; blank, foreign and leave events cannot reuse a node', () => {
    const events = new MouseEvents(), binding = new ChartNativeHierarchyTooltipBinding(events)
    const treemap = { mode: 'treemap', contentTooltip: item => chartTreemapContentTooltip(item, context) }
    const sunburst = { mode: 'sunburst', contentTooltip: item => chartSunburstContentTooltip(item, context) }
    events.emit('mouseover', rawEvent('treemap', treemapItem))
    assert.deepEqual(binding.resolve(treemap), { title: 'South', lines: ['Weight: 9', '自身数值: 3 个', '子节点合计: 6'], id: 'treemap:0:4', kind: 'hierarchy-node', index: 4 })
    assert.equal(binding.resolve(sunburst), undefined)
    binding.clear(); assert.equal(binding.resolve(treemap), undefined)
    events.emit('mousemove', rawEvent('sunburst', sunburstItem, 7)); assert.equal(binding.resolve(sunburst).index, 7)
    events.emit('mousemove', { ...rawEvent('sunburst', sunburstItem), componentType: 'graphic' }); assert.equal(binding.resolve(sunburst), undefined)
    events.emit('mousemove', { ...rawEvent('sunburst', sunburstItem), dataIndex: -1 }); assert.equal(binding.resolve(sunburst), undefined)
    for (const name of ['mouseout', 'globalout']) {
      events.emit('mousemove', rawEvent('treemap', treemapItem)); events.emit(name, {}); assert.equal(binding.resolve(treemap), undefined)
    }
    binding.dispose()
  })

  test('bindings are instance-owned, detach only their handlers and do not resurrect captured facts after disposal', () => {
    const first = new MouseEvents(), second = new MouseEvents(), other = () => {}
    first.on('mousemove', other)
    const a = new ChartNativeHierarchyTooltipBinding(first), b = new ChartNativeHierarchyTooltipBinding(second)
    const runtime = { mode: 'treemap', contentTooltip: item => chartTreemapContentTooltip(item, context) }
    first.emit('mousemove', rawEvent('treemap', treemapItem)); assert.equal(a.resolve(runtime).title, 'South'); assert.equal(b.resolve(runtime), undefined)
    a.dispose(); a.dispose(); assert.equal(first.count(), 1); assert.equal(first.listeners.get('mousemove').has(other), true)
    assert.equal(first.removed.length, 4); assert.equal(a.resolve(runtime), undefined)
    second.emit('mousemove', rawEvent('treemap', treemapItem)); assert.equal(b.resolve(runtime).title, 'South')
    b.dispose(); assert.equal(second.count(), 0)
  })

  test('native adapters hide their tooltip widget and share semantic presentation with the Ant content runtime', () => {
    const theme = { palette: ['#112233', '#ddeeff'], color: '#334155', axisColor: '#64748b', grid: { left: 12, top: 12, right: 12, bottom: 12 } }
    for (const mode of ['treemap', 'sunburst']) {
      const sample = mode === 'treemap' ? treemapFixture() : sunburstFixture(), { data, chart } = sample, before = JSON.stringify(chart)
      const roots = mode === 'treemap' ? chartTreemapEChartsData(data, chart, theme) : chartSunburstEChartsData(data, chart, theme)
      const pointer = mode === 'treemap' ? createChartTreemapPointerRuntime(data) : createChartSunburstPointerRuntime(data, chart)
      const tooltip = mode === 'treemap' ? chartTreemapTooltip(data, theme) : chartSunburstTooltip(data, chart, theme)
      assert.equal(tooltip.showContent, false); assert.equal(tooltip.triggerOn, 'none')
      const pending = [...roots]
      while (pending.length) {
        const item = pending.pop(); assert.equal(tooltip.formatter({ data: item }), chartContentTooltipText(pointer.contentTooltip(item)))
        pending.push(...(item.children ?? []))
      }
      assert.equal(JSON.stringify(chart), before)
    }
  })

  test('subscription rollback and disposal attempt every owned off even after failure and report the original or first error', () => {
    const subscribeError = new Error('subscribe failed'), firstOffError = new Error('first off failed'), secondOffError = new Error('second off failed')
    class FailingEvents extends MouseEvents {
      constructor(failSubscribe = false) { super(); this.failSubscribe = failSubscribe; this.attempts = [] }
      on(name, handler) { super.on(name, handler); if (this.failSubscribe && name === 'mousemove') throw subscribeError }
      off(name, handler) { this.attempts.push(name); super.off(name, handler); if (name === 'mouseover') throw firstOffError; if (name === 'mouseout') throw secondOffError }
    }
    const rollback = new FailingEvents(true)
    assert.throws(() => new ChartNativeHierarchyTooltipBinding(rollback), error => error === subscribeError)
    assert.deepEqual(rollback.attempts, ['mouseover', 'mousemove']); assert.equal(rollback.count(), 0)
    const events = new FailingEvents(), binding = new ChartNativeHierarchyTooltipBinding(events)
    const runtime = { mode: 'treemap', contentTooltip: item => chartTreemapContentTooltip(item, context) }
    events.emit('mousemove', rawEvent('treemap', treemapItem)); assert.equal(binding.resolve(runtime).title, 'South')
    assert.throws(() => binding.dispose(), error => error === firstOffError)
    assert.deepEqual(events.attempts, ['mouseover', 'mousemove', 'mouseout', 'globalout']); assert.equal(events.count(), 0)
    assert.equal(binding.resolve(runtime), undefined); binding.dispose(); assert.equal(events.attempts.length, 4)
  })
})
