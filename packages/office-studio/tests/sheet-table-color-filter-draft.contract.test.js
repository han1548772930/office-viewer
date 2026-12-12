import assert from 'node:assert/strict'
import { test } from 'vitest'
import { tableColorFilterFromDraft } from '../src/features/sheet-tables/sheet-table-color-filter-draft.ts'

const palette = (...colors) => colors.map(value => ({ key: value ?? 'none', value, label: value ?? '无填充颜色' }))
const fills = palette(null, '#ff0000', '#0000ff'), texts = palette('#000000', '#00ff00')
test('visible fill colors win in candidate order, including the no-fill member', () => {
  assert.deepEqual(tableColorFilterFromDraft(fills, texts, ['#0000ff', '#ffffff', null], ['#00ff00']),
    { kind: 'color', cellFillColors: [null, '#0000ff'] })
})
test('absent colors do not mask the current font palette or create empty rules', () => {
  assert.deepEqual(tableColorFilterFromDraft(fills, texts, ['#ffffff'], ['#00ff00']), { kind: 'color', cellTextColors: ['#00ff00'] })
  assert.equal(tableColorFilterFromDraft(fills, texts, [], ['#ff00ff']), undefined)
  assert.equal(tableColorFilterFromDraft([], [], [null], []), undefined)
})
