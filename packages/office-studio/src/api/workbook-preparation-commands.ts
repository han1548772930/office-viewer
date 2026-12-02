import { PIVOT_TABLE_COMMANDS } from '../features/pivot/services/pivot-report-api-types.ts'
import { PIVOT_HIERARCHY_COMMANDS } from '../features/pivot/services/pivot-hierarchy-api-types.ts'
import { PIVOT_CHART_COMMANDS } from '../features/pivot/services/pivot-chart-api-types.ts'
import { PIVOT_CHART_FIELD_COMMANDS } from '../features/pivot/services/pivot-chart-field-command-types.ts'
import { CONFIGURE_PIVOT_COMMAND } from '../features/pivot/services/pivot-panel-state.ts'
import { SLICER_PUBLIC_COMMANDS } from '../features/slicer/slicer-public-info.ts'

const slicers = new Set<string>([
  SLICER_PUBLIC_COMMANDS.insert, SLICER_PUBLIC_COMMANDS.insertTimeline,
  SLICER_PUBLIC_COMMANDS.update, SLICER_PUBLIC_COMMANDS.updateTimeline,
  SLICER_PUBLIC_COMMANDS.dateRange, SLICER_PUBLIC_COMMANDS.dateCondition,
  SLICER_PUBLIC_COMMANDS.timelineSettings, SLICER_PUBLIC_COMMANDS.placement,
  'sheet.command.add-slicer', 'sheet.command.remove-slicer',
  'sheet.command.set-slicer-connections', 'sheet.command.set-slicer-items',
  'sheet.command.set-slicer-item-states', 'sheet.command.set-slicer-record-selection',
  'sheet.command.set-timeline-range', 'sheet.command.clear-slicer-filter',
  'sheet.command.update-slicer-presentation', 'sheet.command.update-slicer-settings',
  'sheet.command.patch-slicer-cache-options',
])
const pivots = new Set<string>([
  ...Object.values(PIVOT_TABLE_COMMANDS), ...Object.values(PIVOT_HIERARCHY_COMMANDS), ...Object.values(PIVOT_CHART_COMMANDS),
  ...Object.values(PIVOT_CHART_FIELD_COMMANDS),
  CONFIGURE_PIVOT_COMMAND,
  ...[
    'add-pivot-table', 'refresh-pivot-table', 'remove-pivot-table', 'set-pivot-field', 'remove-pivot-field',
    'set-pivot-field-setting', 'set-pivot-date-grouping-mode', 'set-pivot-date-group-type', 'set-pivot-excel-date-group',
    'set-pivot-label-filter', 'set-pivot-value-filter', 'set-pivot-filter', 'set-pivot-date-filter', 'set-pivot-label-condition-filter',
    'set-pivot-label-sort', 'set-pivot-manual-groups', 'set-pivot-number-group', 'set-pivot-options',
    'set-pivot-show-data-as', 'update-pivot-value-position',
  ].map(id => `sheet.command.${id}`),
])

export const slicerPreparesWorkbook = (id: string): boolean => slicers.has(id)
export const pivotPreparesWorkbook = (id: string): boolean => pivots.has(id)
export const commandPreparesWorkbook = (id: string): boolean => pivots.has(id) || slicers.has(id)
