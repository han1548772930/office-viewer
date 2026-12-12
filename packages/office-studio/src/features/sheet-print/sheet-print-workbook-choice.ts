import type { SheetPrintLayoutConfig } from '../../domain/sheet-print.ts'

export interface PrintSheetOption {
  id: string
  name: string
  visible?: boolean
  freeze?: { rows?: number; columns?: number }
}

type Target = SheetPrintLayoutConfig['subUnitIds'][number]
const targetId = (item: Target) => typeof item === 'string' ? item : item.id

export function printWorkbookChoices(sheets: readonly PrintSheetOption[], targets: readonly Target[]) {
  const visible = sheets.filter(sheet => sheet.visible !== false)
  const ids = new Set(targets.map(targetId))
  const selected = visible.filter(sheet => !ids.size || ids.has(sheet.id)).map(sheet => sheet.id)
  const excluded = ids.size > selected.length
  return { visible, selected, excluded, label: !excluded && selected.length === visible.length ? '所有工作表' : `${selected.length} 张工作表` }
}

/** Changing membership must preserve *all* ranges of the retained sheets, in their original order within each sheet. */
export function choosePrintWorkbookTargets(sheets: readonly PrintSheetOption[], targets: readonly Target[], selection: readonly string[]): Target[] {
  const { visible } = printWorkbookChoices(sheets, targets)
  const requested = new Set(selection)
  const groups = new Map<string, Target[]>()
  for (const item of targets) {
    const id = targetId(item), group = groups.get(id)
    if (group) group.push(item)
    else groups.set(id, [item])
  }
  const result: Target[] = []
  for (const sheet of visible) if (!requested.size || requested.has(sheet.id)) result.push(...(groups.get(sheet.id) ?? [sheet.id]))
  return result
}

export function canRepeatPrintFreeze(area: SheetPrintLayoutConfig['area'], active: PrintSheetOption | undefined, axis: 'rows' | 'columns') {
  return area === 'Workbook' || (active?.freeze?.[axis] ?? 0) > 0
}
