import type { DocumentModel, WorkbookModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { readOfficeEmbeddedAnchor, OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_SHEET_TAB } from '../domain/office-embedded-anchor'
import type { ChartThemePresentation, ChartThemeRegistry } from '../features/charts/chart-theme-registry'
import { documentFromInput, workbookFromInput } from '../api/model-utils'

/** Native Office has no runtime theme registry. Project the resolved defaults
 * into the detached writer model while preserving every authored override. */
export function materializeOfficeChartThemes<T extends WorkbookModel | DocumentModel>(input: T, registry: ChartThemeRegistry): T {
  const model = cloneModel(input)
  let visited = 0
  const styleChart = <C extends ChartThemePresentation>(chart: C): C => {
      const resolved = registry.resolve({ ...chart, xAxis: chart.xAxis ?? {}, yAxis: chart.yAxis ?? {} })
      return { ...resolved.chart, palette: chart.palette?.length ? [...chart.palette] : resolved.theme.palette ? [...resolved.theme.palette] : chart.palette }
  }
  const apply = (owner: WorkbookModel | DocumentModel, level: number): void => {
    if (owner.kind === 'workbook') owner.charts = owner.charts?.map(styleChart)
    else owner.charts = owner.charts?.map(styleChart)
    const visit = (value: unknown, depth: number): void => {
      if (depth > 64) throw new RangeError('图表主题导出的嵌入层级超过预算。')
      if (++visited > 2_000_000) throw new RangeError('图表主题导出的节点数量超过预算。')
      if (!value || typeof value !== 'object') return
      if (Array.isArray(value)) { for (const child of value) visit(child,depth + 1); return }
      for (const [key, child] of Object.entries(value)) {
        if (key === 'originalSnapshot') continue
        if ([OFFICE_EMBEDDED_DOC_BLOCK,OFFICE_EMBEDDED_SHEET_DRAWING,OFFICE_EMBEDDED_SHEET_TAB].includes(key)) {
          const anchor = readOfficeEmbeddedAnchor(child)
          if (!anchor?.snapshot) continue
          const source = anchor.snapshot.model, nested = source.kind === 'workbook' ? workbookFromInput({ ...source, kind: 'workbook' }) : documentFromInput({ ...source, kind: 'document' })
          apply(nested, depth + 1)
          if (child && typeof child === 'object' && !Array.isArray(child)) Object.assign(child, { snapshot: { revision: anchor.snapshot.revision, model: nested } })
        } else visit(child,depth + 1)
      }
    }
    // Chart atoms and retained metadata carry the same author snapshot.
    if (owner.kind === 'workbook') visit(owner.sheets,level)
    else { visit(owner.blocks,level); visit(owner.sectionHeaderFooters,level); visit(owner.footnotes,level); visit(owner.endnotes,level) }
  }
  apply(model, 0)
  return model
}
