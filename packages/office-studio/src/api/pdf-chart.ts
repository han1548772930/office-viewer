import type { FPdfPage } from './pdf-facade.ts'
import { FPdfTransformable, type PdfPageElementPlacement } from './pdf-structured-content.ts'
import { normalizePdfChart, type PdfChartData } from '../features/pdf/pdf-chart.ts'

type ChartPage = Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'removeContentObject'> & Partial<Pick<FPdfPage, 'moveContentObject'>>

export class FPdfChart extends FPdfTransformable<ChartPage> {
  getType(): 'chart' { return 'chart' }
  protected currentObject() {
    const object = this.page.getContentObjects().find(candidate => candidate.id === this.id)
    if (!object?.chart) throw new Error('PDF 图表已不存在。')
    return object
  }
  getData(): PdfChartData { return structuredClone(this.currentObject().chart!) }
  setData(data: PdfChartData): this {
    const chart = normalizePdfChart(data)
    if (JSON.stringify(chart) !== JSON.stringify(this.getData()) && !this.page.updateContentObject(this.id, { chart })) {
      throw new Error('PDF 图表更新未提交。')
    }
    return this
  }
  remove(): void {
    this.getData()
    if (!this.page.removeContentObject(this.id)) throw new Error('PDF 图表删除未提交。')
  }
}

export function insertPdfChart(page: ChartPage, data: PdfChartData, placement: PdfPageElementPlacement = {}): FPdfChart {
  const { width, height, rotation } = page.getGeometry()
  const [pageWidth, pageHeight] = rotation % 180 === 0 ? [width, height] : [height, width]
  const w = placement.width ?? Math.min(pageWidth * .74, 360), h = placement.height ?? Math.min(pageHeight * .42, 250)
  const x = placement.left ?? (pageWidth - w) / 2, y = placement.top ?? (pageHeight - h) / 2
  const chart = normalizePdfChart(data)
  const id = page.addContentObject({ kind: 'rectangle', chart, bounds: [x / pageWidth, y / pageHeight, (x + w) / pageWidth, (y + h) / pageHeight],
    angle: placement.rotation, fill: [1, 1, 1], stroke: [.82, .84, .86] }, { id: placement.id, index: placement.index })
  if (!id) throw new Error('PDF 图表插入未提交。')
  return new FPdfChart(page, id)
}

export function getPdfCharts(page: ChartPage): readonly FPdfChart[] {
  return page.getContentObjects().flatMap(object => object.chart ? [new FPdfChart(page, object.id)] : [])
}
