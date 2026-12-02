import type {DocumentDrawingChartDTO} from '../../../domain/document-charts'
import type {ChartRenderInput} from '../../../domain/chart-render'
import type {DrawCommand} from '../../../rendering/contracts'
import {projectChartRecords} from '../../charts/chart-record-projection'
import {drawChartData} from '../../charts/chart-draw'
import {validateChartSourceData} from '../../charts/chart-source-validation'
import type {ChartRenderTheme} from '../../charts/chart-theme'
import type {ChartThemeRegistry} from '../../charts/chart-theme-registry'
export function documentChartRenderInput(chart:DocumentDrawingChartDTO):ChartRenderInput{
  const {data:_data,geometry,placement:_placement,metadata:_metadata,name:_name,description:_description,visible:_visible,selectable:_selectable,...presentation}=chart
  return {...presentation,position:{x:0,y:0},size:{width:geometry.width,height:geometry.height}}
}
export function drawDocumentChart(chart:DocumentDrawingChartDTO,theme:ChartRenderTheme={},themes?:ChartThemeRegistry):DrawCommand[]{
  const resolved=themes?.resolve(chart,theme)??{chart,theme},presentation=documentChartRenderInput(resolved.chart),data=projectChartRecords(chart.data,presentation);validateChartSourceData(presentation,data);return drawChartData(data,presentation,resolved.theme)
}
