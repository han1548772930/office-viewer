import type { DocumentModel,InlineRun } from '../../../domain/model'
import type { DocumentDrawingChartDTO,DocumentChartAtom,DocumentChartData } from '../../../domain/document-charts'
import type { DocumentDrawingHost } from '../../../domain/document-shapes'
import { normalizeDrawingAffineGeometry } from '../../../domain/drawing-affine'
import { normalizeDocumentShapePlacement,normalizeDocumentDrawingHost } from '../shapes/document-shape-model'
import { documentEditingBlockHost,documentStoredBlockHosts,sameDocumentBlockHost } from '../model/document-block-host'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { assertSheetShapeJson } from '../../sheet-shapes/sheet-shape-model'
import { resolveChartType } from '../../charts/chart-catalog'
import { validateChartAxis,validateChartOptions,validateChartPalette } from '../../charts/chart-option-validation'
import { chartThemeName } from '../../charts/chart-theme'
import { permissionTargetsForBlock,type DocumentPermissionTarget } from '../permissions/document-permissions'
import {reconcileDocumentDrawingOwners} from '../shapes/document-drawing-state'

export const DOCUMENT_CHART_ATOM='\uFFFC'
export const DOCUMENT_CHART_MAX_FIELDS = 1000
export const DOCUMENT_CHART_MAX_ROWS = 250000
export const DOCUMENT_CHART_MAX_CELLS = 2000000
export function documentChartAtom(run:Pick<InlineRun,'id'|'text'|'metadata'>):DocumentChartAtom|undefined{
  const property=run.metadata&&Object.getOwnPropertyDescriptor(run.metadata,'chartAtom');if(!property)return undefined
  if(!property.enumerable||!('value'in property))throw new TypeError('文档图表引用必须是普通数据。')
  const value=property.value;assertSheetShapeJson(value)
  if(!value||typeof value!=='object'||Array.isArray(value)||value.version!==1||typeof value.chartId!=='string'||!value.chartId.trim()||value.runId!==run.id||run.text!==DOCUMENT_CHART_ATOM||Object.keys(value).some(key=>!['version','chartId','runId'].includes(key)))throw new TypeError('文档图表没有匹配的真实占位字符。')
  return {version:1,chartId:value.chartId,runId:run.id}
}
export function setDocumentChartAtom(run:InlineRun,chartId:string):void{if(!chartId.trim())throw new TypeError('文档图表身份无效。');run.text=DOCUMENT_CHART_ATOM;run.metadata={...run.metadata,chartAtom:{version:1,chartId,runId:run.id}}}
export function documentChartPlaceholderIndex(model:DocumentModel){const output=new Map<string,{paragraph:DocumentModel['blocks'][number];run:InlineRun;host?:DocumentDrawingHost;offset:number}>(),marker=model.metadata?.documentEditingBlockSourceHost
  const index=(blocks:DocumentModel['blocks'],host?:DocumentDrawingHost)=>visitDocumentBlocks(blocks,paragraph=>{let offset=0;for(const run of paragraph.runs){const atom=documentChartAtom(run);if(atom){if(output.has(atom.chartId))throw new RangeError('文档图表在多个宿主复用同一身份。');output.set(atom.chartId,{paragraph,run,offset,...(host?{host}:{})})}offset+=run.text.length}})
  index(model.blocks,marker===undefined?documentEditingBlockHost(model):normalizeDocumentDrawingHost(marker));for(const host of documentStoredBlockHosts(model))index(host.blocks,host.host);return output
}
export function assertDocumentChartData(value:unknown):asserts value is DocumentChartData{
  assertSheetShapeJson(value);if(!value||typeof value!=='object'||Array.isArray(value))throw new TypeError('图表数据源无效。')
  const data=value as DocumentChartData;if(Object.keys(value).some(key=>!['fields','records','formattedRecords','cells','date1904'].includes(key))||!Array.isArray(data.fields)||!data.fields.length||data.fields.length>DOCUMENT_CHART_MAX_FIELDS||data.fields.some(field=>typeof field!=='string'||field.length>32768)||!Array.isArray(data.records)||data.records.length>DOCUMENT_CHART_MAX_ROWS||data.records.length*data.fields.length>DOCUMENT_CHART_MAX_CELLS)throw new RangeError('图表数据源超出预算或字段无效。')
  for(const row of data.records)if(!Array.isArray(row)||row.length!==data.fields.length||row.some(value=>value!==null&&typeof value!=='string'&&typeof value!=='boolean'&&typeof value!=='number'))throw new TypeError('图表数据单元格必须为标量。')
  if(data.formattedRecords!==undefined&&(!Array.isArray(data.formattedRecords)||data.formattedRecords.length!==data.records.length||data.formattedRecords.some(row=>!Array.isArray(row)||row.length!==data.fields.length||row.some(value=>value!==null&&typeof value!=='string'))))throw new TypeError('图表显示文本与原始值维度不一致。')
  if (data.cells !== undefined) {
    if (!data.cells || typeof data.cells !== 'object' || Array.isArray(data.cells)) throw new TypeError('图表单元格设置无效。')
    for (const [key, cell] of Object.entries(data.cells)) {
      const match = /^(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(key)
      if (!match || Number(match[1]) > data.records.length || Number(match[2]) >= data.fields.length || !cell || typeof cell !== 'object'
        || Array.isArray(cell) || Object.keys(cell).some(field => !['numberFormat', 'formula', 'cachedDataType'].includes(field))
        || cell.numberFormat !== undefined && (typeof cell.numberFormat !== 'string' || !cell.numberFormat || cell.numberFormat.length > 4096)
        || cell.formula !== undefined && (typeof cell.formula !== 'string' || !cell.formula.startsWith('=') || cell.formula.length < 2 || cell.formula.length > 32768)
        || cell.cachedDataType !== undefined && (!cell.formula || !['string', 'number', 'boolean', 'error'].includes(cell.cachedDataType))) {
        throw new TypeError('图表单元格格式或公式无效。')
      }
    }
  }
  if(data.date1904!==undefined&&typeof data.date1904!=='boolean')throw new TypeError('图表日期系统无效。')
}
export function normalizeDocumentChartData(value:unknown):DocumentChartData{
  assertDocumentChartData(value)
  return JSON.parse(JSON.stringify(value)) as DocumentChartData
}
export function normalizeDocumentCharts(value:unknown,model?:DocumentModel):DocumentDrawingChartDTO[]{
  if(value===undefined)return [];assertSheetShapeJson(value);if(!Array.isArray(value)||value.length>10000)throw new RangeError('文档图表数量超过预算。')
  const ids=new Set<string>(),charts=value.map(raw=>{if(!raw||typeof raw!=='object'||Array.isArray(raw)||Object.keys(raw).some(key=>!['id','type','data','geometry','placement','title','subtitle','theme','palette','options','legend','categoryField','valueFields','seriesToCategory','xAxis','yAxis','revision','name','description','visible','selectable','metadata'].includes(key)))throw new TypeError('文档图表字段无效。')
    const chart=raw as DocumentDrawingChartDTO;if(typeof chart.id!=='string'||!chart.id.trim()||ids.has(chart.id)||chart.id.length>4096)throw new TypeError('文档图表身份无效。');ids.add(chart.id);resolveChartType(chart.type)
    for(const key of ['title','subtitle','name','description']as const)if(chart[key]!==undefined&&(typeof chart[key]!=='string'||chart[key]!.length>32768))throw new TypeError('文档图表文本无效。')
    if(chart.theme!==undefined)chartThemeName(chart.theme)
    for(const key of ['visible','selectable']as const)if(chart[key]!==undefined&&typeof chart[key]!=='boolean')throw new TypeError('文档图表状态无效。')
    const data=normalizeDocumentChartData(chart.data),field=(n:number)=>Number.isSafeInteger(n)&&n>=0&&n<data.fields.length
    if(!field(chart.categoryField)||!Array.isArray(chart.valueFields)||chart.valueFields.some(n=>!field(n))||new Set(chart.valueFields).size!==chart.valueFields.length||!Number.isSafeInteger(chart.revision)||chart.revision<0)throw new RangeError('文档图表字段绑定或版本无效。')
    if(chart.seriesToCategory!==undefined&&(!chart.seriesToCategory||typeof chart.seriesToCategory!=='object'||Array.isArray(chart.seriesToCategory)||Object.entries(chart.seriesToCategory).some(([key,values])=>!field(Number(key))||String(Number(key))!==key||!Array.isArray(values)||values.some(value=>!field(value))||new Set(values).size!==values.length)))throw new RangeError('文档图表系列类别映射无效。')
    if(!chart.legend||typeof chart.legend.visible!=='boolean'||!['top','bottom','left','right'].includes(chart.legend.position))throw new TypeError('图表图例无效。')
    validateChartAxis(chart.xAxis,'横轴');validateChartAxis(chart.yAxis,'纵轴');validateChartPalette(chart.palette);if(chart.options)validateChartOptions(chart.options)
    return {...JSON.parse(JSON.stringify(chart)) as DocumentDrawingChartDTO,data,geometry:normalizeDrawingAffineGeometry(chart.geometry),placement:normalizeDocumentShapePlacement(chart.placement)}})
  if(model){const atoms=documentChartPlaceholderIndex(model);for(const chart of charts){const point=atoms.get(chart.id);if(!point||point.paragraph.id!==chart.placement.anchor.paragraphId||point.run.id!==chart.placement.anchor.runId||!sameDocumentBlockHost(point.host,chart.placement.host))throw new RangeError('图表作者与真实文字锚点不一致。')}
    if([...atoms.keys()].some(id=>!ids.has(id)))throw new RangeError('图表占位缺少真实数据作者。')}
  return charts
}
export function documentChartPermissionTargets(model:DocumentModel,id:string):DocumentPermissionTarget[]{const chart=model.charts?.find(chart=>chart.id===id);return [{scope:'entity',id},...(chart?permissionTargetsForBlock(model,chart.placement.anchor.paragraphId):[])]}
export function reconcileDocumentChartsAfterTextEdit(before:DocumentModel,after:DocumentModel):void{
  if (!before.charts?.length && after.charts === undefined) {
    normalizeDocumentCharts([], after)
    return
  }
  const old=documentChartPlaceholderIndex(before),points=documentChartPlaceholderIndex(after),removed=new Set((before.charts??[]).filter(chart=>old.has(chart.id)&&!points.has(chart.id)).map(chart=>chart.id))
  after.charts=(after.charts??[]).filter(chart=>!removed.has(chart.id)).map(chart=>{const point=points.get(chart.id);if(!point)throw new RangeError('新增文档图表必须同时创建真实占位字符。');const {host:_host,...placement}=chart.placement;return {...chart,placement:{...placement,anchor:{paragraphId:point.paragraph.id,runId:point.run.id},...(point.host?{host:point.host}:{})}}})
  normalizeDocumentCharts(after.charts,after)
  reconcileDocumentDrawingOwners(before,after)
}
