import { ArrowDown, ArrowUp, ChevronsDown, ChevronsUp, Layers, Palette, Settings2, Shapes, SquareMousePointer } from 'lucide-vue-next'
import type { RibbonItem, RibbonTab } from '../../platform/ribbon/ribbon-schema'
import type { DocumentDrawingShapeDTO, DocumentDrawingWrappingStyle } from '../../domain/document-shapes'
import { DOCUMENT_SHAPE_UI_COMMANDS as UI } from '../../api/document-shape-editors'
import SheetShapePicker from '../spreadsheet/SheetShapePicker.vue'
import SheetShapeRibbonControl from '../spreadsheet/SheetShapeRibbonControl.vue'

export interface DocumentShapeRibbonState { editable: boolean; canInsert: boolean; shape?: DocumentDrawingShapeDTO; toolbarVisible: boolean }
export function documentShapeInsertRibbonItem(editable: boolean): RibbonItem { return {id:UI.insert,type:'menu',title:'形状',icon:Shapes,order:3,disabled:!editable,
  popupComponent:SheetShapePicker,popupCommandId:UI.insert,gridLayout:{row:2,column:2}} }
export function documentShapeObjectRibbonItem(): RibbonItem { return {id:UI.objects,commandId:UI.objects,type:'button',title:'对象列表',icon:Layers,order:1,showLabel:true,
  gridLayout:{row:1,column:2,rowSpan:2,showLabel:true}} }
export function documentShapeWrapPlacement(shape: DocumentDrawingShapeDTO,wrap: DocumentDrawingWrappingStyle): DocumentDrawingShapeDTO['placement'] {
  const {positionH,positionV,...placement}=shape.placement
  return {...placement,wrappingStyle:wrap,...(wrap==='inline'?{}:{positionH:positionH??{relativeFrom:0,posOffset:0},positionV:positionV??{relativeFrom:1,posOffset:0}})}
}
export function createDocumentShapeRibbon(state: DocumentShapeRibbonState): RibbonTab {
  const shape=state.shape,params=shape?{shapeId:shape.id}:{},ids={update:'doc.command.update-shape-data',quickStyle:UI.quick,text:UI.textPatch},
    button=(id:string,title:string,icon:RibbonItem['icon'],row:number,column:number,extra:Partial<RibbonItem>={}):RibbonItem=>({id,commandId:id,type:'button',title,icon,params,disabled:!state.editable,gridLayout:{row,column},...extra}),
    control=(id:string,mode:'style'|'text'|'formula'):RibbonItem=>({id,type:'button',title:mode==='style'?'形状样式':mode==='text'?'文字':'公式',inlineComponent:SheetShapeRibbonControl,
      popupProps:{mode,shape,commandIds:ids,disabled:!state.editable},disabled:!state.editable,gridLayout:{row:1,column:1,rowSpan:2}}),
    arrange=(value:'forward'|'backward'|'front'|'back',title:string,icon:RibbonItem['icon'],row:number,column:number)=>button(`docs-shape-ui.ribbon.shape-format.arrange-${value}`,title,icon,row,column,
      {commandId:'doc.command.arrange-shapes',params:{shapeIds:shape?[shape.id]:[],arrange:value}})
  return {id:'docs-shape-ui.ribbon.shape-format',title:'形状格式',order:100,contextual:true,hidden:!shape,groups:[
    {id:'doc-shape-quick',order:0,title:'形状',items:[
      {id:UI.quick,type:'menu',title:'快速样式',icon:Palette,disabled:!state.editable,gridLayout:{row:1,column:1,showLabel:true},popupComponent:SheetShapeRibbonControl,popupProps:{mode:'quick',shape,commandIds:ids,disabled:!state.editable}},
      {id:UI.changeType,type:'menu',title:'更改形状',icon:Shapes,hidden:!!shape?.shapeData?.connector,disabled:!state.editable,gridLayout:{row:2,column:1,showLabel:true},popupComponent:SheetShapePicker,popupCommandId:UI.changeType,popupProps:{excludeLines:true}},
    ]},
    {id:'doc-shape-style',order:1,title:'样式',items:[control('docs-shape-ui.ribbon.shape-format.style-control','style')]},
    {id:'doc-shape-text',order:2,title:'文字',items:[control('docs-shape-ui.ribbon.shape-format.text-control','text')]},
    {id:'doc-shape-arrange',order:3,title:'排列',items:[
      {id:'docs-shape-ui.ribbon.shape-format.wrapping-style',commandId:'doc.command.update-shape-placement',type:'select',title:'文字环绕',value:shape?.placement.wrappingStyle,disabled:!state.editable,
        options:[{value:'inline',label:'嵌入型'},{value:'wrapSquare',label:'四周型'},{value:'wrapTopAndBottom',label:'上下型'},{value:'behindText',label:'衬于文字下方'},{value:'inFrontOfText',label:'浮于文字上方'}],
        valueParams:value=>({...params,...(shape?{placement:documentShapeWrapPlacement(shape,value as DocumentDrawingWrappingStyle)}:{})}),gridLayout:{row:1,column:1,rowSpan:2,columnSpan:2,showLabel:true}},
      arrange('forward','前移一层',ArrowUp,1,3),arrange('backward','后移一层',ArrowDown,2,3),arrange('front','置于顶层',ChevronsUp,1,4),arrange('back','置于底层',ChevronsDown,2,4),
    ]},
    {id:'doc-shape-formula',order:4,title:'公式',hidden:!shape?.shapeData?.formulaBinding,items:[control('docs-shape-ui.ribbon.shape-format.formula-control','formula')]},
    {id:'doc-shape-advanced',order:5,title:'高级',items:[button(UI.format,'设置格式',Settings2,1,1,{showLabel:true}),button(UI.floating,'浮动工具栏',SquareMousePointer,2,1,{activated:state.toolbarVisible,showLabel:true})]},
  ]}
}
