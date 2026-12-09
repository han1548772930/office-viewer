import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { drawingAffineBounds, drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { createParagraph, collapsedSelection, normalizeDocument } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentDrawingKeyAction, documentDrawingNudgeCommand } from '../src/features/document/controllers/document-drawing-keyboard.ts'
import { captureDocumentDrawingUiTarget, documentDrawingUiTargetCurrent } from '../src/features/document/controllers/document-drawing-interaction.ts'
import { documentDrawingCanvasObjects, documentDrawingGroupCommand, documentDrawingAtPoint } from '../src/features/document/controllers/document-drawing-canvas.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentImageEntries } from '../src/features/document/images/document-image-model.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { documentFromPublicInput } from '../src/api/document-input.ts'
import { shapeFixture, insertShape, openShapes, persistent, measurer } from './document-shape-fixture.js'

// Deferred real command/owner contracts. No type checker, test or browser ran for this draft.
const permission={documentId:'shape-contract',userId:'editor'},selection=collapsedSelection({blockId:'body',offset:0}),
  refs=[{kind:'shape',id:'shape'},{kind:'chart',id:'chart'},{kind:'image',id:'image'}],near=(actual,expected)=>assert.ok(Math.abs(actual-expected)<1e-7,`${actual} != ${expected}`)
const key=(value,extra={})=>({key:value,ctrlKey:false,metaKey:false,shiftKey:false,altKey:false,defaultPrevented:false,isComposing:false,keyCode:0,...extra})
function source(inline=false){
  const model=shapeFixture()
  insertShape(model,{wrappingStyle:'inFrontOfText',position:{horizontalOffset:40,verticalOffset:160,verticalRelativeFrom:0}})
  executeDocumentCommand(model,selection,{id:'doc.command.insert-chart',chart:{id:'chart',type:'bar',title:'Author chart',revision:0,
    categoryField:0,valueFields:[1],legend:{visible:true,position:'bottom'},data:{fields:['Category','Value'],records:[['A',12],['B',24]]},
    geometry:drawingAffineFromFrame({left:0,top:0,width:160,height:110}),placement:{wrappingStyle:inline?'inline':'inFrontOfText',
      anchor:{paragraphId:'body',position:'offset',offset:1},...(!inline?{positionH:{relativeFrom:0,posOffset:180},positionV:{relativeFrom:0,posOffset:200}}:{})}}},permission)
  model.blocks.push({...createParagraph(),id:'image',type:'image',runs:[],metadata:{image:{src:'data:image/png;base64,AA==',alt:'Author image',width:80,height:50,
    wrappingStyle:'inFrontOfText',positionH:{relativeFrom:0,posOffset:370},positionV:{relativeFrom:0,posOffset:340},crop:{top:0,right:.1,bottom:0,left:0},flipX:true}}})
  return normalizeDocument(model)
}
function physical(model){const layout=layoutDocument(model,measurer);return {layout,objects:documentDrawingCanvasObjects(model,layout)}}
function nudge(model,picked=refs,x=2,y=0,frame=physical(model)){return documentDrawingNudgeCommand(model,frame.layout,frame.objects,picked,x,y)}
function positions(model){return [model.shapes[0].placement,model.charts[0].placement,documentImageEntries(model)[0].image].map(value=>({h:value.positionH,v:value.positionV}))}

test.each([['ArrowLeft',-2,0],['ArrowRight',2,0],['ArrowUp',0,-2],['ArrowDown',0,2]])('Docs %s uses fixed Univer two-unit movement while retaining Shift ten-unit extension',(value,x,y)=>{
  assert.deepEqual(documentDrawingKeyAction(key(value)),{kind:'move',x,y})
  assert.deepEqual(documentDrawingKeyAction(key(value,{shiftKey:true})),{kind:'move',x:x*5,y:y*5})
})
test('consumed and composing keys never acquire an object command, while modified destructive/navigation keys cannot fall into body editing',()=>{
  for(const extra of [{defaultPrevented:true},{isComposing:true},{keyCode:229}])assert.equal(documentDrawingKeyAction(key('Delete',extra)),undefined)
  for(const value of ['Delete','Backspace','Enter','ArrowRight','Home','End'])for(const extra of [{ctrlKey:true},{metaKey:true},{altKey:true}])
    assert.deepEqual(documentDrawingKeyAction(key(value,extra)),{kind:'blocked'})
  assert.deepEqual(documentDrawingKeyAction(key('g',{metaKey:true})),{kind:'group'})
  assert.deepEqual(documentDrawingKeyAction(key('g',{metaKey:true,shiftKey:true})),{kind:'ungroup'})
  assert.equal(documentDrawingKeyAction(key('g',{ctrlKey:true,altKey:true})),undefined)
  assert.deepEqual(documentDrawingKeyAction(key('Escape')),{kind:'escape'})
})
test('mixed floating object movement updates one axis without rewriting author geometry, crop or anchors and uses current author offsets during key repeat',()=>{
  const model=source(),before=cloneModel(model),frame=physical(model),command=nudge(model,refs,2,0,frame)
  assert.equal(command.positions.length,3)
  executeDocumentCommand(model,selection,command,permission)
  executeDocumentCommand(model,selection,nudge(model,refs,2,0,frame),permission)
  for(let index=0;index<3;index++){near(positions(model)[index].h.posOffset,positions(before)[index].h.posOffset+4);assert.deepEqual(positions(model)[index].v,positions(before)[index].v)}
  assert.deepEqual(model.shapes[0].geometry,before.shapes[0].geometry);assert.deepEqual(model.charts[0].geometry,before.charts[0].geometry)
  assert.deepEqual(documentImageEntries(model)[0].image.crop,documentImageEntries(before)[0].image.crop)
  assert.deepEqual(model.shapes[0].placement.anchor,before.shapes[0].placement.anchor);assert.deepEqual(model.charts[0].placement.anchor,before.charts[0].placement.anchor)
  const after=physical(model)
  for(const object of frame.objects){const moved=after.objects.find(item=>item.ref.kind===object.ref.kind&&item.ref.id===object.ref.id);near(drawingAffineBounds(moved.geometry).left,drawingAffineBounds(object.geometry).left+4)}
})
test('alignment resolves from the real page only on the moved axis and retains the orthogonal percent/relative placement',()=>{
  const model=source(),shape=model.shapes[0]
  shape.placement.positionH={relativeFrom:3,align:0};shape.placement.positionV={relativeFrom:3,percent:35}
  const frame=physical(model),object=frame.objects.find(item=>item.ref.kind==='shape'),command=nudge(model,[refs[0]],-2,0,frame)
  assert.deepEqual(command.positions[0].positionH,{relativeFrom:0,posOffset:drawingAffineBounds(object.geometry).left-frame.layout.pages[object.page].x-2})
  assert.equal(command.positions[0].positionV,undefined)
  executeDocumentCommand(model,selection,command,permission);assert.deepEqual(model.shapes[0].placement.positionV,{relativeFrom:3,percent:35})
})
test('inline members remain in flow and are omitted from mixed movement; an inline-only selection has no content transaction',()=>{
  const model=source(true),before=cloneModel(model.charts[0]),command=nudge(model)
  assert.deepEqual(command.selection,[refs[0],refs[2]])
  executeDocumentCommand(model,selection,command,permission);assert.deepEqual(model.charts[0],before)
  assert.equal(nudge(model,[refs[1]]),undefined)
})
test('a grouped author moves its real group position without changing any member affine geometry or anchors',()=>{
  const model=source(),frame=physical(model),group=documentDrawingGroupCommand(model,frame.layout,frame.objects,[...refs])
  group.groupId='group';executeDocumentCommand(model,selection,group,permission)
  const before=cloneModel(model),picked=[{kind:'group',id:'group'}]
  executeDocumentCommand(model,selection,nudge(model,picked,0,-2),permission)
  near(model.drawingState.groups[0].placement.positionV.posOffset,before.drawingState.groups[0].placement.positionV.posOffset-2)
  assert.deepEqual(model.shapes[0].geometry,before.shapes[0].geometry);assert.deepEqual(model.charts[0].geometry,before.charts[0].geometry)
  assert.deepEqual(documentImageEntries(model)[0].image.drawingGeometry,documentImageEntries(before)[0].image.drawingGeometry)
  assert.deepEqual(model.drawingState.groups[0].frame,before.drawingState.groups[0].frame)
})
test.each(['permission','missing','duplicate','foreign','invalid-axis','inline'])('a %s failure rejects all mixed position changes atomically',reason=>{
  const model=source(),command=nudge(model)
  if(reason==='permission')model.permissionRules=[{id:'no-image-edit',scope:'entity',targetId:'image',action:'edit',effect:'deny',userIds:[]}]
  else if(reason==='missing')command.positions.pop()
  else if(reason==='duplicate')command.positions[1]=cloneModel(command.positions[0])
  else if(reason==='foreign')command.positions[0].ref={kind:'shape',id:'other'}
  else if(reason==='invalid-axis')command.positions[0].positionH={relativeFrom:0,posOffset:100001}
  else {model.charts[0].placement.wrappingStyle='inline';delete model.charts[0].placement.positionH;delete model.charts[0].placement.positionV}
  const before=cloneModel(model);assert.throws(()=>executeDocumentCommand(model,selection,command,permission));assert.deepEqual(model,before)
})
test('mixed movement uses one reversible public history transaction and keeps the same physical result after snapshot reopening',context=>{
  const {studio,document}=openShapes(context,source()),before=cloneModel(document.getModel()),command=nudge(before)
  const result=document.executeCommand(command,selection);assert.equal(result.changed,true)
  assert.equal(studio.editor.history.units[document.id].undo.length,1)
  const after=cloneModel(document.getModel());document.undo();assert.deepEqual(persistent(document.getModel()),persistent(before))
  document.redo();assert.deepEqual(positions(document.getModel()),positions(after))
  const reopened=documentFromPublicInput(documentToPublicSnapshot(document.getModel()),createBlankDocument())
  assert.deepEqual(positions(reopened),positions(after));assert.deepEqual(reopened.charts[0].geometry,after.charts[0].geometry)
})
test('the existing transform-only Facade contract keeps updating geometry without optional keyboard positions',()=>{
  const model=source(),before=cloneModel(model.shapes[0]),command={id:'doc.command.transform-drawings',selection:[refs[0]],transform:{a:1,b:0,c:0,d:1,e:11,f:-3}}
  executeDocumentCommand(model,selection,command,permission)
  near(model.shapes[0].geometry.matrix.e,before.geometry.matrix.e+11);near(model.shapes[0].geometry.matrix.f,before.geometry.matrix.f-3)
  assert.deepEqual(model.shapes[0].placement,before.placement)
})
test('missing physical objects/pages and grouped children are rejected before keyboard command publication',()=>{
  const model=source(),frame=physical(model)
  assert.throws(()=>nudge(model,[refs[0]],2,0,{...frame,objects:[]}))
  assert.throws(()=>nudge(model,[refs[0]],2,0,{...frame,layout:{...frame.layout,pages:[]}}))
  assert.throws(()=>nudge(model,[refs[0]],2,0,{...frame,objects:frame.objects.map(object=>({...object,groupId:'parent'}))}))
})
test('object context picking skips members, respects drawing order and clips physical content',()=>{
  const geometry=drawingAffineFromFrame({left:10,top:10,width:100,height:70}),base={geometry,page:0,x:10,y:10,width:100,height:70},
    shape={...base,ref:{kind:'shape',id:'shape'},groupId:'group'},group={...base,ref:{kind:'group',id:'group'},clip:{x:10,y:10,width:50,height:70}}
  assert.equal(documentDrawingAtPoint([group,shape],30,30),group)
  assert.equal(documentDrawingAtPoint([group,shape],90,30),undefined)
  assert.equal(documentDrawingAtPoint([{...group,selectable:false},shape],30,30),undefined)
})
test('menu/toolbar target leases reject a different instance, user, source, input session, selection and host',()=>{
  const model=source(),owner={},session={valid:true,generation:4,modelRevision:7,marks:{},location:{kind:'body',selection}},
    target=captureDocumentDrawingUiTarget(owner,model,refs,selection,'editor',undefined,session),current={owner,source:model,refs,selection,userId:'editor',session,requireSession:true}
  assert.equal(documentDrawingUiTargetCurrent(target,current),true)
  for(const patch of [{owner:{}},{source:cloneModel(model)},{userId:'other'},{refs:[refs[0]]},{selection:collapsedSelection({blockId:'body',offset:1})},
    {host:{kind:'note',noteKind:'footnote',noteId:'note'}},{disabled:true},{session:undefined},
    {session:{...session,generation:5}},{session:{...session,modelRevision:8}},{session:{...session,valid:false}}])
    assert.equal(documentDrawingUiTargetCurrent(target,{...current,...patch}),false)
  assert.deepEqual(target.refs,refs);assert.notEqual(target.refs,refs)
})
