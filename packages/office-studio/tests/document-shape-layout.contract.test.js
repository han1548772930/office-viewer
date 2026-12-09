// Deferred pure geometry/pagination/controller drafts; never executed in this phase.
import assert from 'node:assert/strict'
import {test} from 'vitest'
import {cloneModel} from '../src/domain/serialization.ts'
import {createParagraph,createTable,normalizeDocument,collapsedSelection} from '../src/features/document/model/document-model.ts'
import {executeDocumentCommand} from '../src/features/document/commands/document-commands.ts'
import {layoutDocument} from '../src/features/document/layout/document-layout.ts'
import {documentLayoutShapes,documentShapeLayoutContext} from '../src/features/document/layout/document-shape-layout.ts'
import {drawingAffineBounds,drawingAffinePoint} from '../src/domain/drawing-affine.ts'
import {captureDocumentShapeCanvasTarget,documentShapeCanvasTargetCurrent,documentShapeCanvasCommandMatchesTarget,documentShapeGestureGeometry,documentShapeGestureCommand,documentShapeCanvasHandles,documentShapeCanvasHandleAt} from '../src/features/document/controllers/document-shape-canvas.ts'
import {layoutSheetSmartArt} from '../src/features/sheet-shapes/sheet-smart-art.ts'
import {shapeFixture,insertShape,measurer} from './document-shape-fixture.js'
import {documentFreehandStrokeCommand,documentFreehandTouches} from '../src/features/document/controllers/document-freehand.ts'
import {documentDrawingAtPoint,documentDrawingCanvasObjects,documentDrawingHandleCursor} from '../src/features/document/controllers/document-drawing-canvas.ts'
import {isFreehandGeometry} from '../src/features/drawing-groups/freehand-stroke.ts'
test('rotation feedback and picking use the same bottom control at every zoom', () => {
  const shape = {geometry:{width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:20,f:30}}}
  for (const zoom of [50,100,200]) {
    const scale = zoom / 100, handle = documentShapeCanvasHandles(shape, zoom).find(point => point.kind === 'rotate')
    assert.equal(handle.x, 60)
    assert.equal((handle.y - 70) * scale, 41)
    assert.equal(documentShapeCanvasHandleAt(shape, handle.x + 8 / scale, handle.y, zoom), 'rotate')
    assert.equal(documentShapeCanvasHandleAt(shape, handle.x + 10 / scale, handle.y, zoom), undefined)
  }
})

test('drawing transform handles follow rotated and mirrored axes, not the text cursor', () => {
  const frame = (a,b,c,d) => ({width:60,height:20,matrix:{a,b,c,d,e:100,f:200}})
  assert.equal(documentDrawingHandleCursor(frame(1,0,0,1),'nw'), 'nwse-resize')
  assert.equal(documentDrawingHandleCursor(frame(0,1,-1,0),'nw'), 'nesw-resize')
  assert.equal(documentDrawingHandleCursor(frame(-1,0,0,1),'ne'), 'nwse-resize')
  assert.equal(documentDrawingHandleCursor(frame(1,0,0,1),'rotate'), 'move')
})
const wraps=['inline','wrapSquare','wrapTopAndBottom','behindText','inFrontOfText']

test('freehand uses the actual page and source anchor and only selects the ink path', () => {
  const model = shapeFixture(), selection = collapsedSelection({ blockId: 'body', offset: 2 })
  const page = layoutDocument(model, measurer).pages[0]
  const points = [{ x: page.x + 50, y: page.y + 120 }, { x: page.x + 130, y: page.y + 160 }]
  const command = documentFreehandStrokeCommand(points, { tool: 'highlighter', color: '#facc15', width: 8 }, page, selection.focus)
  executeDocumentCommand(model, selection, command)
  const [shape] = model.shapes
  assert.ok(isFreehandGeometry(shape.source))
  assert.equal(shape.shapeData.stroke.fill.opacity, 0.38)
  assert.equal(shape.placement.positionV.relativeFrom, 0)
  const layout = layoutDocument(model, measurer), [drawing] = documentLayoutShapes(layout)
  assert.equal(drawing.x, points[0].x - 4)
  assert.equal(drawing.y, points[0].y - 4)
  assert.equal(documentFreehandTouches(drawing, { x: page.x + 90, y: page.y + 100 }, { x: page.x + 90, y: page.y + 170 }, 2), true)
  assert.equal(documentFreehandTouches(drawing, { x: page.x + 60, y: page.y + 150 }, { x: page.x + 60, y: page.y + 150 }, 2), false)
  assert.equal(documentDrawingAtPoint(documentDrawingCanvasObjects(model, layout), points[0].x, points[0].y).ref.id, shape.id)
  executeDocumentCommand(model, selection, { id: 'doc.command.remove-shapes', shapeIds: [shape.id] })
  assert.equal(model.shapes.length, 0)
  assert.ok(!model.blocks[0].runs.some(run => run.text === '\uFFFC'))
})
test('inline shape reserves its actual rotated extent and baseline without becoming an image',()=>{const model=shapeFixture();insertShape(model,{width:80,height:40,rotation:90});const layout=layoutDocument(model,measurer),shape=documentLayoutShapes(layout)[0],glyph=shape.glyph;assert.ok(Math.abs(glyph.width-40)<1e-6);assert.ok(Math.abs(glyph.height-80)<1e-6);assert.ok(shape.line.height>=80);assert.equal(layout.images.length,0);assert.equal(glyph.imageAtom,undefined);assert.ok(shape.line.glyphs.filter(glyph=>!glyph.shapeAtom).every(other=>other.x>=shape.x+shape.width-1e-6))})
test('oversized inline drawing fits its host while retaining the original author geometry',()=>{const model=shapeFixture(),shape=insertShape(model,{width:1000,height:200});const original=cloneModel(shape.geometry),layout=layoutDocument(model,measurer),placed=documentLayoutShapes(layout)[0];assert.ok(placed.width<=440+1e-6);assert.deepEqual(model.shapes[0].geometry,original);assert.equal(placed.glyph.shapeAtom.box.scale,.44)})
test.each(wraps)('each %s source keeps its real source offset and host in final geometry',wrappingStyle=>{const model=shapeFixture();insertShape(model,{wrappingStyle,...(wrappingStyle==='inline'?{}:{position:{horizontalOffset:30,verticalOffset:20}})});const layout=layoutDocument(model,measurer),shape=documentLayoutShapes(layout)[0];assert.equal(shape.glyph.offset,0);assert.equal(shape.glyph.end,1);assert.equal(shape.shape.id,'shape');assert.equal(shape.page,0);if(wrappingStyle!=='inline'){assert.equal(shape.x,layout.pages[0].x+30);assert.ok(shape.placementOrigin);assert.equal(shape.y,shape.placementOrigin.y+20)}})
test('front and behind shapes keep text on the original physical line without consuming width',()=>{for(const wrappingStyle of ['behindText','inFrontOfText']){const model=shapeFixture();insertShape(model,{wrappingStyle,position:{horizontalOffset:50,verticalOffset:0},width:220,height:140});const layout=layoutDocument(model,measurer),shape=documentLayoutShapes(layout)[0],text=shape.line.glyphs.find(glyph=>!glyph.shapeAtom);assert.equal(shape.glyph.width,0);assert.equal(text.x,shape.line.x);assert.ok(shape.line.height<140)}})
test('square wrapping reflows around a floating shape while foreground placement does not',()=>{const square=shapeFixture();square.blocks[0].runs[0].text='Long paragraph '.repeat(40);insertShape(square,{wrappingStyle:'wrapSquare',position:{horizontalOffset:40,verticalOffset:0},width:180,height:140});const front=cloneModel(square);front.shapes[0].placement.wrappingStyle='inFrontOfText';const a=layoutDocument(square,measurer),b=layoutDocument(front,measurer);assert.ok(a.lines.length>b.lines.length);assert.ok(a.lines.some(line=>line.x>=a.pages[0].content.x+180-1e-6||line.y>=a.pages[0].content.y+140-1e-6))})
test('nested table cells measure the same inline shape and retain the real cell clip',()=>{const model=shapeFixture(),table=createTable(1,1),paragraph=table.rows[0].cells[0].blocks[0];model.blocks=[{...createParagraph(),id:'table',type:'table',runs:[],metadata:{table}}];executeDocumentCommand(model,collapsedSelection({blockId:'table',row:0,col:0,cellBlockId:paragraph.id,offset:0}),{id:'doc.command.insert-shape',shapeId:'cell-shape',shapeType:'ellipse',transform:{width:100,height:50},placement:{wrappingStyle:'inline',anchor:{paragraphId:paragraph.id}}});const placed=documentLayoutShapes(layoutDocument(model,measurer))[0];assert.equal(placed.line.tableCellId,table.rows[0].cells[0].id);assert.ok(placed.clip);assert.ok(placed.width<=placed.clip.width+1e-6)})
test('shape-only SmartArt conversion reserves a single group frame and preserves each child affine',()=>{const model=shapeFixture(),smartArt=layoutSheetSmartArt({version:1,viewport:{width:240,height:100},layout:{id:'process',category:'process'},direction:'ltr',rootNodeIds:['a','b'],nodes:{a:{id:'a',role:'node',childIds:[],text:{text:'A'}},b:{id:'b',role:'node',childIds:[],text:{text:'B'}}},presentationOrder:[],presentationShapes:{}});insertShape(model,{shapeType:'smartArt',width:240,height:100,shapeData:{version:1,smartArt}});executeDocumentCommand(model,collapsedSelection({blockId:'body',offset:0}),{id:'doc.command.convert-smart-art',shapeId:'shape',shapeIds:smartArt.presentationOrder.map((_id,index)=>'child-'+index)});const layout=layoutDocument(model,measurer),shapes=documentLayoutShapes(layout),atoms=layout.lines.flatMap(line=>line.glyphs).filter(glyph=>glyph.shapeAtom);assert.equal(atoms.filter(glyph=>glyph.width>0).length,1);assert.equal(shapes.length,smartArt.presentationOrder.length);assert.equal(new Set(shapes.map(shape=>shape.line.page)).size,1);assert.ok(shapes[0].x<shapes[1].x);assert.equal(documentShapeLayoutContext(model).shapeGroups.size,shapes.length)})
test('move gestures preserve the author placement baseline and commit the displayed new origin',()=>{const model=shapeFixture();insertShape(model,{wrappingStyle:'wrapSquare',position:{horizontalOffset:30,verticalOffset:15}});const layout=layoutDocument(model,measurer),shape=documentLayoutShapes(layout)[0],target=captureDocumentShapeCanvasTarget(model,'shape',collapsedSelection({blockId:'body',offset:0})),gesture={target,shape,start:{x:0,y:0},pointerId:1},geometry=documentShapeGestureGeometry(gesture,{x:23,y:17}),command=documentShapeGestureCommand(gesture,geometry);executeDocumentCommand(model,target.selection,command);const next=documentLayoutShapes(layoutDocument(model,measurer))[0];assert.ok(Math.abs(next.x-shape.x-23)<1e-6);assert.ok(Math.abs(next.y-shape.y-17)<1e-6)})
test('corner resize fixes the opposite affine corner under rotation and shear',()=>{const model=shapeFixture(),author=insertShape(model,{wrappingStyle:'inFrontOfText',rotation:27});author.geometry.matrix.c+=.2;const shape=documentLayoutShapes(layoutDocument(model,measurer))[0],handles=documentShapeCanvasHandles(shape,100),start=handles.find(handle=>handle.kind==='se'),target=captureDocumentShapeCanvasTarget(model,'shape',collapsedSelection({blockId:'body',offset:0})),gesture={target,shape,start,handle:'se',pointerId:1},next=documentShapeGestureGeometry(gesture,{x:start.x+35,y:start.y+20}),before=drawingAffinePoint(shape.geometry.matrix,0,0),after=drawingAffinePoint(next.matrix,0,0);assert.ok(Math.hypot(after.x-before.x,after.y-before.y)<1e-6);assert.ok(drawingAffineBounds(next).width>shape.width)})
test('rotation snapping changes orientation by a multiple of fifteen degrees',()=>{const model=shapeFixture();insertShape(model);const shape=documentLayoutShapes(layoutDocument(model,measurer))[0],start=documentShapeCanvasHandles(shape,100).find(handle=>handle.kind==='rotate'),target=captureDocumentShapeCanvasTarget(model,'shape',collapsedSelection({blockId:'body',offset:0})),geometry=documentShapeGestureGeometry({target,shape,start,handle:'rotate',pointerId:1},{x:start.x+43,y:start.y+22},true),angle=Math.atan2(geometry.matrix.b,geometry.matrix.a)*180/Math.PI;assert.ok(Math.abs(angle/15-Math.round(angle/15))<1e-6)})
test('a captured canvas operation rejects another host, source, selection or input generation',()=>{const model=shapeFixture();insertShape(model);const selection=collapsedSelection({blockId:'body',offset:0}),session={location:{kind:'body',selection},marks:{},modelRevision:1,generation:2,valid:true},target=captureDocumentShapeCanvasTarget(model,'shape',selection,undefined,session),current={source:model,model,selection,session,requireSession:true};assert.equal(documentShapeCanvasTargetCurrent(target,current),true);assert.equal(documentShapeCanvasTargetCurrent(target,{...current,source:cloneModel(model)}),false);assert.equal(documentShapeCanvasTargetCurrent(target,{...current,session:{...session,generation:3}}),false);assert.equal(documentShapeCanvasTargetCurrent(target,{...current,selection:collapsedSelection({blockId:'body',offset:1})}),false);assert.equal(documentShapeCanvasTargetCurrent(target,{...current,host:{kind:'note',noteKind:'footnote',noteId:'foreign'}}),false)})
test('a canvas request cannot substitute a different single or bulk shape target',()=>{const model=shapeFixture();insertShape(model);const target=captureDocumentShapeCanvasTarget(model,'shape',collapsedSelection({blockId:'body',offset:0}));assert.equal(documentShapeCanvasCommandMatchesTarget({target,command:{id:'doc.command.remove-shapes',shapeIds:['other']}}),false);assert.equal(documentShapeCanvasCommandMatchesTarget({target,command:{id:'doc.command.update-shape-data',shapeId:'other',patch:{name:'wrong'}}}),false);assert.equal(documentShapeCanvasCommandMatchesTarget({target,command:{id:'doc.command.remove-shapes',shapeIds:['shape']}}),true)})
