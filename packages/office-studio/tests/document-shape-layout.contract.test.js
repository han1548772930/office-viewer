// Deferred pure geometry/pagination/controller drafts; never executed in this phase.
import assert from 'node:assert/strict'
import {test} from 'vitest'
import {cloneModel} from '../src/domain/serialization.ts'
import {createParagraph,createTable,normalizeDocument,collapsedSelection} from '../src/features/document/model/document-model.ts'
import {executeDocumentCommand} from '../src/features/document/commands/document-commands.ts'
import {layoutDocument} from '../src/features/document/layout/document-layout.ts'
import {documentLayoutShapes,documentShapeLayoutContext} from '../src/features/document/layout/document-shape-layout.ts'
import {drawingAffineBounds,drawingAffinePoint} from '../src/domain/drawing-affine.ts'
import {captureDocumentShapeCanvasTarget,documentShapeCanvasTargetCurrent,documentShapeCanvasCommandMatchesTarget,documentShapeGestureGeometry,documentShapeGestureCommand,documentShapeCanvasHandles,documentShapeCanvasHandleAt,documentShapeCanvasControlAt,documentShapeCanvasControlPolygon,documentShapeCanvasTransformer,documentShapeTransformGeometry,documentShapePointerGeometry} from '../src/features/document/controllers/document-shape-canvas.ts'
import {DocumentDrawingControlOwner} from '../src/features/document/controllers/document-drawing-controls.ts'
import {sceneFromDocument,sceneOffset} from '../src/features/document/rendering/document-scene.ts'
import {layoutSheetSmartArt} from '../src/features/sheet-shapes/sheet-smart-art.ts'
import {shapeFixture,insertShape,measurer} from './document-shape-fixture.js'
import {documentFreehandStrokeCommand,documentFreehandTouches} from '../src/features/document/controllers/document-freehand.ts'
import {documentDrawingAtPoint,documentDrawingCanvasObjects,documentDrawingHandleCursor,documentDrawingGestureGeometry} from '../src/features/document/controllers/document-drawing-canvas.ts'
import {isFreehandGeometry} from '../src/features/drawing-groups/freehand-stroke.ts'
test('rotation feedback and picking use the same bottom control at every zoom', () => {
  const shape = {geometry:{width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:20,f:30}}}
  for (const zoom of [50,100,200]) {
    const scale = zoom / 100, handle = documentShapeCanvasHandles(shape, zoom).find(point => point.kind === 'rotate')
    assert.equal(handle.x, 60-.5/scale)
    assert.equal((handle.y - 70) * scale, 40.5)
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
  assert.equal(documentDrawingHandleCursor(frame(1,0,0,1),'n'), 'ns-resize')
  assert.equal(documentDrawingHandleCursor(frame(0,1,-1,0),'e'), 'ns-resize')
  assert.equal(documentDrawingHandleCursor(frame(-1,0,0,1),'w'), 'ew-resize')
})

test('all eight rounded resize controls keep screen dimensions and exact picking when zoomed and rotated', () => {
  const shape = {geometry:{width:80,height:40,matrix:{a:0,b:1,c:-1,d:0,e:100,f:200}}}
  for (const zoom of [50,100,200]) {
    const scale=zoom/100, controls=documentShapeCanvasHandles(shape,zoom)
    assert.equal(controls.length,9)
    const north=controls.find(control=>control.kind==='n'),east=controls.find(control=>control.kind==='e'),corner=controls.find(control=>control.kind==='nw')
    assert.equal(north.width*scale,16);assert.equal(north.height*scale,5);assert.equal(east.width*scale,5);assert.equal(east.height*scale,16)
    assert.equal(corner.width*scale,8);assert.equal(corner.radius*scale,4)
    assert.equal(documentShapeCanvasHandleAt(shape,north.x,north.y+7/scale,zoom),'n')
    assert.equal(documentShapeCanvasHandleAt(shape,north.x+4/scale,north.y,zoom),undefined)
    assert.equal(documentShapeCanvasHandleAt(shape,corner.x+4/scale,corner.y+4/scale,zoom),'nw')
    assert.equal(documentShapeCanvasHandleAt(shape,corner.x+4.8/scale,corner.y+4.8/scale,zoom),undefined)
    const polygon=documentShapeCanvasControlPolygon(north)
    assert.ok(Math.abs((Math.max(...polygon.map(point=>point.x))-Math.min(...polygon.map(point=>point.x)))*scale-5)<1e-8)
    assert.ok(Math.abs((Math.max(...polygon.map(point=>point.y))-Math.min(...polygon.map(point=>point.y)))*scale-16)<1e-8)
  }
})

test('rotation mouse picking includes the inherited rectangular stroke bounds while icon and ring keep their separate stroke offsets', () => {
  for (const [a,b,c,d,iconX,iconY] of [[1,0,0,1,-.125,-.125],[0,1,-1,0,.125,-.125],[-1,0,0,1,.125,-.125]]) for (const zoom of [50,100,200]) {
    const shape={geometry:{width:80,height:40,matrix:{a,b,c,d,e:150,f:150}}},scale=zoom/100,controls=documentShapeCanvasHandles(shape,zoom),
      rotate=controls.find(control=>control.kind==='rotate'),cosine=Math.cos(rotate.angle),sine=Math.sin(rotate.angle),
      at=(x,y)=>({x:rotate.x+(x*cosine-y*sine)/scale,y:rotate.y+(x*sine+y*cosine)/scale})
    const inside=at(9.25,9.25),outside=at(9.51,0)
    assert.equal(documentShapeCanvasControlAt(controls,inside.x,inside.y,zoom)?.kind,'rotate')
    assert.equal(documentShapeCanvasControlAt(controls,outside.x,outside.y,zoom),undefined)
    assert.ok(Math.abs((rotate.icon.x-rotate.x)*scale-iconX)<1e-8)
    assert.ok(Math.abs((rotate.icon.y-rotate.y)*scale-iconY)<1e-8)
    assert.equal(rotate.icon.angle,rotate.angle)
  }
})

test('side resizing fixes the complete opposite edge and never changes the perpendicular axis', () => {
  const geometry={width:80,height:40,matrix:{a:.8,b:.6,c:-.4,d:1,e:100,f:200}},start=drawingAffinePoint(geometry.matrix,82,25),next=drawingAffinePoint(geometry.matrix,92,25)
  const result=documentShapeTransformGeometry(geometry,start,next,'e',true)
  for(const y of [0,20,40]) assert.deepEqual(drawingAffinePoint(result.matrix,0,y),drawingAffinePoint(geometry.matrix,0,y))
  assert.equal(result.matrix.c,geometry.matrix.c);assert.equal(result.matrix.d,geometry.matrix.d)
  assert.ok(Math.abs(result.matrix.a/geometry.matrix.a-1.125)<1e-8)
  assert.deepEqual(documentDrawingGestureGeometry(geometry,start,next,'e',true),result)
})

test('pressing outside a corner center preserves resize displacement and does not change author input', () => {
  const geometry={width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:20,f:30}},before=cloneModel(geometry),start={x:104,y:72},next={x:112,y:76}
  const result=documentShapeTransformGeometry(geometry,start,next,'se')
  assert.ok(Math.abs(result.matrix.a-1.1)<1e-8);assert.ok(Math.abs(result.matrix.d-1.1)<1e-8)
  assert.equal(result.matrix.e,20);assert.equal(result.matrix.f,30);assert.deepEqual(geometry,before)
  assert.deepEqual(documentShapeTransformGeometry(geometry,start,start,'se'),geometry)
})

test('Canvas corner policy follows both fixed ratio branches while explicit transforms and Group-style sizing retain free axes', () => {
  const geometry={width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:100,f:100}},start={x:184,y:144},before=cloneModel(geometry)
  for (const [handle,dx,dy,ratio] of [['nw',8,0,.9],['se',8,0,1.1],['ne',8,-4,1.1],['sw',-8,4,1.1]]) {
    const next={x:start.x+dx,y:start.y+dy},changed=documentShapePointerGeometry(geometry,start,next,handle),
      fixed={x:handle.includes('w')?80:0,y:handle.includes('n')?40:0}
    assert.ok(Math.abs(changed.matrix.a-ratio)<1e-8);assert.ok(Math.abs(changed.matrix.d-ratio)<1e-8)
    assert.deepEqual(drawingAffinePoint(changed.matrix,fixed.x,fixed.y),drawingAffinePoint(geometry.matrix,fixed.x,fixed.y))
  }
  const point={x:start.x+16,y:start.y+2},free=documentShapePointerGeometry(geometry,start,point,'se',false),explicit=documentShapeTransformGeometry(geometry,start,point,'se')
  assert.deepEqual(free,explicit);assert.ok(Math.abs(free.matrix.a-1.2)<1e-8);assert.ok(Math.abs(free.matrix.d-1.05)<1e-8)
  assert.deepEqual(documentShapePointerGeometry(geometry,start,start,'se'),geometry)
  assert.deepEqual(geometry,before)
})

test('Canvas resize minimum is twenty document pixels along the displayed axes and preserves reflected shear', () => {
  const geometry={width:80,height:40,matrix:{a:-2,b:0,c:.3,d:1.5,e:250,f:100}},start=drawingAffinePoint(geometry.matrix,80,40)
  for(const handle of ['e','s','se']){
    const next=drawingAffinePoint(geometry.matrix,handle==='s'?80:-100,handle==='e'?40:-100),changed=documentShapePointerGeometry(geometry,start,next,handle,false),m=changed.matrix
    assert.ok(m.a*m.d-m.b*m.c<0)
    assert.ok(Math.abs(geometry.width*Math.hypot(m.a,m.b)-(handle==='s'?160:20))<1e-8)
    assert.ok(Math.abs(geometry.height*Math.hypot(m.c,m.d)-(handle==='e'?40*Math.hypot(.3,1.5):20))<1e-8)
    assert.equal(m.e,geometry.matrix.e);assert.equal(m.f,geometry.matrix.f)
  }
})

test('outline paths and resize centers keep fixed screen spacing on scaled, rotated and mirrored frames', () => {
  for (const [a,b,c,d] of [[1,0,0,1],[0,2,-3,0],[-2,0,0,3]]) for (const zoom of [50,100,200]) {
    const shape={geometry:{width:80,height:40,matrix:{a,b,c,d,e:100,f:120}}},scale=zoom/100,transformer=documentShapeCanvasTransformer(shape,zoom),
      origin=drawingAffinePoint(shape.geometry.matrix,0,0),far=drawingAffinePoint(shape.geometry.matrix,80,40),axisX={x:a/Math.hypot(a,b),y:b/Math.hypot(a,b)},axisY={x:c/Math.hypot(c,d),y:d/Math.hypot(c,d)},
      near=transformer.outline[0],last=transformer.outline[2],nw=transformer.controls.find(control=>control.kind==='nw')
    assert.ok(Math.abs((near.x-origin.x)*scale+3.5*(axisX.x+axisY.x))<1e-8)
    assert.ok(Math.abs((near.y-origin.y)*scale+3.5*(axisX.y+axisY.y))<1e-8)
    assert.ok(Math.abs((last.x-far.x)*scale-2.5*(axisX.x+axisY.x))<1e-8)
    assert.ok(Math.abs((last.y-far.y)*scale-2.5*(axisX.y+axisY.y))<1e-8)
    assert.ok(Math.abs((nw.x-origin.x)*scale+3.75*(axisX.x+axisY.x))<1e-8)
    assert.ok(Math.abs((nw.y-origin.y)*scale+3.75*(axisX.y+axisY.y))<1e-8)
  }
})

test('tiny frames retain all anchors, mouse overlaps follow reverse drawing order, and touch chooses the nearest control', () => {
  const shape={geometry:{width:1,height:1,matrix:{a:1,b:0,c:0,d:1,e:100,f:100}}},controls=documentShapeCanvasHandles(shape,100),south=controls.find(control=>control.kind==='s')
  assert.deepEqual(controls.filter(control=>control.kind!=='rotate').map(control=>control.kind),['nw','n','ne','w','e','sw','s','se'])
  assert.equal(documentShapeCanvasControlAt(controls,south.x,south.y,100)?.kind,'se')
  assert.equal(documentShapeCanvasControlAt(controls,south.x,south.y,100,'touch')?.kind,'s')
  const shape2={geometry:{width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:100,f:100}}},wide=documentShapeCanvasHandles(shape2,100),east=wide.find(control=>control.kind==='e')
  assert.equal(documentShapeCanvasControlAt(wide,east.x+20,east.y,100),undefined)
  assert.equal(documentShapeCanvasControlAt(wide,east.x+20,east.y,100,'touch')?.kind,'e')
  assert.equal(documentShapeCanvasControlAt(wide,east.x+23,east.y,100,'touch'),undefined)
})

test('viewport rotation placement shortens, swaps sides and hides unreachable controls without stale hit regions', () => {
  const view={bounds:{left:0,top:0,right:300,bottom:300},offset:{x:0,y:0}},geometry={width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:100,f:200}},
    shortened=documentShapeCanvasTransformer({geometry},100,view),control=shortened.controls.find(control=>control.kind==='rotate')
  assert.equal(shortened.rotationSide,'bottom');assert.equal(control.y,269.5);assert.ok(control.stem)
  assert.ok(control.x-22>=8&&control.x+22<=292&&control.y-22>=8&&control.y+22<=292)
  const rotated={geometry:{width:80,height:40,matrix:{a:0,b:1,c:-1,d:0,e:90,f:100}}},placed=documentShapeCanvasTransformer(rotated,100,view),handle=placed.controls.find(control=>control.kind==='rotate'),old=documentShapeCanvasHandles(rotated,100).find(control=>control.kind==='rotate')
  assert.equal(placed.rotationSide,'top');assert.ok(handle.stem)
  assert.equal(documentShapeCanvasControlAt(placed.controls,handle.x,handle.y,100)?.kind,'rotate')
  assert.equal(documentShapeCanvasHandleAt(rotated,handle.x,handle.y,100,view),'rotate')
  assert.equal(documentShapeCanvasControlAt(placed.controls,old.x,old.y,100),undefined)
  const narrow=documentShapeCanvasTransformer({geometry:{...geometry,width:20,matrix:{...geometry.matrix,e:5,f:100}}},100,{...view,bounds:{left:0,top:0,right:50,bottom:300}}),offscreen=documentShapeCanvasTransformer({geometry:{...geometry,matrix:{...geometry.matrix,e:500}}},100,view)
  assert.equal(narrow.controls.some(control=>control.kind==='rotate'),false)
  assert.equal(offscreen.controls.some(control=>control.kind==='rotate'),false)
  assert.equal(offscreen.controls.length,8)
})

test('rotation fallback avoids artwork collisions and connects its displayed inset control to the frame', () => {
  const obstacles=[{x:140,y:191,radius:30},{x:140,y:69,radius:30}],view={bounds:{left:0,top:0,right:300,bottom:300},offset:{x:0,y:0},obstacles},
    shape={geometry:{width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:100,f:110}}},transformer=documentShapeCanvasTransformer(shape,100,view),handle=transformer.controls.find(control=>control.kind==='rotate')
  assert.equal(transformer.rotationSide,'inset');assert.ok(handle.stem)
  assert.ok(obstacles.every(obstacle=>Math.hypot(handle.x+.5-obstacle.x,handle.y+.5-obstacle.y)>=10+obstacle.radius+4-1e-8))
  assert.equal(documentShapeCanvasControlAt(transformer.controls,handle.x,handle.y,100)?.kind,'rotate')
  assert.ok(Math.abs(Math.hypot(handle.x+.5-handle.stem.x2,handle.y+.5-handle.stem.y2)-9)<1e-8)
})

test('editor-owned rotation sides keep return hysteresis and release it on deselection or disposal', () => {
  const owner=new DocumentDrawingControlOwner(),view={bounds:{left:0,top:0,right:300,bottom:300},offset:{x:0,y:0}},
    target=y=>({key:'shape:one',handles:true,geometry:{width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:100,f:y}}}),
    prepare=y=>owner.prepare([target(y)],100,view).get('shape:one')
  assert.equal(prepare(230).rotationSide,'top')
  assert.equal(prepare(187).rotationSide,'top')
  assert.equal(prepare(177).rotationSide,'bottom')
  assert.equal(prepare(230).rotationSide,'top')
  owner.prepare([],100,view)
  assert.equal(prepare(187).rotationSide,'bottom')
  prepare(230);owner.clear()
  assert.equal(prepare(187).rotationSide,'bottom')
})

test('Canvas scene consumes the same adjusted preview controls and outline used by pointer picking', () => {
  const model=shapeFixture();insertShape(model)
  const layout=layoutDocument(model,measurer),shape=documentLayoutShapes(layout)[0],viewport={width:500,height:300,scrollLeft:0,scrollTop:0,zoom:200},
    offset=sceneOffset(layout,viewport),scale=viewport.zoom/100,geometry={width:80,height:40,matrix:{a:1,b:0,c:0,d:1,e:(100-offset.x)/scale,f:(220-offset.y)/scale}},
    owner=new DocumentDrawingControlOwner(),prepared=owner.prepare([{key:'shape:shape',geometry,handles:true}],viewport.zoom,{offset,bounds:{left:0,top:0,right:viewport.width,bottom:viewport.height}}),transformer=prepared.get('shape:shape'),
    scene=sceneFromDocument(model,layout,viewport,{selection:collapsedSelection({blockId:'body',offset:0}),focused:false,caretVisible:false,composing:false,images:new Map(),shapeSelection:shape,
      shapePreview:{key:shape.key,geometry},shapeHandles:true,drawingControls:prepared,tocPrimaryColor:'#123abc',imageHandleColor:'#cba321'}),
    polygons=scene.commands.filter(command=>command.kind==='polygon'&&command.fill==='#cba321'),lines=scene.commands.filter(command=>command.kind==='line'&&command.color==='#123abc'&&command.width===1)
  assert.equal(transformer.rotationSide,'top')
  assert.equal(polygons.length,transformer.controls.length)
  transformer.controls.forEach((control,index)=>{
    assert.deepEqual(polygons[index].points,documentShapeCanvasControlPolygon(control).map(point=>({x:offset.x+point.x*scale,y:offset.y+point.y*scale})))
    assert.equal(documentShapeCanvasControlAt(transformer.controls,control.x,control.y,viewport.zoom)?.kind,control.kind)
  })
  const outline=scene.commands.find(command=>command.kind==='rect'&&command.stroke==='#123abc'&&command.strokeWidth===1)
  assert.ok(outline?.pixelSnap)
  const {x,y,width,height}=outline
  assert.deepEqual([{x,y},{x:x+width,y},{x:x+width,y:y+height},{x,y:y+height}],
    transformer.outline.map(point=>({x:offset.x+point.x*scale,y:offset.y+point.y*scale})))
  const {stem}=transformer.controls.find(control=>control.kind==='rotate')
  assert.deepEqual([lines[0].x1,lines[0].y1,lines[0].x2,lines[0].y2],
    [offset.x+stem.x1*scale,offset.y+stem.y1*scale,offset.x+stem.x2*scale,offset.y+stem.y2*scale])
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
