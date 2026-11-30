import {createBlankDocument} from '../src/domain/model.ts'
import {cloneModel} from '../src/domain/serialization.ts'
import {createParagraph,createRun,collapsedSelection,textTargets} from '../src/features/document/model/document-model.ts'
import {projectDocumentStoryBlocks} from '../src/features/document/model/document-story-blocks.ts'
import {EMPTY_SECTION_HEADER_FOOTER} from '../src/features/document/services/section-header-footer.ts'
import {documentModelForBlockHost} from '../src/features/document/services/document-block-host.ts'
import {executeDocumentCommand} from '../src/features/document/commands/document-commands.ts'
import {OfficeStudio} from '../src/api/office-studio.ts'
import {FDocument} from '../src/api/facade.ts'
import {onTestFinished} from 'vitest'
export const measurer={measure:text=>[...text].length*7}
export function shapeFixture(host){const model=createBlankDocument();model.id='shape-contract';model.name='Shapes';model.page={width:520,height:640,marginTop:40,marginBottom:40,marginLeft:40,marginRight:40}
  model.blocks=[{...createParagraph('Body😀 text remains.'),id:'body'}]
  if(!host)return model
  const content=projectDocumentStoryBlocks({blocks:[{...createParagraph('Host😀 text remains.'),id:'host'}],runs:[],paragraphs:[]})
  if(host.kind==='story')model.sectionHeaderFooters={[host.sectionId]:{...EMPTY_SECTION_HEADER_FOOTER,[host.story]:content.text,storyContent:{[host.story]:content.content}}}
  else if(host.kind==='note'){const run=createRun('');run.metadata={note:{type:host.noteKind,noteId:host.noteId}};model.blocks[0].runs.push(run)
    model[host.noteKind==='footnote'?'footnotes':'endnotes']={[host.noteId]:{id:host.noteId,text:content.displayText,referenceBlockId:model.blocks[0].id,referenceRunId:run.id,content:content.content}}}
  else model.noteSettings={[host.noteKind]:{[host.decoration]:content.content}}
  return model}
export function insertShape(model,{id='shape',host,wrappingStyle='inline',width=100,height=50,rotation=0,shapeData,shapeType='rect',position}={}){
  const scoped=host?documentModelForBlockHost(model,host):model,target=textTargets(scoped)[0],selection=collapsedSelection({...target,offset:0})
  executeDocumentCommand(model,selection,{id:'doc.command.insert-shape',shapeId:id,shapeType,transform:{width,height,rotation},...(shapeData?{shapeData}:{}),...(host?{host}:{}),
    placement:{wrappingStyle,anchor:{paragraphId:target.cellBlockId??target.blockId,position:'offset',offset:0},...(position?{position}:{})}},{documentId:model.id,userId:'editor'})
  return model.shapes.find(shape=>shape.id===id)}
export function openShapes(_t,model){const studio=new OfficeStudio({document:cloneModel(model),currentUserId:'editor'});studio.activateDocument(model.id);onTestFinished(()=>studio.dispose());return {studio,document:new FDocument(studio,model.id)}}
export const persistent=model=>{const value=cloneModel(model);delete value.modified;return value}
