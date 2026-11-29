import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import type { SheetSmartArtOperation } from './sheet-smart-art.ts'

export const SMART_ART_WORKER_VERSION=1
/** Conservative reservation for decoded catalogs and the Worker module graph.
 * This is an estimate, not a measured JavaScript heap or a claimed memory cap. */
export const SMART_ART_WORKER_DECLARATION_RESERVE=64*1024*1024
export interface SmartArtWorkerContext { requestId:string;documentId:string;revision?:number;generation?:number;userId:string;authorSignature:string }
export interface SmartArtWorkerMetrics { elapsedMs:number;inputSerializedBytes:number;outputSerializedBytes:number;structuredCloneInputCopies:1;structuredCloneOutputCopies:1;estimatedPeakBytes:number }
export interface SmartArtWorkerRequest { type:'run';version:1;context:SmartArtWorkerContext;data:SheetSmartArtData;operations:SheetSmartArtOperation[];memoryBudgetBytes:number }
export type SmartArtWorkerResponse={type:'result';version:1;context:SmartArtWorkerContext;data:SheetSmartArtData;metrics:SmartArtWorkerMetrics}|{type:'error';version:1;context:SmartArtWorkerContext;code:string;message:string}
export const smartArtSerializedBytes=(value:unknown)=>new TextEncoder().encode(JSON.stringify(value)).byteLength
