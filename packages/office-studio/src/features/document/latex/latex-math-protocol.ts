import type { DocumentMathVector } from './latex-mathjax-types'

export interface DocumentMathRequestItem { key: string; source: string; display: boolean }
export interface DocumentMathWorkerRequest {
  protocolVersion: 2; requestId: string; unitId: string; baseRevision: number; kind: 'documentMath'
  items: DocumentMathRequestItem[]; maximumBytes: number
}
export interface DocumentMathWorkerReply {
  protocolVersion: 2; requestId: string; unitId: string; baseRevision: number; kind: 'documentMath'
  results: Array<{ key: string; source: string; display: boolean; vector?: DocumentMathVector; error?: { message: string; offset: number } }>
  metrics: { processed: number; inputBytes: number; outputBytes: number; structuredConversions: 2; elapsedMs: number }
  error?: { code: string; message: string }
}
