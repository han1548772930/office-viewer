/** Source cursors are transient layout state. Original model runs and IDs stay authoritative. */
export interface DocumentBlockSourceContinuation {
  complete: ReadonlySet<string>
  paragraphs: ReadonlyMap<string, { offset: number; lineIndex: number; borderLeading?: number; borderTop?: boolean }>
  started: ReadonlySet<string>
  tables: ReadonlyMap<string, DocumentTableSourceContinuation>
}

export interface DocumentTableSourceContinuation {
  row: number
  rowId: string
  consumedHeight?: number
  content?: DocumentBlockSourceContinuation
}
