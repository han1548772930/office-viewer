/** Source cursors are transient layout state. Original model runs and IDs stay authoritative. */
export interface DocumentBlockSourceContinuation {
  complete: ReadonlySet<string>
  paragraphs: ReadonlyMap<string, { offset: number; lineIndex: number; borderLeading?: number; borderTop?: boolean }>
  started: ReadonlySet<string>
  /** Number of fully placed atomic labels per non-text block, across widths. */
  noteLabelCounts?: ReadonlyMap<string, number>
  tables: ReadonlyMap<string, DocumentTableSourceContinuation>
}

export interface DocumentTableSourceContinuation {
  row: number
  rowId: string
  consumedHeight?: number
  content?: DocumentBlockSourceContinuation
}
