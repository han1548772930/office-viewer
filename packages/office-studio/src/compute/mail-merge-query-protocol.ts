/** Native file-query plan: SQL parsing stays in Docs; Rust evaluates one bound
 * postfix program over row-major values followed by query constants. */
export type MailMergeQueryOperand = { kind: 'column' | 'constant'; index: number }
export type MailMergeQueryInstruction = { kind: 'and' | 'or' | 'not' }
  | { kind: 'null'; left: MailMergeQueryOperand; negate: boolean }
  | { kind: 'compare'; left: MailMergeQueryOperand; operator: string; right: MailMergeQueryOperand }
  | { kind: 'in'; left: MailMergeQueryOperand; values: MailMergeQueryOperand[]; negate: boolean }
export interface MailMergeQueryParams {
  rowCount: number; columnCount: number; constantCount: number; dictionaryCount: number; characterCount: number
  program: MailMergeQueryInstruction[]
  order: Array<{ column: number; descending: boolean }>
}
export interface MailMergeQueryBuffers {
  numbers: Float64Array
  /** 0 null, 1 number, 2 nonnumeric string, 3 numeric string, 4 boolean. */
  states: Uint8Array
  textIds: Uint32Array
  offsets: Uint32Array
  /** Folded JS scalar iterator values, including unpaired surrogates. */
  characters: Uint32Array
  ranks: Uint32Array
  params: MailMergeQueryParams
}
