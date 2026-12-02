import { yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'
export interface SheetClipboardTextDimensions { rows: number; columns: number }
/** Counts only geometry, without retaining strings or cells. The canonical TSV
 * parser verifies this preparation estimate again in the Worker. */
export async function measureSheetClipboardText(text: string, check: () => void,
  yieldHost: () => Promise<void> = yieldFormulaHost): Promise<SheetClipboardTextDimensions | undefined> {
  if (!text) return undefined
  let rows = 0, column = 0, columns = 1, empty = true, quoted = false, closed = false, recordEnd = false
  const field = () => { columns = Math.max(columns, ++column); empty = true; closed = false }
  const record = () => { field(); rows++; column = 0 }
  for (let index = 0; index < text.length; index++) {
    if (index % 16_384 === 0) { check(); await yieldHost(); check() }
    const value = text[index]!
    recordEnd = false
    if (quoted) {
      if (value === '"' && text[index + 1] === '"') { empty = false; index++; continue }
      if (value === '"') { quoted = false; closed = true; continue }
      empty = false
      if (value === '\r' && text[index + 1] === '\n') index++
      continue
    }
    if (value === '"' && empty && !closed) { quoted = true; continue }
    if (closed && value !== '\t' && value !== '\r' && value !== '\n') throw new TypeError('剪贴板 TSV 的引号字段后包含无效字符。')
    if (value === '\t') field()
    else if (value === '\r' || value === '\n') { record(); recordEnd = true; if (value === '\r' && text[index + 1] === '\n') index++ }
    else empty = false
    if (rows > 1_048_576 || columns > 16_384) throw new RangeError('剪贴板 TSV 的行列超出工作表边界。')
  }
  if (quoted) throw new TypeError('剪贴板 TSV 的引号未闭合。')
  if (!recordEnd || column || !empty || closed) record()
  if (rows > 1_048_576 || columns > 16_384 || rows * columns > 0xffff_ffff) throw new RangeError('剪贴板 TSV 的行列超出计算协议边界。')
  check(); return { rows, columns }
}
