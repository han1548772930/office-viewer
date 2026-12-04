import { SheetSplitDelimiterType, type SheetTextToColumnsOptions } from './sheet-text-to-columns.ts'

const candidates = [
  { character: '\t', delimiter: SheetSplitDelimiterType.Tab },
  { character: ',', delimiter: SheetSplitDelimiterType.Comma },
  { character: ';', delimiter: SheetSplitDelimiterType.Semicolon },
  { character: ':', delimiter: 0, colonDelimiter: true },
  { character: ' ', delimiter: SheetSplitDelimiterType.Space },
] as const

/** Bounded format sniffing only. The complete records still pass through the
 * single Rust parser; a truncated/quoted sample never becomes imported data. */
export function detectSheetTextImportDelimiter(text: string, qualifier: string, explicitColon?: boolean): SheetTextToColumnsOptions {
  const length = Math.min(text.length, 65_536)
  let best: SheetTextToColumnsOptions = { delimiter: 0 as SheetSplitDelimiterType }, bestConsistency = 0, bestSupport = 0
  for (const candidate of candidates) {
    if (candidate.character === ':' && explicitColon === false) continue
    let quoted = false, atStart = true, columns = 1, nonempty = false, records = 0, supported = 0
    const widths = new Map<number, number>()
    const finish = () => {
      if (nonempty) { records++; if (columns > 1) { supported++; widths.set(columns, (widths.get(columns) ?? 0) + 1) } }
      columns = 1; nonempty = false; atStart = true
    }
    for (let index = 0; index < length && records < 100; index++) {
      const character = text[index]!
      if (qualifier && character === qualifier && (quoted || atStart)) {
        if (quoted && text[index + 1] === qualifier) index++
        else quoted = !quoted
        atStart = false; nonempty = true
      } else if (!quoted && (character === '\r' || character === '\n')) {
        finish()
        if (character === '\r' && text[index + 1] === '\n') index++
      } else {
        if (!quoted && (character === candidate.character || explicitColon === true && character === ':')) { columns++; atStart = true }
        else atStart = false
        nonempty = true
      }
    }
    // Ignore an unfinished record at the sample limit. Empty lines do not skew
    // the consistency score; punctuation inside qualified fields is data.
    if (length === text.length && !quoted && records < 100) finish()
    const consistency = records ? Math.max(0, ...widths.values()) / records : 0
    if (consistency > bestConsistency || consistency === bestConsistency && supported > bestSupport) {
      bestConsistency = consistency; bestSupport = supported
      best = { delimiter: candidate.delimiter as SheetSplitDelimiterType,
        ...(candidate.character === ':' ? { colonDelimiter: true } : {}) }
    }
  }
  return best
}
