import type { DocumentModel } from '../../../domain/model'
import { runText, runsForTarget, selectedPlainText, selectionCollapsed, type DocumentSelection, type RunPatch } from './document-model'

// Letter table from Univer engine-render/src/basics/cjk-regexp.ts @ 6a0969cc
// (Copyright 2023-present DreamNum Co., Ltd., Apache-2.0; cjk-regex 3.4.0).
// Script properties also include tone marks that Univer does not classify as letters.
// Keep the UTF-16 surrogate pairs intact; this generated pattern has no 'u' flag.
const eastAsianLetters = /[\u1100-\u11ff\u2e80-\u2e99\u2e9b-\u2ef3\u2f00-\u2fd5\u3005\u3007\u3021-\u3029\u3038-\u303b\u3041-\u3096\u309d-\u309f\u30a1-\u30fa\u30fd-\u30ff\u3105-\u312f\u3131-\u318e\u31a0-\u31bf\u31f0-\u321e\u3260-\u327e\u32d0-\u32fe\u3300-\u3357\u3400-\u4dbf\u4e00-\u9fff\ua960-\ua97c\uac00-\ud7a3\ud7b0-\ud7c6\ud7cb-\ud7fb\uf900-\ufa6d\ufa70-\ufad9\uff66-\uff6f\uff71-\uff9d\uffa0-\uffbe\uffc2-\uffc7\uffca-\uffcf\uffd2-\uffd7\uffda-\uffdc]|[\ud840-\ud868\ud86a-\ud86d\ud86f-\ud872\ud874-\ud879\ud880-\ud883\ud885-\ud88c][\udc00-\udfff]|\ud81b[\udfe3\udff2-\udff6]|\ud82b[\udff0-\udff3\udff5-\udffb\udffd-\udffe]|\ud82c[\udc00-\udd22\udd32\udd50-\udd52\udd55\udd64-\udd67]|\ud83c[\ude00]|\ud869[\udc00-\udedf\udf00-\udfff]|\ud86e[\udc00-\udc1d\udc20-\udfff]|\ud873[\udc00-\udead\udeb0-\udfff]|\ud87a[\udc00-\udfe0\udff0-\udfff]|\ud87b[\udc00-\ude5d]|\ud87e[\udc00-\ude1d]|\ud884[\udc00-\udf4a\udf50-\udfff]|\ud88d[\udc00-\udc79]/
export const hasEastAsianLetters = (text: string) => eastAsianLetters.test(text)

let graphemes: Intl.Segmenter | undefined

/** A single imported run can paint two different font families in the same selection. */
export function appendDocumentFontSamples(samples: RunPatch[], style: RunPatch, text: string): void {
  const east = style.eastAsiaFontFamily
  if (!east || east === style.fontFamily || !hasEastAsianLetters(text)) { samples.push(style); return }
  samples.push({ ...style, fontFamily: east })
  graphemes ??= new Intl.Segmenter(undefined, { granularity: 'grapheme' })
  for (const { segment } of graphemes.segment(text)) {
    if (!hasEastAsianLetters(segment)) { samples.push(style); return }
  }
}

export function caretUsesEastAsianFont(model: DocumentModel, selection: DocumentSelection) {
  const point = selection.focus
  const text = runText(runsForTarget(model, point))
  const lowSurrogate = point.offset > 0 && /[\uDC00-\uDFFF]/.test(text.charAt(point.offset - 1))
  return hasEastAsianLetters(text.slice(Math.max(0, point.offset - (lowSurrogate ? 2 : 1)), point.offset))
}

export function selectionFontPatch(model: DocumentModel, selection: DocumentSelection, patch: RunPatch): RunPatch {
  if (!patch.fontFamily || patch.eastAsiaFontFamily !== undefined) return patch
  const cjk = selectionCollapsed(selection) ? caretUsesEastAsianFont(model, selection) : hasEastAsianLetters(selectedPlainText(model, selection))
  return cjk ? { ...patch, eastAsiaFontFamily: patch.fontFamily } : patch
}
