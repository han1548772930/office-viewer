import { DocControlType } from '../../../domain/document-kinds'
import type { DocumentContentControl, DocumentModel, DocumentTextFormComb } from '../../../domain/model'
import type { DocumentRun } from '../model/document-model'
import { documentTextFormMaximumCharacters } from '../services/document-text-form-format'
import type { LayoutGlyph, LayoutMeasurer, LayoutRect } from './document-layout-types'
import type { RawGlyph } from './document-text-layout'

export interface DocumentCombGlyph {
  controlId: string
  cells: Array<{ glyph: Omit<RawGlyph, 'comb'>; x: number; width: number; inkX: number }>
  carets: Array<{ offset: number; x: number }>
  border?: DocumentTextFormComb['border']
}

/** Source controls remain in the author model. This index is derived once per
 * layout pass and shared by body, cells, headers and note measurements. */
export function documentFormCombLayoutContext(model: DocumentModel): ReadonlyMap<string, readonly DocumentContentControl[]> {
  const result = new Map<string, DocumentContentControl[]>()
  for (const control of model.contentControls ?? []) {
    const maximum = control.textForm && documentTextFormMaximumCharacters(control.textForm)
    if (control.type !== DocControlType.Text || !control.textForm?.comb || maximum === undefined || maximum < 1 || maximum > 1000
      || control.tableRowRange || control.blockRange && control.blockRange.blockIds.length !== 1) continue
    const key = control.blockRange?.blockIds[0] ?? control.blockId, controls = result.get(key) ?? []
    controls.push(control); result.set(key, controls)
  }
  for (const controls of result.values()) controls.sort((left, right) => left.startOffset - right.startOffset || left.endOffset - right.endOffset)
  return result
}

/** ONLYOFFICE sdk-all.js:9321-9325 (rNb/my): twips/relative cell width,
 * exact versus minimum width, centered text and unused trailing cells.
 * One wrapping atom retains the complete editable UTF-16 range and carets. */
export function documentCombGlyphs(tokens: readonly RawGlyph[], controls: readonly DocumentContentControl[] | undefined,
  sourceOffset: number, sourceLength: number, fallback: DocumentRun | undefined, measurer: LayoutMeasurer,
  fontForRun: (run: DocumentRun, family?: string) => string, fallbackBidiLevel = 0): RawGlyph[] {
  if (!controls?.length || !fallback) return [...tokens]
  let result = [...tokens]
  for (const control of controls) {
    const start = control.startOffset - sourceOffset, end = control.endOffset - sourceOffset
    if (start < 0 || end > sourceLength || end < start) continue
    const members = result.filter(glyph => glyph.offset < end && glyph.end > start)
    if (members.some(glyph => glyph.offset < start || glyph.end > end || glyph.comb || glyph.note || glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom || glyph.latex
      || /[\r\n\u2028\t]/.test(glyph.text))) continue
    const maximum = documentTextFormMaximumCharacters(control.textForm!)!, comb = control.textForm!.comb!
    const first = members[0], run = first?.run ?? fallback, font = first?.font ?? fontForRun(run)
    const sourceText = members.map(glyph => glyph.text).join('')
    if (sourceText.length !== end - start) continue
    const actual = control.showingPlaceholder ? [] : members
    // Invalid imported overflow stays visible; it is reported by form validation.
    const slots = Math.max(maximum, actual.length), fontHeight = Math.max(1, run.fontSize * 4 / 3)
    const width = comb.widthTwips ?? 0, preferred = comb.widthRule === 'auto' || !width ? fontHeight
      : width < 0 ? -width / 100 * fontHeight : width / 15
    const border = (comb.border?.widthPt ?? 0.5) * 4 / 3
    const padding = comb.border && comb.border.style !== 'none' ? border : 0
    const cells: DocumentCombGlyph['cells'] = [], carets: DocumentCombGlyph['carets'] = [{ offset: 0, x: 0 }]
    let cursor = 0, contentEnd = 0
    for (let index = 0; index < slots; index++) {
      const member = actual[index], text = member?.text ?? comb.placeholderSymbol ?? ''
      const cellRun = member?.run ?? { ...run, text, ...(comb.placeholderFont ? { fontFamily: comb.placeholderFont } : {}) }
      const cellFont = member?.font ?? fontForRun(cellRun), direction = member?.direction ?? first?.direction ?? 'ltr'
      const shaped = text ? measurer.shape?.(text, cellFont, direction) ?? measurer.nativeShape?.(text, cellFont, direction) : undefined
      const natural = shaped?.width ?? measurer.measure(text, cellFont, direction)
      const cellWidth = Math.max(0.1, comb.widthRule === 'exact' ? preferred : Math.max(preferred, natural + padding))
      const glyph: Omit<RawGlyph, 'comb'> = { ...(member ?? {}), text, offset: member?.offset ?? end, end: member?.end ?? end,
        run: cellRun, font: cellFont, width: natural, direction,
        shaped: shaped?.clusters.length === 1 ? shaped.clusters[0] : undefined }
      cells.push({ glyph, x: cursor, width: cellWidth, inkX: cursor + (cellWidth - natural) / 2 })
      cursor += cellWidth
      if (member) { contentEnd = cursor; carets.push({ offset: member.end - start, x: cursor }) }
    }
    if (control.showingPlaceholder) carets.push({ offset: end - start, x: cursor })
    else if (!actual.length) carets.push({ offset: 0, x: 0 })
    else if (carets.at(-1)?.offset !== end - start) carets.push({ offset: end - start, x: contentEnd })
    const aggregate: RawGlyph = { ...(first ?? {}), text: sourceText, offset: start, end, width: cursor, font,
      bidiLevel: first?.bidiLevel ?? fallbackBidiLevel, bidiBaseLevel: first?.bidiBaseLevel ?? fallbackBidiLevel,
      run: { ...run, fontSize: Math.max(run.fontSize, ...cells.map(cell => cell.glyph.run.fontSize)) }, shaped: undefined,
      comb: { controlId: control.id, cells, carets, border: comb.border } }
    const insert = result.findIndex(glyph => glyph.offset >= start && glyph.note?.role !== 'bodyLabel')
    const preceding = insert < 0 ? result.length : insert
    result = [...result.slice(0, preceding), aggregate, ...result.slice(preceding).filter(glyph => !members.includes(glyph))]
  }
  return result
}

export function documentCombCaretX(glyph: LayoutGlyph, localX: number): number {
  return glyph.direction === 'rtl' ? glyph.width - localX : localX
}

/** Project a source range onto visible cells without selecting unused slots.
 * Partial UTF-16 graphemes expand to their cell, matching cursor boundaries. */
export function documentGlyphSourceRangeRect(glyph: LayoutGlyph, start: number, end: number): LayoutRect | undefined {
  if (start >= end || glyph.end <= start || glyph.offset >= end) return undefined
  if (!glyph.comb) return glyph
  const from = Math.max(0, start - glyph.offset), to = Math.min(glyph.end - glyph.offset, end - glyph.offset)
  const carets = glyph.comb.carets
  const first = [...carets].reverse().find(caret => caret.offset <= from) ?? carets[0]
  const last = carets.find(caret => caret.offset >= to) ?? carets.at(-1)
  if (!first || !last) return undefined
  const left = documentCombCaretX(glyph, first.x), right = documentCombCaretX(glyph, last.x)
  return { x: glyph.x + Math.min(left, right), y: glyph.y, width: Math.abs(right - left), height: glyph.height }
}
