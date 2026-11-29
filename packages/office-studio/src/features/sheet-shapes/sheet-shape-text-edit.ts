import type { SheetShapeText, SheetShapeTextRun } from '../../domain/sheet-shapes.ts'
import { createDocumentDefaultStyle, type DocumentModel } from '../../domain/model.ts'
import { textTargets, runsForTarget, runText, type DocumentPoint, type RunPatch } from '../document/model/document-model.ts'
import { executeDocumentCommand } from '../document/commands/document-commands.ts'
import { normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'
import { sheetShapeTextDocument } from './sheet-shape-text-model.ts'

export function sheetShapeDocumentPlainText(document: DocumentModel): string { return textTargets(document).map(target => runText(runsForTarget(document, target))).join('\n') }
function documentPoint(document: DocumentModel, offset: number): DocumentPoint {
  const targets = textTargets(document); let remaining = offset
  for (const [index, target] of targets.entries()) { const length = runText(runsForTarget(document, target)).length; if (remaining <= length || index === targets.length - 1) return { ...target, offset: Math.min(length, remaining) }; remaining -= length + 1 }
  throw new SheetShapeError('SHEET_SHAPE_TEXT_TARGET', '形状富文本没有可编辑段落。')
}
export function formatSheetShapeTextRange(previous: SheetShapeText, start: number, end: number, patch: RunPatch, userId = 'local-user'): SheetShapeText {
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || start > end || end > previous.text.length) throw new SheetShapeError('SHEET_SHAPE_TEXT_RANGE', '形状文字格式范围无效。')
  if (start === 0 && end === previous.text.length) return formatSheetShapeText(previous, patch, userId)
  const result = normalizeSheetShapeData({ version: 1, text: previous }).text!, document = sheetShapeTextDocument(result)
  if (sheetShapeDocumentPlainText(document) !== previous.text) throw new SheetShapeError('SHEET_SHAPE_TEXT_SUMMARY', '形状富文本摘要与文档不一致。')
  executeDocumentCommand(document, { anchor: documentPoint(document, start), focus: documentPoint(document, end) }, { id: 'doc.command.format-text', patch }, { documentId: document.id ?? '', userId })
  result.document = document
  delete result.runs
  return normalizeSheetShapeData({ version: 1, text: result }).text!
}
/** Whole-shape typography delegates real rich-text mutation and locked range
 * behavior to Docs. Unknown public text-style fields remain on each run. */
export function formatSheetShapeText(previous: SheetShapeText, patch: RunPatch, userId = 'local-user', publicStyle?: Record<string, unknown>): SheetShapeText {
  const result = normalizeSheetShapeData({ version: 1, text: previous }).text!, document = sheetShapeTextDocument(result), targets = textTargets(document)
  if (!targets.length) throw new SheetShapeError('SHEET_SHAPE_TEXT_TARGET', '形状富文本没有可格式化段落。')
  if (sheetShapeDocumentPlainText(document) !== previous.text) throw new SheetShapeError('SHEET_SHAPE_TEXT_SUMMARY', '形状富文本摘要与文档不一致，不能覆盖原文档结构。')
  const first = targets[0]!, last = targets.at(-1)!, selection = { anchor: { ...first, offset: 0 }, focus: { ...last, offset: runText(runsForTarget(document, last)).length } },
    { metadata: _source, ...marks } = patch
  executeDocumentCommand(document, selection, { id: 'doc.command.format-text', patch: marks }, { documentId: document.id ?? '', userId })
  // Empty documents keep the style in their existing empty run as well as
  // defaults; a caret-only Docs command intentionally changes no content.
  if (!previous.text) {
    const defaults = document.defaultStyle ?? createDocumentDefaultStyle()
    document.defaultStyle = { ...defaults, text: { ...defaults.text, ...marks } }
    for (const target of textTargets(document)) for (const run of runsForTarget(document, target)) Object.assign(run, marks)
  }
  if (publicStyle) for (const target of textTargets(document)) for (const run of runsForTarget(document, target)) {
    const old = run.metadata?.univerTextStyle
    run.metadata = { ...run.metadata, univerTextStyle: { ...(old && typeof old === 'object' && !Array.isArray(old) ? old as Record<string, unknown> : {}), ...publicStyle } }
  }
  result.document = document
  for (const key of ['fontFamily', 'bold', 'italic', 'underline', 'strike', 'color'] as const) if (patch[key] !== undefined) Object.assign(result, { [key]: patch[key] })
  if (patch.fontSize !== undefined) result.fontSize = patch.fontSize * 4 / 3
  if (result.runs) result.runs = result.runs.map(run => ({ ...run, ...Object.fromEntries(['fontFamily', 'bold', 'italic', 'underline', 'strike', 'color'].filter(key => Object.hasOwn(patch, key)).map(key => [key, patch[key as keyof RunPatch]])), ...(patch.fontSize === undefined ? {} : { fontSize: patch.fontSize * 4 / 3 }) }))
  return normalizeSheetShapeData({ version: 1, text: JSON.parse(JSON.stringify(result)) }).text!
}
export function patchSheetShapeText(previous: SheetShapeText, patch: Partial<SheetShapeText>, userId = 'local-user'): SheetShapeText {
  let text = { ...previous, ...patch }
  const marks: RunPatch = {}
  for (const key of ['fontFamily', 'bold', 'italic', 'underline', 'strike', 'color'] as const) if (patch[key] !== undefined) Object.assign(marks, { [key]: patch[key] })
  if (patch.fontSize !== undefined) marks.fontSize = patch.fontSize * .75
  if (Object.keys(marks).length) text = formatSheetShapeText(text, marks, userId)
  if (text.document && (patch.align !== undefined || patch.wrap !== undefined)) {
    const document = sheetShapeTextDocument(text), targets = textTargets(document), first = targets[0], last = targets.at(-1)
    if (first && last) executeDocumentCommand(document, { anchor: { ...first, offset: 0 }, focus: { ...last, offset: runText(runsForTarget(document, last)).length } },
      { id: 'doc.command.format-paragraph', patch: { ...(patch.align ? { align: patch.align === 'distributed' ? 'justify' : patch.align } : {}), ...(patch.wrap === undefined ? {} : { wordWrap: patch.wrap }) } }, { documentId: document.id ?? '', userId })
    text.document = document
  }
  return normalizeSheetShapeData({ version: 1, text }).text!
}
/** A single replacement preserves unchanged rich runs, links, paragraph/list
 * data and managed document anchors. Composition is committed as one delta. */
export function editSheetShapeText(previous: SheetShapeText, next: string, userId = 'local-user'): SheetShapeText {
  if (previous.text === next) return normalizeSheetShapeData({ version: 1, text: previous }).text!
  const old = previous.text, segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' }), oldParts = [...segmenter.segment(old)], newParts = [...segmenter.segment(next)]
  let prefix = 0, suffix = 0
  while (prefix < oldParts.length && prefix < newParts.length && oldParts[prefix]!.segment === newParts[prefix]!.segment) prefix++
  while (suffix < oldParts.length - prefix && suffix < newParts.length - prefix && oldParts[oldParts.length - 1 - suffix]!.segment === newParts[newParts.length - 1 - suffix]!.segment) suffix++
  const start = prefix === oldParts.length ? old.length : oldParts[prefix]!.index, end = suffix ? oldParts[oldParts.length - suffix]!.index : old.length,
    nextStart = prefix === newParts.length ? next.length : newParts[prefix]!.index, nextEnd = suffix ? newParts[newParts.length - suffix]!.index : next.length, insertion = next.slice(nextStart, nextEnd), result: SheetShapeText = JSON.parse(JSON.stringify(previous)) as SheetShapeText
  if (result.document) {
    if (sheetShapeDocumentPlainText(result.document) !== previous.text) throw new SheetShapeError('SHEET_SHAPE_TEXT_SUMMARY', '形状富文本摘要与文档不一致，不能覆盖原文档结构。')
    const document = result.document, anchor = documentPoint(document, start), focus = documentPoint(document, end)
    executeDocumentCommand(document, { anchor, focus }, { id: 'doc.command.insert-text', text: insertion }, { documentId: document.id ?? '', userId })
    if (sheetShapeDocumentPlainText(document) !== next) throw new SheetShapeError('SHEET_SHAPE_TEXT_EDIT', '形状文字替换没有生成所需内容。')
  }
  if (result.runs) {
    const before: SheetShapeTextRun[] = [], after: SheetShapeTextRun[] = []; let offset = 0, inherited: SheetShapeTextRun | undefined
    for (const run of result.runs) {
      const finish = offset + run.text.length
      if (offset <= start && finish >= start) inherited = run
      if (offset < start) before.push({ ...run, text: run.text.slice(0, Math.min(run.text.length, start - offset)) })
      if (finish > end) after.push({ ...run, text: run.text.slice(Math.max(0, end - offset)) })
      offset = finish
    }
    result.runs = [...before, ...(insertion ? [{ ...inherited, text: insertion }] : []), ...after].filter(run => run.text.length)
  }
  result.text = next
  return normalizeSheetShapeData({ version: 1, text: result }).text!
}
