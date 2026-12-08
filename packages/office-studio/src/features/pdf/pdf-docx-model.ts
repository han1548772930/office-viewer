import { createBlankDocument, type DocumentBlock, type DocumentModel, type DocumentPageSetup, type InlineRun } from '../../domain/model.ts'
import { isWasmRecord } from '../../platform/wasm/task-protocol.ts'

function invalid(): TypeError { return new TypeError('Invalid PDF to DOCX conversion model.') }

function paper(value: unknown): DocumentPageSetup {
  if (!isWasmRecord(value)) throw invalid()
  const { width, height, marginTop, marginRight, marginBottom, marginLeft } = value
  if (typeof width !== 'number' || !Number.isFinite(width) || width <= 0 || typeof height !== 'number' || !Number.isFinite(height) || height <= 0
    || marginTop !== 0 || marginRight !== 0 || marginBottom !== 0 || marginLeft !== 0) throw invalid()
  return { width, height, marginTop, marginRight, marginBottom, marginLeft }
}

function run(value: unknown, id: string): InlineRun {
  if (!isWasmRecord(value)) throw invalid()
  const { text, fontFamily, fontSize, bold, italic } = value
  if (typeof text !== 'string' || typeof fontFamily !== 'string' || typeof fontSize !== 'number'
    || !Number.isFinite(fontSize) || fontSize <= 0 || typeof bold !== 'boolean' || typeof italic !== 'boolean') throw invalid()
  return { id, text, fontFamily, fontSize, bold, italic, underline: false, strike: false, color: '#000000' }
}

function block(value: unknown, seen: Set<string>): DocumentBlock {
  if (!isWasmRecord(value) || typeof value.id !== 'string' || !value.id || seen.has(value.id)) throw invalid()
  const id = value.id
  seen.add(id)
  if (value.type === 'sectionBreak' && isWasmRecord(value.sectionBreak) && value.sectionBreak.type === 'nextPage') {
    return { type: 'sectionBreak', id, level: 0, runs: [], metadata: {},
      style: { align: 'left', indent: 0, lineHeight: 1, spaceBefore: 0, spaceAfter: 0 },
      sectionBreak: { type: 'nextPage', setup: paper(value.sectionBreak.setup) } }
  }
  if (value.type !== 'paragraph' || !isWasmRecord(value.style) || !Array.isArray(value.runs) || !value.runs.length) throw invalid()
  const { align, direction, indentStart, indentEnd, lineHeight, spaceBefore, spaceAfter, spacingRule } = value.style
  if (align !== 'left' && align !== 'right' || direction !== 'ltr' && direction !== 'rtl'
    || typeof indentStart !== 'number' || typeof indentEnd !== 'number' || typeof lineHeight !== 'number'
    || typeof spaceBefore !== 'number' || typeof spaceAfter !== 'number' || spacingRule !== 'atLeast'
    || ![indentStart, indentEnd, lineHeight, spaceBefore, spaceAfter].every(Number.isFinite)) throw invalid()
  return { type: 'paragraph', id, level: 0, metadata: {},
    runs: value.runs.map((item, index) => run(item, `${id}-run-${index}`)),
    style: { align, direction, indent: 0, indentStart, indentEnd, lineHeight, spaceBefore, spaceAfter, spacingRule } }
}

export function pdfDocxDocument(value: unknown, id: string): DocumentModel {
  if (!isWasmRecord(value) || value.kind !== 'document' || typeof value.name !== 'string'
    || !Array.isArray(value.blocks) || !value.blocks.length) throw invalid()
  const seen = new Set<string>()
  return { ...createBlankDocument(), id, name: value.name, page: paper(value.page), blocks: value.blocks.map(item => block(item, seen)) }
}
