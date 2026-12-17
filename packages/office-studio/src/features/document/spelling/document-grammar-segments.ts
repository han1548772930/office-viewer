import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentModel, InlineRun } from '../../../domain/model'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { blockAtPoint, documentBlockAncestry, textTargets, type TextTarget } from '../model/document-model'
import { documentTextBlockHosts } from '../services/document-block-host'
import { documentProofingForParagraph, spellingLanguageOfWord, type DocumentProofingLanguage } from './document-proofing-language'
import { documentSpellingScope, type DocumentSpellingOptions, type DocumentSpellingMatch } from './document-spelling-model'
import { DOCUMENT_GRAMMAR_MAX_UNITS } from './document-grammar-protocol'

export interface DocumentGrammarSegment extends DocumentSpellingMatch { text: string; language: string; oversized?: true }
const atom = (run: InlineRun) => !!(run.metadata?.noteReference || run.metadata?.noteBodyMarker || run.metadata?.latexFormula
  || run.metadata?.officeStoryFieldId || run.metadata?.officeFieldResultLanguage)

/** Segment at actual language/no-proof/atom boundaries; visual styling never breaks a sentence. */
export function *documentGrammarSegmentsInRuns(runs: readonly InlineRun[], target: TextTarget,
  proofing: (run: InlineRun) => DocumentProofingLanguage, host?: DocumentAuxiliaryBlockHost): Generator<DocumentGrammarSegment> {
  let offset = 0, start = 0, text = '', language = '', signature = ''
  function *flush(): Generator<DocumentGrammarSegment> {
    if (/\p{L}/u.test(text)) yield* bounded({ ...(host ? { host } : {}), target, start, end: start + text.length, text, language })
    text = ''
  }
  for (const run of runs) {
    const proof = proofing(run), link = run.metadata?.link ?? run.href ?? ''
    const nextSignature = JSON.stringify([proof.language, proof.eastAsia, proof.bidi, proof.noProof, link])
    if (signature !== nextSignature) { yield* flush(); signature = nextSignature }
    if (proof.noProof || atom(run)) { yield* flush(); offset += run.text.length; continue }
    for (const character of run.text) {
      const position = offset; offset += character.length
      if (/[\uFFFC\uFFFD\r\n\t]/u.test(character)) { yield* flush(); continue }
      const current = /\p{L}/u.test(character) ? spellingLanguageOfWord(character, proof) : language || proof.language || 'und'
      if (text && language !== current) yield* flush()
      if (!text) { start = position; language = current }
      text += character
    }
  }
  yield* flush()
}

/** Large paragraphs retain whole sentences. An over-limit sentence is reported, never split silently. */
function *bounded(segment: DocumentGrammarSegment): Generator<DocumentGrammarSegment> {
  if (segment.text.length <= DOCUMENT_GRAMMAR_MAX_UNITS) { yield segment; return }
  if (typeof Intl.Segmenter !== 'function') { yield { ...segment, oversized: true }; return }
  let from = 0, text = ''
  const parts = new Intl.Segmenter(segment.language === 'und' ? undefined : segment.language, { granularity: 'sentence' }).segment(segment.text)
  for (const part of parts) {
    if (text && text.length + part.segment.length > DOCUMENT_GRAMMAR_MAX_UNITS) {
      yield { ...segment, text, start: segment.start + from, end: segment.start + from + text.length }; text = ''
    }
    if (part.segment.length > DOCUMENT_GRAMMAR_MAX_UNITS) {
      yield { ...segment, text: part.segment, start: segment.start + part.index, end: segment.start + part.index + part.segment.length, oversized: true }
      continue
    }
    if (!text) from = part.index
    text += part.segment
  }
  if (text) yield { ...segment, text, start: segment.start + from, end: segment.start + from + text.length }
}

export function *documentGrammarSegments(model: DocumentModel, options: DocumentSpellingOptions, host?: DocumentAuxiliaryBlockHost,
  canView?: (model: DocumentModel, target: TextTarget) => boolean, restrictTarget?: TextTarget): Generator<DocumentGrammarSegment> {
  if (!options.enabled || options.grammarEnabled === false) return
  const scoped = documentSpellingScope(model, host)
  for (const target of restrictTarget ? [restrictTarget] : textTargets(scoped)) {
    const ancestry = documentBlockAncestry(scoped, target.cellBlockId ?? target.blockId), block = blockAtPoint(scoped, target)
    if (!block || !ancestry || ancestry.some(parent => parent.type === DocBlockType.Code) || readOfficeEmbeddedDocBlock(block.metadata)
      || canView?.(scoped, target) === false) continue
    yield* documentGrammarSegmentsInRuns(block.runs, target, documentProofingForParagraph(model, block, options.defaultLanguage), host)
  }
}
export function *documentGrammarSegmentsAcrossStories(model: DocumentModel, options: DocumentSpellingOptions,
  canView?: (model: DocumentModel, target: TextTarget) => boolean): Generator<DocumentGrammarSegment> {
  for (const host of documentTextBlockHosts(model)) yield* documentGrammarSegments(model, options, host, canView)
}
