import assert from 'node:assert/strict'
import { test } from 'vitest'
import {
  changeDocumentParagraphSpacingRule, documentParagraphLineSpacingInput, documentParagraphSettingsStyle,
  isDocumentParagraphSpacingRule,
} from '../src/components/document/document-paragraph-settings-state.ts'

test('paragraph controls resolve missing defaults and legacy left indentation without changing the model', () => {
  const source = { align: 'right', indent: 2, lineHeight: 1.25, indentStart: undefined, spacingRule: undefined, wordWrap: undefined }
  const before = { ...source }
  assert.deepEqual(documentParagraphSettingsStyle(source), {
    align: 'right', indent: 2, lineHeight: 1.25, spaceBefore: 0, spaceAfter: 8,
    indentStart: 48, indentEnd: 0, indentFirstLine: 0, hanging: 0, spacingRule: 'auto', wordWrap: false, snapToGrid: false,
    keepLines: false, keepNext: false, widowControl: false, pageBreakBefore: false, direction: 'auto',
    beforeAutoSpacing: false, afterAutoSpacing: false, contextualSpacing: false,
  })
  assert.deepEqual(source, before)
  assert.equal(documentParagraphSettingsStyle({ indent: 2, indentStart: 0 }).indentStart, 0)
})

test('switching line spacing preserves measured height or uses the fixed Univer fallback', () => {
  assert.equal(changeDocumentParagraphSpacingRule(1.5, 'auto', 'exact', { glyphLineHeight: 16, renderedLineHeight: 24 }), 24)
  assert.equal(changeDocumentParagraphSpacingRule(24, 'exact', 'auto', { glyphLineHeight: 16, renderedLineHeight: 24 }), 1.5)
  assert.equal(changeDocumentParagraphSpacingRule(8, 'atLeast', 'exact', { glyphLineHeight: 16, renderedLineHeight: 21.123456 }), 21.1235)
  assert.equal(changeDocumentParagraphSpacingRule(1.15, 'auto', 'auto'), 1.15)
  assert.equal(changeDocumentParagraphSpacingRule(1.5, 'auto', 'exact', undefined, 72), 16.5)
  assert.equal(changeDocumentParagraphSpacingRule(22, 'exact', 'auto'), 1.5)
  assert.equal(changeDocumentParagraphSpacingRule(1.5, 'auto', 'exact', { glyphLineHeight: NaN, renderedLineHeight: Infinity }), 16.5)
  assert.equal(changeDocumentParagraphSpacingRule(100, 'exact', 'auto', { glyphLineHeight: 10, renderedLineHeight: 100 }), 5)
  assert.equal(changeDocumentParagraphSpacingRule(1, 'exact', 'auto', { glyphLineHeight: 20, renderedLineHeight: 1 }), 1)
  assert.equal(changeDocumentParagraphSpacingRule(25, 'exact', 'auto', { glyphLineHeight: 18, renderedLineHeight: 25 }), 1.39)
})

test('line spacing inputs include half spacing and physical dimensions larger than 100 px', () => {
  assert.equal(documentParagraphLineSpacingInput('auto').min, .5)
  assert.equal(documentParagraphLineSpacingInput('auto').max, 132)
  assert.ok(documentParagraphLineSpacingInput('exact').max > 100)
  for (const rule of ['auto', 'atLeast', 'exact']) assert.equal(isDocumentParagraphSpacingRule(rule), true)
  for (const rule of ['multiple', '', undefined, null, 1]) assert.equal(isDocumentParagraphSpacingRule(rule), false)
})
