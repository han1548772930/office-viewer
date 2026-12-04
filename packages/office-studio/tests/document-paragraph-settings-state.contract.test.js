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

test('changing a line rule uses the ONLYOFFICE 1x or 5 mm default independently of the old layout', () => {
  assert.equal(changeDocumentParagraphSpacingRule(1.5, 'auto', 'exact', { glyphLineHeight: 20, renderedLineHeight: 30 }, 11), 5 * 96 / 25.4)
  assert.equal(changeDocumentParagraphSpacingRule(30, 'exact', 'auto', { glyphLineHeight: 20, renderedLineHeight: 30 }, 100), 1)
  assert.equal(changeDocumentParagraphSpacingRule(8, 'atLeast', 'exact', { glyphLineHeight: 20, renderedLineHeight: 20 }), 5 * 96 / 25.4)
  assert.equal(changeDocumentParagraphSpacingRule(30, 'exact', 'atLeast', { glyphLineHeight: 20, renderedLineHeight: 30 }), 5 * 96 / 25.4)
  assert.equal(changeDocumentParagraphSpacingRule(1.15, 'auto', 'auto', { glyphLineHeight: 20, renderedLineHeight: 23 }), 1.15)
})

test('line spacing inputs include half spacing and physical dimensions larger than 100 px', () => {
  assert.equal(changeDocumentParagraphSpacingRule(1.5, 'auto', 'exact', undefined, 11), 5 * 96 / 25.4)
  assert.equal(changeDocumentParagraphSpacingRule(22, 'exact', 'auto', undefined, 11), 1)
  assert.equal(changeDocumentParagraphSpacingRule(1.5, 'auto', 'exact', { glyphLineHeight: NaN, renderedLineHeight: Infinity }, NaN), 5 * 96 / 25.4)
  assert.equal(changeDocumentParagraphSpacingRule(100, 'exact', 'auto', { glyphLineHeight: 10, renderedLineHeight: 100 }), 1)
  assert.equal(changeDocumentParagraphSpacingRule(1, 'exact', 'auto', { glyphLineHeight: 20, renderedLineHeight: 1 }), 1)
  assert.equal(changeDocumentParagraphSpacingRule(5, 'auto', 'exact', { glyphLineHeight: 40, renderedLineHeight: 200 }), 5 * 96 / 25.4)
  assert.equal(documentParagraphLineSpacingInput('auto').min, .5)
  assert.equal(documentParagraphLineSpacingInput('auto').max, 132)
  assert.ok(documentParagraphLineSpacingInput('exact').max > 100)
  for (const rule of ['auto', 'atLeast', 'exact']) assert.equal(isDocumentParagraphSpacingRule(rule), true)
  for (const rule of ['multiple', '', undefined, null, 1]) assert.equal(isDocumentParagraphSpacingRule(rule), false)
})
