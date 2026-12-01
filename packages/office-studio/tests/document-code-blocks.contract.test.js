import { describe, test } from 'vitest'
import assert from 'node:assert/strict'
import { createBlankDocument } from '../src/domain/model.ts'
import { cancelEmptyCodeParagraph, codeBlockData, codeBlockPlainText, codeBlocks, createCodeBlock, exitCodeBlock, editCodeBlockText, insertCodeBlock, normalizeCodeLanguage, tokenizeCode, unwrapCodeBlock, updateCodeBlock } from '../src/features/document/code-blocks/code-blocks.ts'
import { collapsedSelection } from '../src/features/document/model/document-model.ts'
import { createDocumentContentControl } from '../src/features/document/services/content-controls.ts'
import { createDocumentThreadComment, documentThreadCommentAnchorStatus } from '../src/features/document/comments/thread-comments.ts'
import Prism from 'prismjs'
import { DOCUMENT_STRUCTURED_CODE_LANGUAGES } from '../src/features/document/code-blocks/document-code-languages.ts'
import { documentCodeGrammarLanguage, documentCodeHasGrammar, tokenizeCode as tokenizeCode2 } from '../src/features/document/code-blocks/document-code-tokenizer.ts'

describe('code blocks', () => {
  test('code block preserves source, language and line-number metadata across JSON round trips', () => {
    const block = createCodeBlock('const value = 2\r\nreturn value', 'typescript', true)
    const restored = JSON.parse(JSON.stringify(block))

    assert.deepEqual(codeBlockData(restored), {
      source: 'const value = 2\nreturn value', language: 'typescript', lineNumbers: true, fontFamily: 'Consolas',
    })
    assert.equal(codeBlockPlainText(restored), 'const value = 2\nreturn value')
  })

  test('inserting, querying and updating code blocks mutates the document model', () => {
    const document = createBlankDocument()
    const anchor = document.blocks[0]
    const block = insertCodeBlock(document, anchor.id, '{"ok":true}', 'json')

    assert.equal(codeBlocks(document).length, 1)
    assert.equal(document.blocks[1].id, block.id)
    assert.equal(updateCodeBlock(document, block.id, { source: '{\n  "ok": false\n}', lineNumbers: true }), true)
    assert.deepEqual(codeBlockData(block), { language: 'json', source: '{\n  "ok": false\n}', lineNumbers: true, fontFamily: 'Consolas' })
    assert.equal(updateCodeBlock(document, 'missing', { source: 'x' }), false)
  })

  test('tokenization returns source-preserving ranges instead of generated HTML', () => {
    const source = 'const answer = "42" // note'
    const tokens = tokenizeCode(source, 'javascript')

    assert.equal(tokens.map(token => token.text).join(''), source)
    assert.equal(tokens[0].kind, 'keyword')
    assert.ok(tokens.some(token => token.kind === 'string' && token.text === '"42"'))
    assert.ok(tokens.some(token => token.kind === 'comment' && token.text === '// note'))
    assert.ok(tokens.every(token => source.slice(token.start, token.end) === token.text))
  })

  test('author language values are preserved while aliases and unknown grammars resolve only in the view', () => {
    assert.equal(normalizeCodeLanguage(' TypeScript '), ' TypeScript ')
    assert.equal(normalizeCodeLanguage('unknown-language'), 'unknown-language')
    assert.deepEqual(tokenizeCode('<tag>', 'plain'), [{ kind: 'plain', text: '<tag>', start: 0, end: 5 }])
    assert.deepEqual(tokenizeCode('<tag>', 'unknown-language'), [{ kind: 'plain', text: '<tag>', start: 0, end: 5 }])
  })

  test('exit adds a normal paragraph and cancel removes only an empty code block', () => {
    const document = createBlankDocument()
    const block = insertCodeBlock(document, document.blocks[0].id, 'x', 'javascript')
    const paragraph = exitCodeBlock(document, block.id)
    assert.ok(paragraph)
    assert.equal(document.blocks[document.blocks.indexOf(block) + 1].id, paragraph.id)

    const empty = insertCodeBlock(document, paragraph.id)
    assert.equal(cancelEmptyCodeParagraph(document, empty.id), true)
    assert.equal(cancelEmptyCodeParagraph(document, block.id), false)
  })

  test('unwrap converts a code block back into ordinary editable text', () => {
    const block = createCodeBlock('print(1)', 'python')
    assert.equal(unwrapCodeBlock(block), true)
    assert.equal(codeBlockData(block), undefined)
    assert.equal(codeBlockPlainText(block), 'print(1)')
  })

  test('changing only code presentation preserves source runs and an identical update is a no-op', () => {
    const document = createBlankDocument()
    const block = insertCodeBlock(document, document.blocks[0].id, 'let answer = 1', 'plain')
    const runs = structuredClone(block.runs)
    assert.equal(updateCodeBlock(document, block.id, { language: 'typescript', lineNumbers: true }), true)
    assert.deepEqual(block.runs, runs)
    const before = structuredClone(document)
    assert.equal(updateCodeBlock(document, block.id, { language: 'typescript', lineNumbers: true, source: 'let answer = 1' }), false)
    editCodeBlockText(document, collapsedSelection({ blockId: block.id, offset: 3 }), { text: '' })
    assert.deepEqual(document, before)
  })

  test('code edits shift content controls and comment anchors through multiline insertion and grapheme deletion', () => {
    const document = createBlankDocument()
    let block = insertCodeBlock(document, document.blocks[0].id, 'a😀b', 'typescript')
    const control = createDocumentContentControl(document, { id: 'code-control', type: 'text', blockId: block.id, startOffset: 3, endOffset: 4 })
    block = document.blocks.find(candidate => candidate.id === block.id)
    const comment = createDocumentThreadComment(document, {
      anchor: { blockId: block.id, offset: 3 }, focus: { blockId: block.id, offset: 4 },
    }, 'Review b', { documentId: document.id, userId: 'local-user', displayName: 'Editor' }, '2026-01-01T00:00:00.000Z')
    const inserted = editCodeBlockText(document, collapsedSelection({ blockId: block.id, offset: 1 }), { text: '\n\t' })
    assert.equal(inserted.focus.offset, 3)
    assert.equal(codeBlockData(block).source, 'a\n\t😀b')
    assert.deepEqual(document.contentControls.map(({ startOffset, endOffset }) => ({ startOffset, endOffset })), [{ startOffset: 5, endOffset: 6 }])
    assert.deepEqual(comment.anchor[0], { blockId: block.id, startOffset: 5, endOffset: 6, text: 'b' })
    assert.equal(documentThreadCommentAnchorStatus(document, comment), 'current')
    editCodeBlockText(document, inserted, { deleteDirection: 1 })
    assert.equal(codeBlockData(block).source, 'a\n\tb')
    assert.equal(document.contentControls[0].id, control.id)
    assert.deepEqual(comment.anchor[0], { blockId: block.id, startOffset: 3, endOffset: 4, text: 'b' })
    assert.equal(documentThreadCommentAnchorStatus(document, comment), 'current')
  })

  test('code source and all anchors remain unchanged when a content or wrapper lock rejects the edit', () => {
    for (const lock of ['contentLocked', 'sdtContentLocked', 'controlLocked']) {
      const document = createBlankDocument()
      const block = insertCodeBlock(document, document.blocks[0].id, 'abc', 'plain')
      createDocumentContentControl(document, { type: 'text', blockId: block.id, startOffset: 1, endOffset: 2, lock })
      const before = structuredClone(document)
      const selection = { anchor: { blockId: block.id, offset: 1 }, focus: { blockId: block.id, offset: 2 } }
      assert.throws(() => editCodeBlockText(document, selection, { text: lock === 'controlLocked' ? '' : 'X' }), /locked/)
      assert.deepEqual(document, before)
    }
  })

  test('full-source updates retain anchors outside the changed substring and enforce locks on the changed substring', () => {
    const document = createBlankDocument()
    const block = insertCodeBlock(document, document.blocks[0].id, 'let name = 1', 'typescript')
    createDocumentContentControl(document, { type: 'text', blockId: block.id, startOffset: 4, endOffset: 8, lock: 'contentLocked' })
    assert.equal(updateCodeBlock(document, block.id, { source: 'let name = 22' }), true)
    assert.deepEqual(document.contentControls.map(({ startOffset, endOffset }) => [startOffset, endOffset]), [[4, 8]])
    const before = structuredClone(document)
    assert.throws(() => updateCodeBlock(document, block.id, { source: 'let changed = 22' }), /locked/)
    assert.deepEqual(document, before)
  })
})

describe('code tokenizer', () => {
  const tokenizeCode = tokenizeCode2

  // Deferred lexical contracts, never executed in this implementation batch.
  // Each catalogue entry has a language-specific sample as well as source partition assertions.
  const samples = [
    ['plaintext', 'const plain = "text" // still plain', 'plain', 'const plain'],
    ['javascript', 'const value = 42; // js', 'keyword', 'const'],
    ['typescript', 'interface Item { value: number }; const x: Item = { value: 1 }', 'keyword', 'interface'],
    ['json', '{ "active": true, "value": 42 }', 'keyword', 'true'],
    ['markup', '<div class="item">text</div>', 'keyword', 'div'],
    ['css', '/* css */\na { color: red; width: 10px }', 'comment', '/* css */'],
    ['markdown', '# Heading\n\n**bold** and `code`', 'keyword', 'Heading'],
    ['yaml', 'enabled: true\nvalue: 42 # yaml', 'comment', '# yaml'],
    ['sql', 'SELECT value FROM items WHERE id = 42;', 'keyword', 'SELECT'],
    ['bash', '# bash\nif true; then echo "$HOME"; fi', 'keyword', 'if'],
    ['python', 'def value():\n    return "python" # py', 'keyword', 'def'],
    ['java', 'public class Item { int value = 42; }', 'keyword', 'public'],
    ['c', '#include <stdio.h>\nint main(void) { return 42; }', 'keyword', 'int'],
    ['cpp', 'class Item { public: int value = 42; };', 'keyword', 'class'],
    ['csharp', 'namespace Demo { public class Item { int value = 42; } }', 'keyword', 'namespace'],
    ['go', 'package main\nfunc main() { value := 42 }', 'keyword', 'package'],
    ['rust', 'fn main() { let value: i32 = 42; }', 'keyword', 'fn'],
    ['ruby', 'def value\n  puts "ruby"\nend', 'keyword', 'def'],
    ['php', '<?php function value() { return "php"; } ?>', 'keyword', 'function'],
    ['swift', 'func value() -> Int { let x = 42; return x }', 'keyword', 'func'],
    ['kotlin', 'fun value(): Int { val x = 42; return x }', 'keyword', 'fun'],
  ]
  function partition(source, language) {
    const normalized = source.replace(/\r\n?/g, '\n'), tokens = tokenizeCode(source, language)
    assert.equal(tokens.map(token => token.text).join(''), normalized)
    let offset = 0
    for (const token of tokens) {
      assert.equal(token.start, offset); assert.ok(token.end > token.start)
      assert.equal(normalized.slice(token.start, token.end), token.text)
      assert.ok(['plain', 'keyword', 'comment', 'string', 'number', 'operator', 'punctuation'].includes(token.kind))
      offset = token.end
    }
    assert.equal(offset, normalized.length)
    return tokens
  }
  for (const [language, source, kind, signature] of samples) test('fixed Code grammar recognizes a real ' + language + ' sample', () => {
    assert.equal(documentCodeHasGrammar(language), true)
    const tokens = partition(source, language)
    assert.ok(tokens.some(token => token.kind === kind && token.text.includes(signature)), language + ' signature: ' + signature)
    if (language === 'plaintext') assert.ok(tokens.every(token => token.kind === 'plain'))
  })

  test('all fixed language entries have independent semantic samples and explicit lexical-mode configuration', () => {
    assert.deepEqual(samples.map(sample => sample[0]), DOCUMENT_STRUCTURED_CODE_LANGUAGES.map(language => language.value))
    assert.equal(Prism.manual, true); assert.equal(Prism.disableWorkerMessageHandler, true)
  })

  test('nested JavaScript interpolation flattens expression tokens while retaining surrounding string syntax', () => {
    const source = 'const message = `hello ${1 + value} 😀`', tokens = partition(source, 'javascript')
    assert.ok(tokens.some(token => token.kind === 'string' && token.text.includes('hello')))
    assert.ok(tokens.some(token => token.kind === 'number' && token.text.includes('1')))
    assert.ok(tokens.some(token => token.kind === 'operator' && token.text.includes('+')))
  })

  test('markup delegates embedded script and style syntax without turning authoritative source into HTML', () => {
    const source = '<style>/* css */ a { color: red }</style><script>const value = 42;</script>', tokens = partition(source, 'markup')
    assert.ok(tokens.some(token => token.kind === 'comment' && token.text.includes('/* css */')))
    assert.ok(tokens.some(token => token.kind === 'keyword' && token.text.includes('const')))
    assert.ok(tokens.some(token => token.kind === 'number' && token.text.includes('42')))
  })

  test('multiline and escaped literals retain every character after line ending normalization', () => {
    const source = 'value = """first\r\nsecond 😀"""\r\n# last', tokens = partition(source, 'python')
    assert.ok(tokens.some(token => token.kind === 'string' && token.text.includes('first\nsecond 😀')))
    assert.ok(tokens.some(token => token.kind === 'comment' && token.text.includes('# last')))
    partition('const value = "a\\\"b\\nc";', 'javascript')
  })

  test('UTF-16, combining marks, tabs and empty source remain a complete partition in every language', () => {
    for (const language of DOCUMENT_STRUCTURED_CODE_LANGUAGES) {
      const source = '😀e\u0301\t"中😀"\r\n'
      const tokens = partition(source, language.value)
      const normalized = source.replace(/\r\n?/g, '\n')
      assert.ok(tokens.every(token => !/[\uD800-\uDBFF]$/.test(normalized.slice(0, token.end))))
      assert.deepEqual(tokenizeCode('', language.value), [])
    }
  })

  test('language aliases are lexical-only and unsupported author values survive editing and serialization', () => {
    for (const [alias, language] of [[' TypeScript ', 'typescript'], ['HTML', 'markup'], ['C++', 'cpp'], ['c#', 'csharp'], ['yml', 'yaml']]) {
      assert.equal(documentCodeGrammarLanguage(alias), language)
      assert.deepEqual(tokenizeCode('x = 42;', alias), tokenizeCode('x = 42;', language))
    }
    for (const author of ['constructor', 'toString', '__proto__']) {
      assert.equal(documentCodeGrammarLanguage(author), undefined)
      assert.equal(documentCodeHasGrammar(author), false)
      assert.deepEqual(tokenizeCode('x = 42;', author), [{ kind: 'plain', text: 'x = 42;', start: 0, end: 7 }])
    }
    const model = createBlankDocument(), author = ' Vendor.Language / 2026 ', block = createCodeBlock('a😀b', author)
    block.metadata.codeBlock.authorExtension = { vendor: 'retained' }; model.blocks = [block]
    assert.equal(documentCodeHasGrammar(author), false)
    assert.deepEqual(partition('a😀b', author), [{ kind: 'plain', text: 'a😀b', start: 0, end: 4 }])
    assert.equal(updateCodeBlock(model, block.id, { lineNumbers: true }), true)
    assert.equal(codeBlockData(model.blocks[0]).language, author)
    assert.deepEqual(model.blocks[0].metadata.codeBlock.authorExtension, { vendor: 'retained' })
    assert.equal(codeBlockData(JSON.parse(JSON.stringify(model)).blocks[0]).language, author)
  })
})
