import { evaluateWorkbench } from './helpers/workbench-runtime'
import { expect, test } from '@playwright/test'

// A source file and any existing-changes confirmation belong to one revision of the original.
for (const mode of ['compare', 'combine'] as const) test(`an open ${mode} draft cannot follow edits to its original`, async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await page.setViewportSize({ width: 2400, height: 960 })
  const bytes = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const doc = officeAPI.getActiveDocument()!
    const file = await officeAPI.exportDocBySnapshotAsync(doc.getModel())
    if (!file) throw new Error('Cannot prepare revised DOCX')
    return [...new Uint8Array(await file.arrayBuffer())]
  })
  const revised = { name: 'revised.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(bytes) }
  const title = mode === 'compare' ? '比较文档' : '合并文档修订'
  await page.getByRole('tab', { name: '协作' }).click()
  const entry = page.getByTestId('workbench-ribbon').locator(`[data-ribbon-item="doc-review-${mode}"] button:visible`).first()
  await entry.click()
  const dialog = page.getByRole('dialog', { name: title, exact: true })
  const submit = dialog.getByRole('button', { name: mode === 'compare' ? /^比\s*较$/ : /^合\s*并$/ })
  const author = dialog.getByLabel('新增修订的作者（可选）')
  await dialog.locator('input[type=file]').setInputFiles(revised)
  await author.fill('Old draft')
  await expect(submit).toBeEnabled()

  const edited = await evaluateWorkbench(page, ({ officeAPI }) => {
    const doc = officeAPI.getActiveDocument()!
    if (!doc.getTextRange(0, 0).setText('Changed original')) throw new Error('Cannot edit original')
    return { revision: doc.getModelRevision(), history: doc.getHistoryGeneration(), text: doc.getText() }
  })
  await expect(dialog.getByText('原稿已更改，请关闭后重新打开。', { exact: true })).toBeVisible()
  await expect(submit).toBeDisabled()
  await expect(author).toBeDisabled()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()

  await entry.click()
  await expect(author).toBeEnabled()
  await expect(author).toHaveValue('')
  await expect(submit).toBeDisabled()
  await dialog.locator('input[type=file]').setInputFiles(revised)
  await expect(submit).toBeEnabled()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const doc = officeAPI.getActiveDocument()!
    return { revision: doc.getModelRevision(), history: doc.getHistoryGeneration(), text: doc.getText() }
  })).toEqual(edited)
})

// Draft: real parser and writer Workers, Review menu, content history and reimport.
for (const originalSource of ['facade', 'workbench'] as const) {
test(`compare two files from ${originalSource}, undo and reopen native Word changes`, async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const files = await evaluateWorkbench(page, async ({ officeAPI }, origin) => {
    const active = officeAPI.getActiveDocument()!
    const source = active.getModel()
    const block = source.blocks.find(item => item.type === 'paragraph')!
    const author = (name: string, text: string) => ({ ...source, id: undefined, name, blocks: [{ ...block, id: 'review-p', metadata: {},
      runs: [{ id: 'review-r', text, bold: false, italic: false, underline: false, strike: false, color: '#1f2937', fontFamily: 'Aptos', fontSize: 11 }] }],
      metadata: { creator: name === 'revised.docx' ? 'Review Alice' : 'Original Author' }, comments: undefined })
    const original = await officeAPI.exportDocBySnapshotAsync(author('original.docx', 'Characters stay.'))
    const revised = await officeAPI.exportDocBySnapshotAsync(author('revised.docx', 'Character stay.'))
    if (!original || !revised) throw new Error('Cannot create comparison documents')
    if (origin === 'facade' && !await officeAPI.importDocToUnitIdAsync(original)) throw new Error('Facade import failed')
    return { original: [...new Uint8Array(await original.arrayBuffer())], revised: [...new Uint8Array(await revised.arrayBuffer())] }
  }, originalSource)
  if (originalSource === 'workbench') {
    await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: 'original.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(files.original) })
    await expect.poll(() => evaluateWorkbench(page, async ({ officeAPI }) => {
      return officeAPI.getActiveDocument()?.getText().trim()
    })).toBe('Characters stay.')
  }
  await page.getByRole('tab', { name: '协作' }).click()
  await page.getByRole('button', { name: '比较文档', exact: true }).click()
  const comparison = page.getByRole('dialog', { name: '比较文档', exact: true })
  await comparison.locator('input[type=file]').setInputFiles({ name: 'revised.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(files.revised) })
  await comparison.getByRole('button', { name: /^比\s*较$/ }).click()
  await expect(comparison).toHaveCount(0)
  const reviews = page.getByRole('list', { name: '修订列表' })
  await expect(reviews.getByRole('listitem')).toHaveCount(2)
  await expect(reviews.getByText('Characters', { exact: true })).toBeVisible()
  await expect(reviews.getByText('Character', { exact: true })).toBeVisible()

  const history = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const original = officeAPI.getActiveDocument()!
    const afterCompare = original.getText().trim()
    const undone = original.undo(), afterUndo = original.getText().trim(), noPending = original.getReviewState().items.length
    const redone = original.redo()
    const saved = await officeAPI.exportDocByUnitIdAsync(original.id)
    const id = saved && await officeAPI.importDocToUnitIdAsync(saved), reopened = id && officeAPI.getDocument(id)
    if (!reopened) throw new Error('Could not reopen comparison DOCX')
    const reopenedChanges = reopened.getReviewState().items.map(item => [item.kind, item.author, item.text])
    const reject = reopened.resolveRevisions('reject', { all: true }).resolved.length
    const afterReject = reopened.getText().trim(), undoReject = reopened.undo()
    const accept = reopened.resolveRevisions('accept', { all: true }).resolved.length
    return { afterCompare, undone, afterUndo, noPending, redone, reopenedChanges, reject, afterReject, undoReject, accept,
      final: reopened.getText().trim(), pending: reopened.getReviewState().items.length }
  })
  expect(history).toEqual({ afterCompare: 'Character stay.', undone: true, afterUndo: 'Characters stay.', noPending: 0, redone: true,
    reopenedChanges: [['deletion', 'Review Alice', 'Characters'], ['insertion', 'Review Alice', 'Character']],
    reject: 2, afterReject: 'Characters stay.', undoReject: true, accept: 2, final: 'Character stay.', pending: 0 })
})
}

test('combine two DOCX branches and reopen both authors without replacing the working document', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const model = officeAPI.getActiveDocument()!.getModel(), block = model.blocks.find(item => item.type === 'paragraph')!
    const file = async (name: string, text: string, addition: string, author: string) => {
      const startOffset = text.indexOf(addition)
      return officeAPI.exportDocBySnapshotAsync({ ...model, id: undefined, name, comments: undefined,
        blocks: [{ ...block, id: 'combine-p', metadata: {}, runs: [{ ...block.runs[0]!, id: 'combine-r', text }] }],
        metadata: { documentRevisions: { version: 1, tracking: false, unresolved: [], changes: [{ kind: 'insertion', id: 'same-id', blockId: 'combine-p',
          author, date: '2026-12-05T00:00:00Z', startOffset, endOffset: startOffset + addition.length }] } } })
    }
    const original = await file('original.docx', 'red warm amber green', 'warm ', 'Alice')
    const revised = await file('revised.docx', 'red amber deep green', 'deep ', 'Rae')
    const id = original && await officeAPI.importDocToUnitIdAsync(original), working = id && officeAPI.getDocument(id)
    if (!working || !revised) throw new Error('Cannot create combination fixtures')
    const before = working.id
    const combined = await working.combineDocument(revised)
    const unchangedTarget = officeAPI.getActiveDocument()?.id === before
    const output = await officeAPI.exportDocByUnitIdAsync(working.id)
    const reopenedId = output && await officeAPI.importDocToUnitIdAsync(output), reopened = reopenedId && officeAPI.getDocument(reopenedId)
    if (!reopened) throw new Error('Cannot reopen combined DOCX')
    return { unchangedTarget, combined, text: reopened.getText().trim(), changes: reopened.getReviewState().items.map(item => [item.author, item.date, item.text]) }
  })
  expect(result).toEqual({ unchangedTarget: true, combined: { changed: true, insertions: 2, deletions: 0, acceptedExisting: 0 },
    text: 'red warm amber deep green', changes: [['Alice', '2026-12-05T00:00:00Z', 'warm '], ['Rae', '2026-12-05T00:00:00Z', 'deep ']] })
})


test('URL comparison downloads DOCX and uses the same working document and review list', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const fixture = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const model = officeAPI.getActiveDocument()!.getModel(), block = model.blocks.find(item => item.type === 'paragraph')!
    const file = (name: string, text: string) => officeAPI.exportDocBySnapshotAsync({ ...model, id: undefined, name,
      blocks: [{ ...block, id: 'url-p', metadata: {}, runs: [{ ...block.runs[0]!, id: 'url-r', text }] }], metadata: {}, comments: undefined })
    const original = await file('url-original.docx', 'Alpha beta'), revision = await file('revision.docx', 'Gamma beta')
    const unitId = original && await officeAPI.importDocToUnitIdAsync(original)
    if (!unitId || !revision) throw new Error('Cannot prepare URL comparison documents')
    return { unitId, bytes: [...new Uint8Array(await revision.arrayBuffer())] }
  })
  await page.route('**/office-review/revision', route => route.fulfill({ body: Buffer.from(fixture.bytes), contentType: 'application/octet-stream' }))
  await page.getByRole('tab', { name: '协作' }).click()
  await page.getByRole('button', { name: '比较文档', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '比较文档', exact: true })
  const source = dialog.getByRole('combobox', { name: '修订稿来源' })
  await source.click()
  await source.press('ArrowDown')
  await source.press('Enter')
  await dialog.getByRole('textbox', { name: '修订稿地址' }).fill(new URL('/office-review/revision', page.url()).href)
  await dialog.getByRole('button', { name: /^比\s*较$/ }).click()
  await expect(dialog).toHaveCount(0)
  await expect(page.getByRole('list', { name: '修订列表' }).getByText('Gamma', { exact: true })).toBeVisible()
  const active = await evaluateWorkbench(page, async ({ officeAPI }) => {
    return officeAPI.getActiveDocument()?.id
  })
  expect(active).toBe(fixture.unitId)
})


test('compare, reopen and reject a manual break and tab in the same DOCX paragraph', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const model = officeAPI.getActiveDocument()!.getModel(), block = model.blocks.find(item => item.type === 'paragraph')!
    const file = (name: string, text: string) => officeAPI.exportDocBySnapshotAsync({ ...model, id: undefined, name,
      blocks: [{ ...block, id: 'break-p', metadata: {}, runs: [{ ...block.runs[0]!, id: 'break-r', text }] }], metadata: {}, comments: undefined })
    const original = await file('soft-original.docx', 'A\u2028🙂Z'), revised = await file('soft-revised.docx', 'A\t🙂Z')
    const id = original && await officeAPI.importDocToUnitIdAsync(original), working = id && officeAPI.getDocument(id)
    if (!working || !revised) throw new Error('Cannot prepare native break comparison')
    const comparison = await working.compareDocument(revised, { granularity: 'character' })
    const output = await officeAPI.exportDocByUnitIdAsync(working.id)
    const reopenedId = output && await officeAPI.importDocToUnitIdAsync(output), reopened = reopenedId && officeAPI.getDocument(reopenedId)
    if (!reopened) throw new Error('Cannot reopen native break revisions')
    const runText = () => reopened.getModel().blocks[0]!.runs.map(run => run.text).join('')
    const changes = reopened.getReviewState().items.map(item => [item.kind, item.text])
    const current = runText(), rejected = reopened.resolveRevisions('reject', { all: true }).resolved.length
    return { comparison, changes, current, rejected, restored: runText(), paragraphs: reopened.getModel().blocks.length }
  })
  expect(result).toEqual({ comparison: { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 },
    changes: [['deletion', '\u2028'], ['insertion', '\t']], current: 'A\t🙂Z', rejected: 2, restored: 'A\u2028🙂Z', paragraphs: 1 })
})


test('host storage compares a matching cell and restores its original text after a native DOCX reimport', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const model = officeAPI.getActiveDocument()!.getModel(), paragraph = model.blocks.find(item => item.type === 'paragraph')!
    const block = (id: string, text: string) => ({ ...paragraph, id, metadata: {}, runs: [{ ...paragraph.runs[0]!, id: `${id}-run`, text }] })
    const file = (name: string, text: string) => officeAPI.exportDocBySnapshotAsync({ ...model, id: undefined, name, comments: undefined,
      metadata: {}, blocks: [block('cover', 'Cover'), { ...block('table', ''), type: 'table', runs: [], metadata: { table: { rows: [
        { id: 'row', cells: [{ id: 'left', blocks: [block('left-paragraph', 'Left')], style: {}, rowSpan: 1, colSpan: 1, columnIndex: 0 },
          { id: 'right', blocks: [block('right-paragraph', text)], style: {}, rowSpan: 1, colSpan: 1, columnIndex: 1 }] },
      ] } } }] })
    const original = await file('storage-original.docx', 'Right old'), revised = await file('storage-revised.docx', 'Right new')
    const id = original && await officeAPI.importDocToUnitIdAsync(original), working = id && officeAPI.getDocument(id)
    if (!working || !revised) throw new Error('Cannot prepare two native DOCX tables')
    let source: unknown
    const registration = officeAPI.bindDocumentComparisonStorageProvider(({ mode, unitId, signal }) => {
      source = [mode, unitId === id, signal.aborted]
      return revised
    })
    let compared
    try {
      if (!working.hasDocumentComparisonStorage()) throw new Error('The instance provider is not reachable')
      compared = await working.compareDocument({ kind: 'storage' }, { reviewer: 'Host editor' })
    } finally { registration.dispose() }
    const availableAfterDispose = working.hasDocumentComparisonStorage()
    const output = await officeAPI.exportDocByUnitIdAsync(working.id)
    const reopenedId = output && await officeAPI.importDocToUnitIdAsync(output), reopened = reopenedId && officeAPI.getDocument(reopenedId)
    if (!reopened) throw new Error('Cannot reopen a revised table')
    const cellText = () => {
      const table = reopened.getModel().blocks.find(item => item.type === 'table')?.metadata.table as { rows: Array<{ cells: Array<{ blocks: Array<{ runs: Array<{ text: string }> }> }> }> }
      return table.rows[0]!.cells.map(cell => cell.blocks[0]!.runs.map(run => run.text).join(''))
    }
    const items = reopened.getReviewState().items.map(item => [item.kind, item.author, item.selection.anchor.col, item.text])
    const current = cellText(), rejected = reopened.resolveRevisions('reject', { all: true }).resolved.length
    return { source, compared, availableAfterDispose, items, current, rejected, restored: cellText() }
  })
  expect(result).toEqual({ source: ['compare', true, false], compared: { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 },
    availableAfterDispose: false, items: [['deletion', 'Host editor', 1, 'old'], ['insertion', 'Host editor', 1, 'new']],
    current: ['Left', 'Right new'], rejected: 2, restored: ['Left', 'Right old'] })
})


test('locate and resolve whole paragraph changes after saving and reopening a comparison DOCX', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const revisedBytes = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const model = officeAPI.getActiveDocument()!.getModel(), paragraph = model.blocks.find(item => item.type === 'paragraph')!
    const file = (name: string, lines: string[]) => officeAPI.exportDocBySnapshotAsync({ ...model, id: undefined, name, comments: undefined,
      blocks: lines.map((text, i) => ({ ...paragraph, id: `whole-${i}`, metadata: {},
        runs: [{ ...paragraph.runs[0]!, id: `whole-run-${i}`, bold: text.startsWith('Retired'), text }] })),
      metadata: { creator: 'Paragraph Reviewer' } })
    const original = await file('whole-original.docx', ['Retired 🙂', 'Cover', 'Middle', 'End'])
    const revised = await file('whole-revised.docx', ['Cover', 'Middle', 'Inserted 🙂', 'End'])
    if (!original || !revised || !await officeAPI.importDocToUnitIdAsync(original)) throw new Error('Cannot prepare paragraph fixture')
    return [...new Uint8Array(await revised.arrayBuffer())]
  })
  await page.getByRole('tab', { name: '协作' }).click()
  await page.getByRole('button', { name: '比较文档', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '比较文档', exact: true })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'whole-revised.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(revisedBytes) })
  await dialog.getByRole('button', { name: /^比\s*较$/ }).click()
  const list = page.getByRole('list', { name: '修订列表' })
  await expect(list.getByText('删除段落', { exact: true })).toBeVisible()
  await expect(list.getByText('插入段落', { exact: true })).toBeVisible()
  await list.getByRole('listitem').filter({ hasText: 'Retired 🙂' }).getByRole('button', { name: /^定\s*位$/ }).click()
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const original = officeAPI.getActiveDocument()!
    const lines = (doc: typeof original) => doc.getModel().blocks.map(block => block.runs.map(run => run.text).join(''))
    const undoCompare = original.undo(), undone = lines(original), redoCompare = original.redo()
    const saved = await officeAPI.exportDocByUnitIdAsync(original.id)
    const id = saved && await officeAPI.importDocToUnitIdAsync(saved), reopened = id && officeAPI.getDocument(id)
    if (!reopened) throw new Error('Cannot reopen pending paragraph DOCX')
    const state = reopened.getReviewState(), pending = state.items.map(item => [item.scope, item.kind, item.author, item.text])
    const candidate = lines(reopened)
    const removed = state.items.find(item => item.scope === 'paragraph' && item.kind === 'deletion')!
    const live = reopened.getModel().blocks.find(block => block.id === removed.selection.anchor.blockId)
    const anchorText = live?.runs.map(run => run.text).join(''), anchorOffset = removed.selection.anchor.offset
    const reject = reopened.resolveRevisions('reject', { id: removed.id }).resolved.length
    const restore = reopened.getModel().blocks[0]?.runs[0]?.bold
    const undoReject = reopened.undo(), redoReject = reopened.redo(), afterRedo = lines(reopened)
    reopened.undo()
    const accepted = reopened.resolveRevisions('accept', { all: true }).resolved.length
    const finalDocx = await officeAPI.exportDocByUnitIdAsync(reopened.id)
    const finalId = finalDocx && await officeAPI.importDocToUnitIdAsync(finalDocx), final = finalId && officeAPI.getDocument(finalId)
    if (!final) throw new Error('Cannot reopen accepted paragraph DOCX')
    return { undoCompare, undone, redoCompare, candidate, pending, unresolved: state.unresolved, anchorText, anchorOffset,
      reject, restore, undoReject, redoReject, afterRedo, accepted, final: lines(final), finalPending: final.getReviewState().items.length }
  })
  expect(result).toEqual({ undoCompare: true, undone: ['Retired 🙂', 'Cover', 'Middle', 'End'], redoCompare: true,
    candidate: ['Cover', 'Middle', 'Inserted 🙂', 'End'],
    pending: [['paragraph', 'deletion', 'Paragraph Reviewer', 'Retired 🙂'], ['paragraph', 'insertion', 'Paragraph Reviewer', 'Inserted 🙂']],
    unresolved: 0, anchorText: 'Cover', anchorOffset: 0, reject: 1, restore: true, undoReject: true, redoReject: true,
    afterRedo: ['Retired 🙂', 'Cover', 'Middle', 'Inserted 🙂', 'End'], accepted: 2,
    final: ['Cover', 'Middle', 'Inserted 🙂', 'End'], finalPending: 0 })
})
