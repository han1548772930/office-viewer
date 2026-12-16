import { evaluateWorkbench } from './helpers/workbench-runtime'
import { expect, test } from '@playwright/test'

// Native OOXML + password Worker + Canvas/Workbench drafts; run in unified validation.
for (const mode of ['readOnly', 'comments', 'forms'] as const) test(`${mode} survives native DOCX reopen and enforces the active editing channel`, async ({ page }) => {
  page.on('pageerror', error => console.error(error.stack ?? error.message))
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await expect(bridge).toBeVisible()

  const initial = await evaluateWorkbench(page, async ({ officeAPI }, mode) => {
    const active = officeAPI.getActiveDocument()
    if (!active) throw new Error('Expected an active document')
    const source = active.getModel()
    const paragraph = source.blocks.find(block => block.type === 'paragraph')!
    const text = 'Editable value'
    const input = { ...source, blocks: [{ ...paragraph, runs: [{ ...paragraph.runs[0]!, text }] }],
      contentControls: [{ id: 'answer', type: 'text' as const, alias: '答复', blockId: paragraph.id, startOffset: 0, endOffset: text.length, value: text }] }
    const original = await officeAPI.exportDocBySnapshotAsync(input)
    const unlockedId = original && await officeAPI.importDocToUnitIdAsync(original)
    const unlocked = unlockedId && officeAPI.getDocument(unlockedId)
    if (!unlocked || !await unlocked.setDocumentProtection(mode, 'password')) throw new Error('Could not set native protection')
    const protectedFile = await officeAPI.exportDocByUnitIdAsync(unlocked.id)
    const id = protectedFile && await officeAPI.importDocToUnitIdAsync(protectedFile)
    const document = id && officeAPI.getDocument(id)
    if (!document) throw new Error('Could not reopen protected DOCX')
    const [answer] = document.getModel().contentControls ?? []
    if (!answer) throw new Error('The native form field did not map')
    const selection = { anchor: { blockId: answer.blockId, offset: 0 }, focus: { blockId: answer.blockId, offset: answer.endOffset } }
    document.setInputSelection(selection)
    return { native: document.getReviewState().nativeProtection, text: document.getText().trim() }
  }, mode)
  expect(initial).toEqual({ native: { mode, enforced: true, reviewOnly: false, passwordRequired: true }, text: 'Editable value' })
  await expect(bridge).toHaveAttribute('readonly', '')
  await bridge.focus(); await page.keyboard.insertText(' outside')

  if (mode === 'forms') {
    await page.getByRole('button', { name: '编辑答复', exact: true }).click()
    const editor = page.getByRole('dialog', { name: '答复', exact: true })
    await editor.getByRole('textbox', { name: '答复' }).fill('填写🙂')
    await editor.getByRole('button', { name: /^确\s*定$/ }).click()
    await expect(editor).toHaveCount(0)
  }

  await page.setViewportSize({ width: 3000, height: 900 })
  await page.getByRole('tab', { name: '协作', exact: true }).click()
  await expect(page.locator('[data-ribbon-item="doc-review-toggle"] button:visible').first()).toBeDisabled()
  await expect(page.locator('[data-ribbon-item="doc-review-open"] button:visible').first()).toBeEnabled()

  if (mode === 'comments') {
    await evaluateWorkbench(page, ({ officeAPI }) => {
      const document = officeAPI.getActiveDocument()!, answer = document.getModel().contentControls![0]!
      document.setInputSelection({ anchor: { blockId: answer.blockId, offset: 0 }, focus: { blockId: answer.blockId, offset: 2 } })
    })
    await page.getByRole('tab', { name: /^插\s*入$/ }).click()
    await page.locator('[data-ribbon-item="doc-comment-add"] button:visible').first().click()
    const composer = page.locator('.document-comments__composer')
    await expect(composer.getByRole('textbox')).toBeFocused()
    await composer.getByRole('textbox').pressSequentially('Ribbon comment')
    await composer.getByRole('button').click()
    await expect(page.locator('.document-comments__thread')).toContainText('Ribbon comment')
    const roundtrip = await evaluateWorkbench(page, ({ officeAPI }) => {
      const doc = officeAPI.getActiveDocument()!
      const threads = () => Object.values(doc.getModel().comments ?? {}).filter(thread => thread.messages[0]?.text === 'Ribbon comment')
      const ref = threads()[0]?.referenceText
      doc.undo()
      const removed = !threads().length
      doc.redo()
      return { ref, removed, restored: threads().length, text: doc.getText().trim() }
    })
    expect(roundtrip).toEqual({ ref: 'Ed', removed: true, restored: 1, text: 'Editable value' })
  }

  const result = await evaluateWorkbench(page, async ({ officeAPI }, mode) => {
    const document = officeAPI.getActiveDocument()!
    const model = document.getModel(), [answer] = model.contentControls ?? []
    if (!answer) throw new Error('The form field disappeared')
    let comment = false
    try { comment = document.editThreadComment({ kind: 'create', text: 'Test thread', selection: {
      anchor: { blockId: answer.blockId, offset: 0 }, focus: { blockId: answer.blockId, offset: 2 },
    } }).changed } catch (error) { if (mode === 'comments') throw error }
    const text = document.getText().trim()
    const before = document.getHistoryGeneration()
    let rejected = false
    try { await document.setDocumentProtection(null, 'wrong') } catch { rejected = true }
    const sameHistory = before === document.getHistoryGeneration()
    const removed = await document.setDocumentProtection(null, 'password')
    const output = await officeAPI.exportDocByUnitIdAsync(document.id)
    const reopenedId = output && await officeAPI.importDocToUnitIdAsync(output), reopened = reopenedId && officeAPI.getDocument(reopenedId)
    if (!reopened) throw new Error('Could not reopen with protection removed')
    return { comment, text, rejected, sameHistory, removed, protection: reopened.getReviewState().nativeProtection,
      reopenedText: reopened.getText().trim() }
  }, mode)
  expect(result).toEqual({ comment: mode === 'comments', text: mode === 'forms' ? '填写🙂' : 'Editable value', rejected: true,
    sameHistory: true, removed: true, protection: { mode, enforced: false, reviewOnly: false, passwordRequired: false },
    reopenedText: mode === 'forms' ? '填写🙂' : 'Editable value' })
})

test('an XML-backed form fill persists permitted aliases and atomically rejects a locked alias', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const result = await evaluateWorkbench(page, async ({ studio, officeAPI }) => {
    const original = officeAPI.getActiveDocument()!.getModel()
    const paragraph = original.blocks.find(block => block.type === 'paragraph')!
    const blocks = ['origin', 'locked'].map(id => ({ ...paragraph, id, runs: [{ ...paragraph.runs[0]!, id: `${id}-r`, text: 'old' }] }))
    const storeItemID = '{FORMSTORE}'
    const model = studio.createDocument({ ...original, id: undefined, blocks,
      customXmlParts: [{ partName: 'customXml/item.xml', storeItemID, xml: '<data><value>old</value></data>' }],
      contentControls: [{ id: 'origin', type: 'text', blockId: 'origin', startOffset: 0, endOffset: 3, value: 'old',
        dataBinding: { storeItemID, xpath: '/data/value', cachedResult: 'old', dirty: false } },
      { id: 'locked', type: 'text', blockId: 'locked', startOffset: 0, endOffset: 3, value: 'old', lock: 'contentLocked',
        dataBinding: { storeItemID, xpath: '/data/value/text()', cachedResult: 'old', dirty: false } }],
      metadata: { ...original.metadata, documentReviewProtection: { edit: 'forms', enforcement: '1' } } }, true)
    const document = officeAPI.getDocument(model.id!)!
    const before = JSON.stringify(document.getModel()), revision = document.getModelRevision()
    let denied = false
    try { document.executeContentControlCommand('doc.command.set-content-control-value', { controlId: 'origin', value: 'Changed' }) }
    catch (error) { denied = error instanceof Error && /locked|控件/.test(error.message) }
    const unchanged = before === JSON.stringify(document.getModel()), sameRevision = revision === document.getModelRevision()
    const source = document.getModel()
    const permitted = studio.createDocument({ ...source, id: undefined,
      contentControls: source.contentControls?.map(control => ({ ...control, lock: 'unlocked' as const })) }, true)
    const bothEditable = officeAPI.getDocument(permitted.id!)!
    const changed = bothEditable.executeContentControlCommand('doc.command.set-content-control-value', { controlId: 'origin', value: 'Changed' })
    const changedModel = bothEditable.getModel()
    return { denied, unchanged, sameRevision, changed, values: changedModel.contentControls?.map(control => control.value), xml: changedModel.customXmlParts?.[0]?.xml }
  })
  expect(result).toEqual({ denied: true, unchanged: true, sameRevision: true, changed: true, values: ['Changed', 'Changed'],
    xml: '<data><value>Changed</value></data>' })
})
