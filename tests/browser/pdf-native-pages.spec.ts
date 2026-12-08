import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test('native PDF pages persist edits, selected order and independent unit permissions', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const original = officeAPI.createPdf({ id: 'pdf-source', name: 'Pagination', width: 360, height: 540 })
    original.changePages({ type: 'insert', index: 1, id: 'wide', width: 720, height: 360 })
    original.changePages({ type: 'insert', index: 2, id: 'spare', width: 400, height: 600 })
    const source = await original.exportPdf()

    const imported = await officeAPI.openPdf(source, { id: 'pdf-edited' })
    const [first, wide, spare] = imported.getPages()
    imported.changePages({ type: 'move', pageId: wide!.id, index: 0 })
    imported.changePages({ type: 'rotate', pageId: wide!.id, degrees: 90 })
    imported.changePages({ type: 'delete', pageId: spare!.id })
    const didUndo = imported.undo()
    const countAfterUndo = imported.getPages().length
    const didRedo = imported.redo()

    const guard = officeAPI.registerPdfPermissionProvider(imported.getId(), ({ action }) => action !== 'export')
    const viewAllowed = imported.can('view'), exportAllowed = imported.can('export')
    const exportDenied = await imported.exportPdf().then(() => false, () => true)
    guard.dispose()
    const edited = await officeAPI.exportPdfAsync(imported.getId())
    const reopened = await officeAPI.openPdf(edited, { id: 'pdf-edit-reopen', makeCurrent: false })

    const extracted = await imported.exportPdf({ pageIds: [first!.id, wide!.id] })
    const extractedReopen = await officeAPI.openPdf(extracted, { id: 'pdf-extracted', makeCurrent: false })
    const snapshot = imported.save()
    imported.changePages({ type: 'insert', index: 0, id: 'source-paper' })
    const inserted = imported.getPages()[0]!
    const pending = imported.exportPdf().then(() => 'resolved', error => (error as Error).name)
    officeAPI.closePdf(imported.getId())
    const restored = await officeAPI.restorePdf(snapshot)
    const oldTask = await pending
    return {
      inputType: source.type,
      originalPages: original.getPages().length,
      reopened: reopened.getPages().map(({ width, height, rotation }) => [width, height, rotation]),
      extracted: extractedReopen.getPages().map(({ width, height, rotation }) => [width, height, rotation]),
      restored: restored.getPages().map(page => page.id),
      defaultPaper: [inserted.width, inserted.height],
      didUndo, didRedo, countAfterUndo, viewAllowed, exportAllowed, exportDenied, oldTask,
    }
  })

  expect(result).toEqual({
    inputType: 'application/pdf',
    originalPages: 3,
    reopened: [[720, 360, 90], [360, 540, 0]],
    extracted: [[360, 540, 0], [720, 360, 90]],
    restored: ['page-2', 'page-1'],
    defaultPaper: [360, 540],
    didUndo: true, didRedo: true, countAfterUndo: 3, viewAllowed: true,
    exportAllowed: false, exportDenied: true, oldTask: 'AbortError',
  })
})
