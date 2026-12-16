import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test('native page copies keep independent stories and review threads through undo, redo and PDF reopening', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const original = officeAPI.createPdf({ name: 'Independent page copies', width: 360, height: 540 })
    const first = original.getPageByIndex(0)!, other = original.insertPage()!
    const paragraph = first.insertParagraph({ left: 40, top: 60, width: 240, height: 100, text: 'Original story' })
    paragraph.setBlockTextRangeStyle(paragraph.getBlocks()[0]!.id, 0, 8, { bold: true, fontFamily: 'Courier' })
    first.addLink({ x: .1, y: .4, width: .2, height: .05 }, { kind: 'page', pageId: first.getId() })
    first.addLink({ x: .5, y: .4, width: .2, height: .05 }, { kind: 'page', pageId: other.getId() })
    const note = first.addAnnotation({ kind: 'text', bounds: [.75, .1, .8, .15], content: 'Original note' })!
    first.addAnnotation({ kind: 'text', bounds: [.75, .1, .8, .15], content: 'Original reply', parentId: note })
    const pdf = await officeAPI.openPdf(await original.exportPdf(), { makeCurrent: false })
    const before = pdf.getPages().map(page => page.id), sourcePage = pdf.getPageByIndex(0)!, revision = pdf.getRevision()
    const copy = await sourcePage.copyAsync()
    if (!copy) throw new Error('The native copy was not accepted')
    const order = pdf.getPages().map(page => page.id), copied = pdf.getPageById(copy.pageId)!
    const originalParagraph = sourcePage.getParagraphs()[0]!, copiedParagraph = copied.getParagraphs()[0]!
    const independent = originalParagraph.getId() !== copiedParagraph.getId()
      && originalParagraph.getBlocks()[0]!.id !== copiedParagraph.getBlocks()[0]!.id
    const copiedNotes = copied.getAnnotations(), copiedParent = copiedNotes.find(note => note.content === 'Original note')!
    const copiedReply = copiedNotes.find(note => note.content === 'Original reply')!
    const links = copied.getLinks().map(link => link.target)
    const copyRevision = pdf.getRevision() - revision
    const undo = pdf.undo(), undoOrder = pdf.getPages().map(page => page.id), redo = pdf.redo()
    const editor = pdf.getPageById(copy.pageId)!.getParagraphs()[0]!
    editor.setBlockText(editor.getBlocks()[0]!.id, 'Independent story')
    const reopened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    const allParagraphs = reopened.getPages().map((_, index) => reopened.getPageByIndex(index)!.getParagraphs().map(paragraph => paragraph.getBlocks()[0]!.text))
    const reopenedLinks = reopened.getPageByIndex(1)!.getLinks().map(link => link.target)
    return { before, order, copyId: copy.pageId, copyRevision, independent, undo, undoOrder, redo,
      thread: copiedReply.parentId === copiedParent.id && copiedParent.id !== note, links, allParagraphs,
      reopenedLinks, reopenedIds: reopened.getPages().map(page => page.id), warnings: copy.warnings }
  })
  expect(result.order).toEqual([result.before[0], result.copyId, result.before[1]])
  expect(result.copyRevision).toBe(1)
  expect([result.independent, result.thread, result.undo, result.redo]).toEqual([true, true, true, true])
  expect(result.undoOrder).toEqual(result.before)
  expect(result.links).toEqual([{ kind: 'page', pageId: result.copyId, destination: { kind: 'fit' } }, { kind: 'page', pageId: result.before[1], destination: { kind: 'fit' } }])
  expect(result.allParagraphs).toEqual([['Original story'], ['Independent story'], []])
  expect(result.reopenedLinks).toEqual([{ kind: 'page', pageId: result.reopenedIds[1], destination: { kind: 'fit' } }, { kind: 'page', pageId: result.reopenedIds[2], destination: { kind: 'fit' } }])
  expect(result.warnings).toEqual([])
})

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
      defaultPaper: [inserted.width, inserted.height, inserted.rotation],
      didUndo, didRedo, countAfterUndo, viewAllowed, exportAllowed, exportDenied, oldTask,
    }
  })

  expect(result).toEqual({
    inputType: 'application/pdf',
    originalPages: 3,
    reopened: [[720, 360, 90], [360, 540, 0]],
    extracted: [[360, 540, 0], [720, 360, 90]],
    restored: ['page-2', 'page-1'],
    defaultPaper: [720, 360, 90],
    didUndo: true, didRedo: true, countAfterUndo: 3, viewAllowed: true,
    exportAllowed: false, exportDenied: true, oldTask: 'AbortError',
  })
})

test('native bulk page changes and adjacent blank paper survive snapshot and PDF reopening', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const source = officeAPI.createPdf({ name: 'Mixed paper', width: 360, height: 540 })
    source.insertPage(1, { width: 500, height: 350 })
    source.insertPage(2, { width: 720, height: 360 })
    const pdf = await officeAPI.openPdf(await source.exportPdf())
    const [one, two, three] = pdf.getPages().map(({ id }) => id) as [string, string, string]
    const shape = (unit: typeof pdf) => unit.getPages().map(({ width, height, rotation }) => [width, height, rotation])
    const revisions = [pdf.getRevision()]
    pdf.changePages({ type: 'rotate-many', pageIds: [one, three], degrees: 90 })
    revisions.push(pdf.getRevision())
    pdf.changePages({ type: 'reorder', pageIds: [three, two, one] })
    revisions.push(pdf.getRevision())
    pdf.changePages({ type: 'delete-many', pageIds: [one, three] })
    revisions.push(pdf.getRevision())
    const deleted = shape(pdf)
    const undone = pdf.undo()
    const orderAfterUndo = pdf.getPages().map(({ id }) => id)
    const blank = pdf.insertPage(0)!
    const snapshot = pdf.save()
    const pendingPaper = snapshot.pages.find(({ id }) => id === blank.getId())
    officeAPI.closePdf(pdf.getId())
    const restored = await officeAPI.restorePdf(snapshot)
    const reopened = await officeAPI.openPdf(await restored.exportPdf(), { makeCurrent: false })
    return { revisions: revisions.map(revision => revision - revisions[0]!), deleted, undone, orderAfterUndo, expectedOrder: [three, two, one],
      pendingFrame: pendingPaper?.blankFrameSourceIndex, restored: shape(restored), reopened: shape(reopened) }
  })
  expect(result.revisions).toEqual([0, 1, 2, 3])
  expect(result.deleted).toEqual([[500, 350, 0]])
  expect(result.undone).toBe(true)
  expect(result.orderAfterUndo).toEqual(result.expectedOrder)
  expect(result.pendingFrame).toBe(2)
  expect(result.restored).toEqual([[720, 360, 90], [720, 360, 90], [500, 350, 0], [360, 540, 90]])
  expect(result.reopened).toEqual(result.restored)
})

test('native PDF links survive snapshot export, editing, undo and independently parsed reopening', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const source = officeAPI.createPdf({ name: 'Linked pages', width: 400, height: 600 })
    const first = source.getPageByIndex(0)!
    const second = source.insertPage()!
    const id = first.addLink({ x: 0.125, y: 0.25, width: 0.5, height: 0.125 }, { kind: 'page', pageId: second.getId() })!
    const exported = await officeAPI.exportPdfBySnapshotAsync(source.save())
    const snapshot = await officeAPI.importPdfToSnapshotAsync(exported)
    const reopened = await officeAPI.createPdf(snapshot)
    const reopenedFirst = reopened.getPageByIndex(0)!
    const before = reopenedFirst.getLinks()[0]!
    const switched = reopenedFirst.updateLink(id, { kind: 'uri', url: 'https://example.test/brief' })
    const current = reopened.followLink(reopenedFirst.getId(), id)
    reopened.undo()
    const undone = reopened.followLink(reopenedFirst.getId(), id)
    reopened.redo()
    const modified = await officeAPI.exportPdfByUnitIdAsync(reopened.getId())
    const edited = await officeAPI.openPdf(modified)
    const editedFirst = edited.getPageByIndex(0)!
    const after = editedFirst.getLinks()[0]!
    const removed = editedFirst.removeLink(id)
    const withoutLink = await officeAPI.openPdf(await edited.exportPdf())
    return { id, before, after, current, undone, switched, removed, remaining: withoutLink.getPageByIndex(0)!.getLinks().length }
  })
  expect(result.id).toMatch(/^office-link-\d+$/)
  expect(result.before.rectangle).toEqual({ x: 0.125, y: 0.25, width: 0.5, height: 0.125 })
  expect(result.before.target).toEqual({ kind: 'page', pageId: 'page-2', destination: { kind: 'fit' } })
  expect(result.undone).toEqual(result.before.target)
  expect(result.current).toEqual({ kind: 'uri', url: 'https://example.test/brief' })
  expect(result.after).toEqual({ ...result.before, target: result.current })
  expect([result.switched, result.removed, result.remaining]).toEqual([true, true, 0])
})

test('PDF annotations and link deletion share original ordinals through native save and reopen', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const source = officeAPI.createPdf({ width: 320, height: 480 })
    const first = source.getPageByIndex(0)!
    const link1 = first.addLink({ x: 0.125, y: 0.125, width: 0.125, height: 0.125 }, { kind: 'uri', url: 'https://example.test/a' })!
    const link2 = first.addLink({ x: 0.625, y: 0.125, width: 0.125, height: 0.125 }, { kind: 'uri', url: 'https://example.test/b' })!
    const markup = first.addAnnotation({ kind: 'highlight', bounds: [0.125, 0.375, 0.5, 0.5] })!
    const note = first.addAnnotation({ kind: 'text', bounds: [0.75, 0.375, 0.875, 0.5], content: '原始便签', author: 'A' })!
    first.addAnnotation({ kind: 'text', bounds: [0.75, 0.375, 0.875, 0.5], parentId: note, content: '回复', author: 'B' })
    const imported = await officeAPI.openPdf(await source.exportPdf())
    const importedPage = imported.getPageByIndex(0)!
    const before = importedPage.getAnnotations().map(annotation => [annotation.kind, annotation.content])
    importedPage.removeLink(link1)
    importedPage.removeAnnotation(markup)
    importedPage.updateAnnotation(note, { content: '更新便签', color: [0, 0.75, 1] })
    const undo = imported.undo()
    const undone = importedPage.getAnnotations().find(annotation => annotation.id === note)?.content
    const redo = imported.redo()
    importedPage.rotate(90)
    const edited = await officeAPI.openPdf(await imported.exportPdf())
    const editedPage = edited.getPageByIndex(0)!
    const annotations = editedPage.getAnnotations()
    const remainingLinks = editedPage.getLinks().map(link => link.id)
    return { before, undo, undone, redo, remainingLinks, keptLink: link2,
      annotations: annotations.map(annotation => [annotation.kind, annotation.content, annotation.id, annotation.parentId ?? null]),
      note, rotation: editedPage.getGeometry().rotation }
  })
  expect(result.before).toContainEqual(['highlight', ''])
  expect(result.before).toContainEqual(['text', '回复'])
  expect([result.undo, result.undone, result.redo]).toEqual([true, '原始便签', true])
  expect(result.remainingLinks).toEqual([result.keptLink])
  expect(result.annotations).toContainEqual(['text', '更新便签', result.note, null])
  expect(result.annotations.some(annotation => annotation[1] === '回复' && annotation[3] === result.note)).toBe(true)
  expect(result.annotations.some(annotation => annotation[0] === 'highlight')).toBe(false)
  expect(result.rotation).toBe(90)
})

test('rotated page crop, resize and PDF properties share one native undo history', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ name: 'Native frame', width: 200, height: 300 })
    const first = pdf.getPageByIndex(0)!
    first.rotate(90)
    const id = first.addContentObject({ kind: 'rectangle', bounds: [0.25, 0.125, 0.75, 0.5] })!
    await first.crop([0.5, 0, 1, 1])
    const clipped = { size: first.getGeometry().height, bounds: first.getContentObjects()[0]!.bounds }
    await first.resize(225, 200)
    await pdf.updateMetadata({ title: '设计稿', author: 'Review' })
    const edited = pdf.getInformation().source?.title
    const reverted = pdf.undo()
    const afterUndo = pdf.getInformation().source?.title ?? null
    const redone = pdf.redo()
    const reopened = await officeAPI.openPdf(await pdf.exportPdf())
    const target = reopened.getPageByIndex(0)!
    return { clipped, edited, reverted, afterUndo, redone, size: target.getGeometry().height, id,
      reopenedId: target.getContentObjects()[0]?.id, author: reopened.getInformation().source?.author }
  })
  expect(result.clipped).toEqual({ size: 150, bounds: [-0.5, 0.125, 0.5, 0.5] })
  expect(result).toMatchObject({ edited: '设计稿', reverted: true, afterUndo: null, redone: true,
    size: 225, reopenedId: result.id, author: 'Review' })
})

test('native form design preserves authored identity, shared widget values and undoable removal', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ name: 'Native Form' })
    const first = pdf.getPageByIndex(0)!, second = pdf.insertPage()!
    const id = 'radio-shipping'
    const added = await pdf.designFormFields({ fields: [{
      id, name: 'Shipping', label: 'Shipping choice', kind: 'radio',
      defaultValue: { kind: 'button', name: 'A' },
      widgets: [
        { pageId: first.getId(), bounds: [0.125, 0.25, 0.25, 0.375], onValue: 'A' },
        { pageId: second.getId(), bounds: [0.125, 0.25, 0.25, 0.375], onValue: 'B' },
      ],
    }] })
    const fields = pdf.getFormFields()
    const set = pdf.setFormFieldValue(fields[0]!.fieldId, { kind: 'button', name: 'B' })
    const edited = await officeAPI.openPdf(await pdf.exportPdf())
    const native = edited.getFormFields().map(field => [field.designId, field.value])
    const removed = await edited.designFormFields({ removeFieldIds: [id] })
    const empty = edited.getFormFields().length
    const undone = edited.undo()
    return { added, set, native, removed, empty, undone, restored: edited.getFormFields().length }
  })
  expect(result).toEqual({
    added: true, set: true, native: [
      ['radio-shipping', { kind: 'button', name: 'B' }], ['radio-shipping', { kind: 'button', name: 'B' }],
    ], removed: true, empty: 0, undone: true, restored: 2,
  })
})

test('native bookmark edits preserve the hierarchy and stable page targets after reordering', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ name: 'Bookmarked PDF' })
    const first = pdf.getPageByIndex(0)!, second = pdf.insertPage()!
    await pdf.editOutline([
      { kind: 'add', id: 'office-outline-main', parentId: null, index: 0, title: '目录', pageId: null, expanded: true },
      { kind: 'add', id: 'office-outline-entry', parentId: 'office-outline-main', index: 0, title: '第二页', pageId: second.getId() },
      { kind: 'add', id: 'office-outline-first', parentId: null, index: 1, title: '第一页', pageId: first.getId() },
    ])
    second.move(0)
    await pdf.editOutline([
      { kind: 'move', id: 'office-outline-first', parentId: 'office-outline-main', index: 0 },
      { kind: 'update', id: 'office-outline-entry', title: '新首页' },
    ])
    const reopened = await officeAPI.openPdf(await pdf.exportPdf())
    const outline = reopened.getOutline()
    await reopened.editOutline([{ kind: 'delete', id: 'office-outline-main' }])
    const afterDelete = reopened.getOutline().length, undone = reopened.undo()
    return { outline, afterDelete, undone, restored: reopened.getOutline().length }
  })
  expect(result.outline).toMatchObject([
    { id: 'office-outline-main', parentId: null, title: '目录', pageId: null, expanded: true },
    { id: 'office-outline-first', parentId: 'office-outline-main', title: '第一页', pageId: 'page-2' },
    { id: 'office-outline-entry', parentId: 'office-outline-main', title: '新首页', pageId: 'page-1' },
  ])
  expect([result.afterDelete, result.undone, result.restored]).toEqual([0, true, 3])
})

test('PDF downloads package native TXT, PNG and JPEG output with the correct permissions', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ name: 'Export formats', width: 200, height: 300 })
    const first = pdf.getPageByIndex(0)!, second = pdf.insertPage()!
    first.rotate(90)
    first.addContentObject({ kind: 'text', bounds: [0.125, 0.125, 0.75, 0.375], text: 'Alpha report' })
    second.addContentObject({ kind: 'text', bounds: [0.125, 0.125, 0.75, 0.375], text: 'Beta report' })
    const pageIds = [second.getId(), first.getId()]
    const text = await pdf.downloadAs('txt', { pageIds })
    const value = await text.text()
    const guard = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'copy')
    let copyBlocked: boolean, image: File
    try {
      copyBlocked = await pdf.downloadAs('txt').then(() => false, () => true)
      image = await pdf.downloadAs('png', { pageIds: [first.getId()], dpi: 72 })
    } finally { guard.dispose() }
    const png = new DataView(await image.arrayBuffer())
    const archive = await pdf.downloadAs('jpg', { pageIds, dpi: 72, quality: 80 })
    const bytes = new Uint8Array(await archive.arrayBuffer())
    const names = new TextDecoder().decode(bytes)
    return { ordered: value.indexOf('Beta report') >= 0 && value.indexOf('Beta report') < value.indexOf('Alpha report'),
      copyBlocked, textType: text.type, pngType: image.type, signature: png.getUint32(0),
      width: png.getUint32(16), height: png.getUint32(20), zipName: archive.name, zipType: archive.type,
      bothPages: names.includes('page-1.jpg') && names.includes('page-2.jpg') }
  })
  expect(result).toEqual({
    ordered: true, copyBlocked: true, textType: 'text/plain;charset=utf-8', pngType: 'image/png',
    signature: 0x89504e47, width: 300, height: 200, zipName: 'Export formats.zip', zipType: 'application/zip', bothPages: true,
  })
})
