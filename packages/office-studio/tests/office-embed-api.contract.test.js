import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { EmbedErrorCode, FEmbedHostSurface } from '../src/domain/office-embed.ts'
import { readOfficeEmbeddedDocBlock } from '../src/domain/office-embedded-anchor.ts'
import { normalizeOfficeResourceRef } from '../src/features/embedding/office-resource-ref.ts'
import { captureOfficeEmbedSnapshot, officeEmbedRuntimeFor, officeEmbedSourceIdentity } from '../src/features/embedding/office-embed-runtime.ts'
import { officeEmbedStoredAnchor, setOfficeEmbedStoredAnchor } from '../src/features/embedding/office-embed-storage.ts'
import { OFFICE_EMBED_COMMANDS } from '../src/features/embedding/office-embed-commands.ts'
import { documentTextFields, setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { documentBookmarkMetadata, setDocumentBookmarks } from '../src/features/document/model/document-bookmark-anchors.ts'
import { runText } from '../src/features/document/model/document-model.ts'
import { openLocalOfficeEmbedding } from '../src/features/embedding/office-embed-view.ts'
import { documentPublicBodyIndex } from '../src/api/document-public-body.ts'

function sheetInDoc(root, options = {}) {
  return FOffice.newAPI(root).createEmbed({ embedId: options.embedId ?? 'sheet-in-doc',
    host: { unitId: root.activeDocumentId, surface: FEmbedHostSurface.DocBlock, context: { startIndex: 0, ...options.context } },
    content: { ref: '#unit=' + encodeURIComponent(root.activeWorkbookId) + '&type=sheet', unitType: 2 },
    ...options.params })
}
function docInSheet(root, options = {}) {
  return FOffice.newAPI(root).createEmbed({ embedId: options.embedId ?? 'doc-in-sheet',
    host: { unitId: root.activeWorkbookId, surface: options.surface ?? FEmbedHostSurface.SheetFloating, context: options.context },
    content: { ref: '#unit=' + encodeURIComponent(root.activeDocumentId) + '&type=doc', unitType: 1 },
    ...options.params })
}
function deferred() {
  let resolve, reject
  const promise = new Promise((yes, no) => { resolve = yes; reject = no })
  return { promise, resolve, reject }
}
const external = { file: { kind: 'uri', uri: 'fixture://data' }, unit: { type: 'doc', selector: 'external-doc' } }

test('canonical self refs preserve plus, ampersand and non-ASCII identity', () => {
  const id = '表格+A&B😀'
  assert.deepEqual(normalizeOfficeResourceRef('#unit=' + encodeURIComponent(id) + '&type=sheet'),
    { file: { kind: 'self' }, unit: { selector: id, type: 'sheet' } })
  assert.equal(normalizeOfficeResourceRef('#unit=a+b&type=doc').unit.selector, 'a+b')
  for (const value of ['#unit=a&unit=b&type=doc', '#unit=a&type=doc&unknown=1', '#unit=%GG&type=doc', 'https://example.test']) {
    assert.throws(() => normalizeOfficeResourceRef(value), { code: EmbedErrorCode.LocalRuntimeResourceRefUnsupported })
  }
})
test('semantically equal source metadata has one materialization identity', () => {
  const a = { unitType: 1, ref: external, creationConfig: { locale: 'zh-CN', nested: { a: 1, b: 2 } } }
  const b = { creationConfig: { nested: { b: 2, a: 1 }, locale: 'zh-CN' }, ref: { unit: { selector: 'external-doc', type: 'doc' }, file: external.file }, unitType: 1 }
  assert.equal(officeEmbedSourceIdentity(a), officeEmbedSourceIdentity(b))
  assert.notEqual(officeEmbedSourceIdentity(a), officeEmbedSourceIdentity({ ...b, creationConfig: { locale: 'en-US' } }))
})
test('authoring creates a current marker and public resource without loading a provider', () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root)
  let calls = 0
  const registration = runtime.registerUnitProvider({ registrationId: 'external', match: { fileKinds: ['uri'] },
    provider: { ensureUnit: () => { calls++; throw new Error('not loaded') } } })
  try {
    const embed = docInSheet(root, { params: { content: { ref: external, unitType: 1 } } })
    assert.equal(calls, 0)
    assert.equal(embed.getChildUnitId(), undefined)
    assert.equal(embed.getDescriptor().context.resolved, true)
    assert.equal(FOffice.newAPI(root).listEmbeds().length, 1)
    const snapshot = FOffice.newAPI(root).getActiveWorkbook().getSnapshot()
    const resource = JSON.parse(snapshot.resources.find(value => value.name === 'UNIVER_EMBED_RESOURCE_PLUGIN').data)
    assert.deepEqual(resource.embeds[embed.getId()].source.ref, external)
    assert.equal(resource.embeds[embed.getId()].childUnitId, undefined)
    assert.equal(root.undo('workbook', root.activeWorkbookId), true)
    assert.equal(embed.getDescriptor().context.resolved, false)
    assert.equal(root.redo('workbook', root.activeWorkbookId), true)
    assert.equal(embed.getDescriptor().context.resolved, true)
  } finally { registration.dispose(); root.dispose() }
})
test('invalid host fields, half-surrogate offsets and same-product hosts are rejected atomically', () => {
  const model = createBlankDocument(); model.blocks[0].runs[0].text = 'A😀B'
  const root = new OfficeStudio({ document: model }), before = cloneModel(root.getDocumentModel(root.activeDocumentId))
  try {
    for (const context of [{ startIndex: -1 }, { startIndex: 2 }, { startIndex: 99 }, { unknown: true }]) {
      assert.throws(() => sheetInDoc(root, { context }))
      assert.deepEqual(root.getDocumentModel(root.activeDocumentId), before)
    }
    assert.throws(() => sheetInDoc(root, { params: { content: { ref: '#unit=' + root.activeDocumentId + '&type=doc', unitType: 1 } } }),
      { code: EmbedErrorCode.CapabilityNotSupported })
  } finally { root.dispose() }
})
test('deleting a paragraph embed joins the real prefix/suffix and remaps field, control, bookmark and comment endpoints', () => {
  const document = createBlankDocument(), paragraph = document.blocks[0]
  paragraph.runs[0].text = 'LeftRight'
  paragraph.metadata.univerBodyParagraphSource = { terminated: true, marker: 'retained' }
  setDocumentTextFields(paragraph, [{ id: 'field', field: 'MERGEFIELD', startOffset: 2, endOffset: 8, cachedResult: 'ftRigh' }])
  document.contentControls = [{ id: 'control', type: 'richText', blockId: paragraph.id, startOffset: 6, endOffset: 8, lock: 'unlocked' }]
  setDocumentBookmarks(document, [{ id: 'bookmark', name: 'Selection', start: { blockId: paragraph.id, offset: 2 }, end: { blockId: paragraph.id, offset: 8 } }])
  document.comments = { review: { id: 'review', unitId: document.id, referenceText: 'ftRigh', resolved: false,
    anchor: [{ blockId: paragraph.id, startOffset: 2, endOffset: 8, text: 'ftRigh' }], messages: [] } }
  const root = new OfficeStudio({ document })
  try {
    const position = documentPublicBodyIndex(root.getDocumentModel(document.id)).positions[0]
    const span = position.spans.find(value => value.targetStart <= 4 && value.targetEnd >= 4 && value.targetEnd > value.targetStart)
    const embed = sheetInDoc(root, { context: { startIndex: span.sourceStart + 4 - span.targetStart } })
    assert.deepEqual(root.getDocumentModel(document.id).blocks.map(block => runText(block.runs)), ['Left', '\uFFFC', 'Right'])
    assert.equal(embed.remove(), true)
    const joined = root.getDocumentModel(document.id)
    assert.equal(joined.blocks.length, 1)
    assert.equal(joined.blocks[0].id, paragraph.id)
    assert.equal(runText(joined.blocks[0].runs), 'LeftRight')
    assert.deepEqual(joined.blocks[0].metadata.univerBodyParagraphSource, paragraph.metadata.univerBodyParagraphSource)
    assert.deepEqual(documentTextFields(joined.blocks[0]).map(value => [value.startOffset, value.endOffset, value.endBlockId]), [[2, 8, undefined]])
    assert.equal(joined.contentControls.length, 1)
    assert.equal(joined.contentControls[0].blockId, paragraph.id)
    assert.equal(joined.contentControls[0].startOffset, 6)
    assert.equal(joined.contentControls[0].endOffset, 8)
    assert.deepEqual(documentBookmarkMetadata(joined.metadata).map(value => [value.start, value.end]),
      [[{ blockId: paragraph.id, offset: 2 }, { blockId: paragraph.id, offset: 8 }]])
    assert.equal(joined.comments.review.referenceText, 'ftRigh')
    assert.deepEqual(joined.comments.review.anchor.map(value => [value.blockId, value.startOffset, value.endOffset]), [[paragraph.id, 2, 8]])
    assert.equal(root.undo('document', document.id), true)
    assert.equal(readOfficeEmbeddedDocBlock(root.getDocumentModel(document.id).blocks[1].metadata).embeddingId, embed.getId())
    assert.equal(root.redo('document', document.id), true)
    assert.equal(runText(root.getDocumentModel(document.id).blocks[0].runs), 'LeftRight')
  } finally { root.dispose() }
})
test('a block embed cannot split an inline content control and leaves its text and resource unchanged', () => {
  const document = createBlankDocument(), paragraph = document.blocks[0]
  paragraph.runs[0].text = 'LeftRight'
  document.contentControls = [{ id: 'inline', type: 'richText', blockId: paragraph.id, startOffset: 2, endOffset: 8, lock: 'unlocked' }]
  const root = new OfficeStudio({ document }), before = cloneModel(root.getDocumentModel(document.id))
  try {
    const position = documentPublicBodyIndex(root.getDocumentModel(document.id)).positions[0]
    const span = position.spans.find(value => value.targetStart <= 4 && value.targetEnd >= 4 && value.targetEnd > value.targetStart)
    assert.throws(() => sheetInDoc(root, { context: { startIndex: span.sourceStart + 4 - span.targetStart } }), /content control/)
    assert.deepEqual(root.getDocumentModel(document.id), before)
    assert.equal(FOffice.newAPI(root).listEmbeds().length, 0)
  } finally { root.dispose() }
})
test('display targets accept unchanged values without history and reject deleted descriptors', () => {
  const root = new OfficeStudio()
  try {
    const embed = sheetInDoc(root), before = root.editor.history.captureSavepoint(root.activeDocumentId)
    assert.equal(embed.setDisplayTarget(), true)
    assert.deepEqual(root.editor.history.captureSavepoint(root.activeDocumentId), before)
    assert.equal(embed.setDisplayTarget({ subUnitId: 'not-loaded-yet' }), true)
    const changed = root.editor.history.captureSavepoint(root.activeDocumentId)
    assert.equal(embed.setDisplayTarget({ subUnitId: 'not-loaded-yet' }), true)
    assert.deepEqual(root.editor.history.captureSavepoint(root.activeDocumentId), changed)
    assert.equal(embed.remove(), true)
    assert.equal(embed.setDisplayTarget({ subUnitId: 'still-not-loaded' }), false)
    assert.equal(embed.remove(), false)
  } finally { root.dispose() }
})
test('non-floating bounds and placements report the fixed capability error', () => {
  const root = new OfficeStudio()
  try {
    const embed = sheetInDoc(root)
    assert.equal(embed.getBounds(), null)
    assert.equal(embed.getPlacement(), null)
    assert.throws(() => embed.setBounds({ left: 0, top: 0, width: 200, height: 100 }), { code: EmbedErrorCode.CapabilityNotSupported })
    assert.throws(() => embed.setPlacement({ kind: '2', bounds: { left: 0, top: 0, width: 200, height: 100 } }), { code: EmbedErrorCode.CapabilityNotSupported })
  } finally { root.dispose() }
})
test('explicit aspect ratio is identical in author creation, bounds and all three anchor kinds', () => {
  const root = new OfficeStudio()
  try {
    const embed = docInSheet(root, { context: { resizeBehavior: 'aspect-ratio', aspectRatio: 2,
      placement: { kind: '0', bounds: { left: 100, top: 50, width: 400, height: 350 } } } })
    assert.deepEqual(embed.getBounds(), { left: 100, top: 50, width: 400, height: 200 })
    assert.equal(embed.setBounds({ left: 120, top: 70, width: 600, height: 400 }), true)
    assert.equal(embed.getBounds().height, 300)
    assert.equal(embed.getPlacement().kind, '0')
    for (const kind of ['0', '1', '2']) {
      assert.equal(embed.setPlacement({ kind, bounds: { left: 100, top: 50, width: 400, height: 350 } }), true)
      assert.equal(embed.getPlacement().kind, kind)
      assert.deepEqual(embed.getBounds(), { left: 100, top: 50, width: 400, height: 200 })
    }
    assert.equal(root.undo('workbook', root.activeWorkbookId), true)
    assert.equal(embed.getPlacement().kind, '1')
  } finally { root.dispose() }
})
for (const policy of [{ allowTransform: false }, { resizeBehavior: 'disabled' }, { resizeBehavior: 'height-auto' }]) {
  test('floating mutation respects host policy ' + JSON.stringify(policy), () => {
    const root = new OfficeStudio()
    try {
      const embed = docInSheet(root, { context: policy }), before = embed.getBounds()
      assert.throws(() => embed.setBounds({ ...before, width: before.width + 20, height: before.height + 20 }))
      assert.deepEqual(embed.getBounds(), before)
      if (policy.allowTransform !== false) assert.equal(embed.setBounds({ ...before, left: before.left + 20 }), true)
    } finally { root.dispose() }
  })
}
test('removing the last viewable tab is rejected without losing the active worksheet', () => {
  const root = new OfficeStudio()
  try {
    const hostId = root.activeWorkbookId, original = root.getWorkbookModel(hostId).activeSheetId
    const embed = docInSheet(root, { surface: FEmbedHostSurface.SheetTab })
    root.commitWorkbook(hostId, 'hide ordinary sheet', model => { model.sheets.find(value => value.id === original).visible = false; model.activeSheetId = embed.getHostAnchorId() }, false)
    assert.throws(() => embed.remove(), { code: EmbedErrorCode.HostContextInvalid })
    assert.equal(root.getWorkbookModel(hostId).activeSheetId, embed.getHostAnchorId())
    assert.equal(embed.getDescriptor().context.resolved, true)
  } finally { root.dispose() }
})
test('provider requests have detached DTOs and never activate the authority workbook/document', async () => {
  const root = new OfficeStudio(), current = root.activeDocumentId, runtime = officeEmbedRuntimeFor(root)
  let request
  runtime.registerUnitProvider({ registrationId: 'fixture', priority: 10, match: { fileKinds: ['uri'], uriSchemes: ['fixture:'], unitTypes: ['doc'] },
    provider: { ensureUnit: input => { request = input; return { unitId: current, unitType: 1 } } } })
  try {
    const embed = docInSheet(root, { params: { content: { ref: external, unitType: 1, creationConfig: { name: 'source' } } } })
    const child = await embed.loadAsync()
    assert.equal(child.getId(), current)
    assert.equal(root.activeDocumentId, current)
    assert.equal(root.editor.state.activeKind, 'workbook')
    assert.deepEqual(request.createOptions, { makeCurrent: false, creationConfig: { name: 'source' } })
    request.ref.unit.selector = 'mutated-provider-copy'
    assert.equal(embed.getDescriptor().source.ref.unit.selector, 'external-doc')
  } finally { root.dispose() }
})
test('provider matching uses priority then newest registration and rejects wrong result types', async () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root), id = root.activeDocumentId
  const register = (registrationId, priority, unitId = id, unitType = 1) => runtime.registerUnitProvider({ registrationId, priority,
    match: { fileKinds: ['uri'] }, provider: { ensureUnit: () => ({ unitId, unitType }) } })
  const low = register('low', 0), high = register('high', 2), newer = register('newer', 2)
  try {
    assert.equal(runtime.getUnitProvider(external).registrationId, 'newer')
    newer.dispose(); assert.equal(runtime.getUnitProvider(external).registrationId, 'high')
    high.dispose(); assert.equal(runtime.getUnitProvider(external).registrationId, 'low')
    const bad = register('wrong', 3, root.activeWorkbookId, 2)
    await assert.rejects(runtime.loadUnit(external), { code: EmbedErrorCode.LocalRuntimeResourceRefUnitTypeMismatch })
    bad.dispose()
    await assert.rejects(runtime.loadUnit(external, { unitType: 2 }), { code: EmbedErrorCode.LocalRuntimeResourceRefUnitTypeMismatch })
  } finally { low.dispose(); root.dispose() }
})
test('concurrent waiters share one provider call and one cancellation keeps the other alive', async () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root), pending = deferred()
  let calls = 0, providerSignal
  runtime.registerUnitProvider({ registrationId: 'fixture', match: { fileKinds: ['uri'] }, provider: {
    ensureUnit: input => { calls++; providerSignal = input.signal; return pending.promise },
  } })
  try {
    const embed = docInSheet(root, { params: { content: { ref: external, unitType: 1 } } }), cancel = new AbortController()
    const first = embed.loadAsync({ signal: cancel.signal }), second = embed.loadAsync()
    await Promise.resolve(); cancel.abort(new Error('cancel-one'))
    await assert.rejects(first, /cancel-one/)
    assert.equal(providerSignal.aborted, false)
    pending.resolve({ unitId: root.activeDocumentId, unitType: 1 })
    assert.equal((await second).getId(), root.activeDocumentId)
    assert.equal(calls, 1)
  } finally { root.dispose() }
})
test('last cancellation aborts the provider and ignores a late reply', async () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root), pending = deferred()
  let providerSignal
  runtime.registerUnitProvider({ registrationId: 'fixture', match: { fileKinds: ['uri'] }, provider: { ensureUnit: input => { providerSignal = input.signal; return pending.promise } } })
  try {
    const embed = docInSheet(root, { params: { content: { ref: external, unitType: 1 } } }), cancel = new AbortController()
    const loading = embed.loadAsync({ signal: cancel.signal })
    await Promise.resolve(); cancel.abort(new Error('cancel-last'))
    await assert.rejects(loading, /cancel-last/)
    assert.equal(providerSignal.aborted, true)
    pending.resolve({ unitId: root.activeDocumentId, unitType: 1 })
    await Promise.resolve(); await Promise.resolve()
    assert.equal(runtime.resolvedChild(root.activeWorkbookId, embed.getId()), undefined)
  } finally { root.dispose() }
})
test('unregistering a provider cancels pending loads and revokes existing leases without disposing author units', async () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root), pending = deferred()
  const reg = runtime.registerUnitProvider({ registrationId: 'fixture', match: { fileKinds: ['uri'] }, provider: { ensureUnit: () => pending.promise } })
  try {
    const loading = runtime.loadUnit(external)
    await Promise.resolve(); reg.dispose()
    await assert.rejects(loading, /注销/)
    pending.resolve({ unitId: root.activeDocumentId, unitType: 1 })
    const second = runtime.registerUnitProvider({ registrationId: 'fixture', match: { fileKinds: ['uri'] }, provider: {
      ensureUnit: () => ({ unitId: root.activeDocumentId, unitType: 1 }),
    } })
    const embed = docInSheet(root, { params: { content: { ref: external, unitType: 1 } } })
    const lease = await runtime.acquireView(root.activeWorkbookId, embed.getId())
    second.dispose(); assert.equal(lease.active.value, false)
    assert.ok(root.getDocumentModel(root.activeDocumentId))
  } finally { root.dispose() }
})
test('service read revocation releases leases and is checked on direct API reload', async () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root)
  let allowed = true
  const guard = root.registerContentReadGuard(root.activeDocumentId, () => { if (!allowed) throw new Error('view denied') })
  try {
    const embed = docInSheet(root), lease = await runtime.acquireView(root.activeWorkbookId, embed.getId())
    allowed = false; root.notifyContentReadPermissionChanged(root.activeDocumentId)
    assert.equal(lease.active.value, false)
    await assert.rejects(embed.loadAsync(), /view denied/)
    allowed = true
    assert.equal((await embed.loadAsync()).getId(), root.activeDocumentId)
  } finally { guard.dispose(); root.dispose() }
})
test('duplicate children and materialized cycles are rejected by one root ownership graph', async () => {
  const root = new OfficeStudio(), runtime = officeEmbedRuntimeFor(root)
  try {
    const first = docInSheet(root), duplicate = docInSheet(root, { embedId: 'duplicate' })
    await first.loadAsync()
    await assert.rejects(duplicate.loadAsync(), { code: EmbedErrorCode.ChildUnitAlreadyEmbedded })
    const cycle = sheetInDoc(root)
    await assert.rejects(cycle.loadAsync(), { code: EmbedErrorCode.HostContextInvalid })
    assert.equal(runtime.resolvedChild(first.getHostUnitId(), first.getId()), root.activeDocumentId)
  } finally { root.dispose() }
})
test('local readonly view shares the real child, rejects author mutations/history and leaves an editable authority view usable', async () => {
  const root = new OfficeStudio()
  let view
  try {
    const embed = docInSheet(root, { params: { interaction: 'readonly' } }), host = root.getWorkbookModel(root.activeWorkbookId)
    const anchor = host.sheets.flatMap(sheet => sheet.shapes ?? []).find(shape => shape.id === embed.getHostAnchorId()).metadata.officeEmbeddedSheetDrawing
    view = await openLocalOfficeEmbedding(root, host.id, anchor)
    const child = view.studio, id = root.activeDocumentId
    assert.equal(child.isReadOnly, true)
    assert.equal(child.getDocumentModel(id), root.getDocumentModel(id))
    assert.throws(() => child.commitDocument(id, 'blocked', draft => { draft.name = 'BLOCKED' }), /只读/)
    assert.throws(() => child.editor.history.undo(id), /只读/)
    assert.throws(() => child.editor.history.execute(id, 'blocked', () => {}, () => {}), /只读/)
    root.commitDocument(id, 'allowed', draft => { draft.name = 'EDITABLE' })
    assert.equal(child.getDocumentModel(id).name, 'EDITABLE')
    assert.equal(root.undo('document', id), true)
    assert.notEqual(child.getDocumentModel(id).name, 'EDITABLE')
    view.dispose(); assert.equal(child.isDisposed, true)
    assert.ok(root.getDocumentModel(id))
  } finally { view?.dispose(); root.dispose() }
})

for (const mode of ['model', 'public']) test(`parent ${mode} snapshot captures a live child and reopens its self reference offline`, async () => {
  const root = new OfficeStudio()
  let reopened
  try {
    const embed = docInSheet(root), hostId = root.activeWorkbookId, childId = root.activeDocumentId
    root.commitDocument(childId, 'fresh child text', model => { model.blocks[0].runs[0].text = 'Current child content' })
    const childHistory = root.editor.history.captureSavepoint(childId)
    const api = FOffice.newAPI(root), saved = mode === 'model' ? api.getActiveWorkbook().save() : api.getActiveWorkbook().getSnapshot()
    assert.deepEqual(root.editor.history.captureSavepoint(childId), childHistory)
    assert.equal(root.editor.history.isDirty(childId), true, 'saving the parent must not mark child history saved')
    root.commitDocument(childId, 'later child text', model => { model.blocks[0].runs[0].text = 'Later edits' })
    reopened = new OfficeStudio({ workbook: saved })
    assert.equal(reopened.getDocumentModel(childId), undefined)
    const result = await officeEmbedRuntimeFor(reopened).loadEmbed(hostId, embed.getId())
    assert.equal(result.unitId, childId)
    assert.equal(runText(reopened.getDocumentModel(childId).blocks[0].runs), 'Current child content')
    assert.equal(reopened.activeWorkbookId, hostId)
  } finally { reopened?.dispose(); root.dispose() }
})

test('captured output is stale after a live child edit, output revocation, disposal or same-ID reopen', () => {
  const root = new OfficeStudio()
  try {
    sheetInDoc(root)
    const hostId = root.activeDocumentId, childId = root.activeWorkbookId
    const capture = () => captureOfficeEmbedSnapshot(root, root.getDocumentModel(hostId), 'export')
    const initial = capture()
    assert.equal(initial.isCurrent(), true)
    root.commitWorkbook(childId, 'child edit', model => { model.name = 'Changed child' })
    assert.equal(initial.isCurrent(), false)
    const permitted = capture()
    root.setWorkbookOutputPermissions(childId, { export: false })
    assert.equal(permitted.isCurrent(), false)
    assert.throws(permitted.assertAllowed, /导出权限/)
    root.setWorkbookOutputPermissions(childId, { export: true })
    const last = capture(), savedChild = cloneModel(root.getWorkbookModel(childId))
    root.disposeUnit(childId)
    root.createWorkbook(savedChild, false)
    assert.equal(last.isCurrent(), false)
  } finally { root.dispose() }
})

test('a saved external child snapshot does not bypass a provider rejection when reopened', async () => {
  const root = new OfficeStudio()
  let reopened
  try {
    const childId = root.activeDocumentId, runtime = officeEmbedRuntimeFor(root)
    runtime.registerUnitProvider({ registrationId: 'external-snapshot', match: { fileKinds: ['uri'] },
      provider: { ensureUnit: () => ({ unitId: childId, unitType: 1 }) } })
    const embed = docInSheet(root, { params: { content: { ref: external, unitType: 1 } } })
    await embed.loadAsync()
    const saved = FOffice.newAPI(root).getActiveWorkbook().save()
    assert.ok(officeEmbedStoredAnchor(saved, embed.getDescriptor()).snapshot)
    reopened = new OfficeStudio({ workbook: saved })
    const reopenedRuntime = officeEmbedRuntimeFor(reopened)
    reopenedRuntime.registerUnitProvider({ registrationId: 'denied', match: { fileKinds: ['uri'] },
      provider: { ensureUnit() { throw new Error('external permission denied') } } })
    await assert.rejects(reopenedRuntime.loadEmbed(saved.id, embed.getId()), /external permission denied/)
    assert.equal(reopened.getDocumentModel(childId), undefined)
  } finally { reopened?.dispose(); root.dispose() }
})

for (const action of ['export', 'print']) test(`archived document ${action} denial is checked before parent output`, () => {
  const root = new OfficeStudio({ currentUserId: 'reader' })
  let reopened
  try {
    const embed = docInSheet(root), saved = FOffice.newAPI(root).getActiveWorkbook().save()
    const descriptor = embed.getDescriptor(), anchor = officeEmbedStoredAnchor(saved, descriptor)
    anchor.snapshot.model.permissionRules = [{ id: 'deny-output', scope: 'document', action, effect: 'deny', userIds: ['reader'] }]
    setOfficeEmbedStoredAnchor(saved, descriptor, anchor)
    reopened = new OfficeStudio({ workbook: saved, currentUserId: 'reader' })
    assert.equal(reopened.getDocumentModel(anchor.childId), undefined)
    assert.throws(() => captureOfficeEmbedSnapshot(reopened, reopened.getWorkbookModel(saved.id), action),
      { code: 'DOCUMENT_PERMISSION_DENIED' })
  } finally { reopened?.dispose(); root.dispose() }
})

test('cut captures current embedded content with child copy authorization and preserves the actual move identity', () => {
  const root = new OfficeStudio()
  let guard
  try {
    const embed = docInSheet(root, { context: { placement: { kind: '0', bounds: { left: 10, top: 10, width: 160, height: 60 } } } })
    const unitId = root.activeWorkbookId, sheetId = root.getWorkbookModel(unitId).activeSheetId, childId = root.activeDocumentId
    const range = { startRow: 0, endRow: 9, startCol: 0, endCol: 9 }
    root.commitDocument(childId, 'current child', model => { model.blocks[0].runs[0].text = 'Cut captures this content' })
    const before = cloneModel(root.getWorkbookModel(unitId)), history = root.editor.history.captureSavepoint(unitId)
    guard = root.registerOutputPermissionGuard(childId, () => {}, () => { throw new Error('child copy denied') })
    assert.throws(() => root.executeCommandSync('sheet.command.cut', { unitId, sheetId, range }), /child copy denied/)
    assert.deepEqual(root.getWorkbookModel(unitId), before)
    assert.deepEqual(root.editor.history.captureSavepoint(unitId), history)
    guard.dispose()
    const copied = root.executeCommandSync('sheet.command.cut', { unitId, sheetId, range })
    assert.equal(copied.accepted, true)
    const anchor = copied.clipboard.embeddings[0].shape.metadata.officeEmbeddedSheetDrawing
    assert.equal(runText(anchor.snapshot.model.blocks[0].runs), 'Cut captures this content')
    const pasted = root.executeCommandSync('sheet.command.paste', { unitId, sheetId, clipboardId: copied.clipboard.id,
      range: { startRow: 20, endRow: 20, startCol: 12, endCol: 12 } })
    assert.equal(pasted.accepted, true)
    assert.equal(pasted.changed, true)
    const shapes = root.getWorkbookModel(unitId).sheets[0].shapes
    assert.equal(shapes.filter(shape => shape.id === embed.getHostAnchorId()).length, 1)
    assert.equal(embed.getDescriptor().embedId, embed.getId())
    assert.equal(root.undo('workbook', unitId), true)
    assert.deepEqual(root.getWorkbookModel(unitId).sheets[0].shapes, before.sheets[0].shapes)
  } finally { guard?.dispose(); root.dispose() }
})
