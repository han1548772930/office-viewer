import { pdfStackProjectionOwner } from '../pdf/pdf-element-stack.ts'
import type { PdfSnapshot } from '../../api/pdf-facade.ts'
import { OfficeServerError, type OfficeServerPolicy, type SyncPath, type SyncRecord } from './office-server-protocol.ts'
import { officePdfAuthorFields } from './pdf-server-document.ts'
import { diffSyncModels, syncEquivalent } from './sync-mutations.ts'
import { assertSyncPolicyAction, assertSyncPolicyPath, syncMutationPermissionPaths } from './sync-permissions.ts'

const annotationCollections = ['annotations', 'removedAnnotations', 'annotationOrder'] as const

type SnapshotPage = PdfSnapshot['pages'][number]

function journalLayers(page: SnapshotPage) {
  // Native snapshots can omit unchanged collections. The server has no
  // source parser, so only use a fully materialized identity list here.
  if (page.sourceIndex !== null && (!page.contentObjects || !page.sourceContentObjectIds || !page.annotationOrder)) return
  const authored = (page.annotations ?? []).filter(item => item.reviewState === undefined)
  const annotation = page.annotationOrder?.map(id => ({ id })) ?? authored
  const known = new Set(annotation.map(item => item.id))
  if (authored.some(item => !known.has(item.id)) || page.sourceIndex === null && authored.length !== annotation.length) return
  return { elementStack: page.elementStack, content: page.contentObjects ?? [], annotation }
}

export function officePdfFormFieldAllowed(policy: OfficeServerPolicy, userId: string, fieldId: string, pageIds: readonly string[]): boolean {
  if (!pageIds.length) return false
  const model: SyncRecord = { id: policy.unitId, kind: 'pdf' }
  try {
    assertSyncPolicyAction(policy, 'view')
    for (const pageId of pageIds) {
      const path: SyncPath = [{ kind: 'key', value: 'pages' }, { kind: 'id', value: pageId },
        { kind: 'key', value: 'formValues' }, { kind: 'id', value: fieldId }]
      assertSyncPolicyPath(policy, userId, 'edit', model, model, path)
    }
    return true
  } catch { return false }
}

/** Match the persisted mutation targets without hashing or reading binary PDF data. */
export function assertOfficePdfPolicyChange(policy: OfficeServerPolicy, userId: string, before: PdfSnapshot, after: PdfSnapshot): void {
  if (policy.unitId !== before.id || after.id !== before.id) {
    throw new OfficeServerError('SYNC_IDENTITY', 'PDF 权限与当前文档身份不一致。', 403)
  }
  assertSyncPolicyAction(policy, 'view')
  if (before.source !== after.source) assertSyncPolicyAction(policy, 'edit')
  if (policy.capabilities.edit && policy.capabilities.comment) return

  const mediaIds = new Map<Blob, string>()
  const reference = (blob: Blob, unitId: string) => {
    let mediaId = mediaIds.get(blob)
    if (!mediaId) { mediaId = String(mediaIds.size + 1); mediaIds.set(blob, mediaId) }
    return { unitId, mediaId, sha256: mediaId, size: blob.size }
  }
  const project = (snapshot: PdfSnapshot): SyncRecord => ({
    ...officePdfAuthorFields(snapshot),
    source: snapshot.source && reference(snapshot.source, snapshot.id),
    imageAssets: (snapshot.imageAssets ?? []).map(({ id, format, blob }) => ({ id, format, reference: reference(blob, snapshot.id) })),
  }) as unknown as SyncRecord
  const current = project(before), candidate = project(after)
  const paths = diffSyncModels(current, candidate).flatMap(syncMutationPermissionPaths)
  const originalPages = new Map(before.pages.map(page => [page.id, page]))
  const nextPages = new Map(after.pages.map(page => [page.id, page]))
  const checkStack = (path: SyncPath) => {
    const key = path[1]
    const a = key?.kind === 'id' ? originalPages.get(key.value) : key?.kind === 'index' ? before.pages[key.value] : undefined
    const b = key?.kind === 'id' ? nextPages.get(key.value) : key?.kind === 'index' ? after.pages[key.value] : undefined
    const prior = a && journalLayers(a), next = b && journalLayers(b)
    const owner = prior && next && before.source === after.source && a?.id === b?.id && a?.sourceIndex === b?.sourceIndex
      ? pdfStackProjectionOwner(prior, next) : undefined
    if (owner !== 'content') assertSyncPolicyPath(policy, userId, 'comment', current, candidate, path)
    if (owner !== 'annotation') assertSyncPolicyPath(policy, userId, 'edit', current, candidate, path)
  }
  let changedPageOwner = false
  for (const path of paths) {
    const [root, page, collection] = path
    const underPages = root?.kind === 'key' && root.value === 'pages'
    const annotation = underPages && (page?.kind === 'id' || page?.kind === 'index') && collection?.kind === 'key'
      && annotationCollections.some(name => name === collection.value)
    if (underPages && collection?.kind === 'key' && collection.value === 'elementStack') {
      checkStack(path)
      continue
    }
    assertSyncPolicyPath(policy, userId, annotation ? 'comment' : 'edit', current, candidate, path)
    if (underPages && path.length < 3) changedPageOwner = true
  }
  if (!changedPageOwner) return

  for (const page of after.pages) {
    if (originalPages.get(page.id)?.elementStack === page.elementStack) continue
    const stackPath: SyncPath = [
      { kind: 'key', value: 'pages' }, { kind: 'id', value: page.id }, { kind: 'key', value: 'elementStack' },
    ]
    checkStack(stackPath)
  }
  for (const page of before.pages) {
    const nextPage = nextPages.get(page.id)
    if (!nextPage) continue
    for (const name of annotationCollections) {
      const prior = page[name] ?? [], next = nextPage[name] ?? []
      if (syncEquivalent(prior, next)) continue
      const oldItems = new Map(prior.map(item => [typeof item === 'string' ? item : item.id, item] as const))
      const newItems = new Map(next.map(item => [typeof item === 'string' ? item : item.id, item] as const))
      const orderChanged = oldItems.size === newItems.size
        && [...oldItems].every(([id, value]) => syncEquivalent(value, newItems.get(id)))
      for (const id of new Set([...oldItems.keys(), ...newItems.keys()])) {
        if (!orderChanged && syncEquivalent(oldItems.get(id), newItems.get(id))) continue
        const path: SyncPath = [{ kind: 'key', value: 'pages' }, { kind: 'id', value: page.id },
          { kind: 'key', value: name }, { kind: 'id', value: id }]
        assertSyncPolicyPath(policy, userId, 'comment', current, candidate, path)
      }
    }
  }
}
