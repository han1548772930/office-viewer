import type { OfficeStudio } from '../../api/office-studio'
import { assertDocumentSnapshotViewPermission } from '../../api/document-snapshot-permissions'
import { documentFromInput, workbookFromInput } from '../../api/model-utils'
import { cloneModel } from '../../domain/serialization'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, OFFICE_EMBED_PUBLIC_RESOURCE,
  type OfficeEmbedDescriptor, type OfficeEmbedSource } from '../../domain/office-embed'
import { OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_SHEET_TAB,
  readOfficeEmbeddedAnchor, type OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import { readOfficeEmbeddedSnapshot, type OfficeEmbeddedSnapshot } from '../../domain/office-embedded-snapshot'
import { documentEmbeddedCarrier } from '../document/services/document-embedded-carriers'
import { assertDocumentPermission } from '../document/permissions/document-permissions'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection'
import { readOfficeEmbedResource, writeOfficeEmbedResource, publicOfficeEmbedResource, type OfficeEmbedHostModel } from './office-embed-model'

export type OfficeEmbedSnapshotPurpose = 'snapshot' | 'copy' | 'export' | 'print'
export interface OfficeEmbedSnapshotCapture<T extends OfficeEmbedHostModel = OfficeEmbedHostModel> {
  model: T
  /** Includes every live child whose content was actually captured. */
  unitIds: readonly string[]
  isCurrent(): boolean
  assertAllowed(): void
}
interface Carrier { metadata: Record<string, unknown>; key: string }

function carrier(model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor): Carrier | undefined {
  if (model.kind === 'document' && descriptor.entry === FEmbedHostSurface.DocBlock) {
    const host = documentEmbeddedCarrier(model, descriptor.hostAnchorId)
    if (host) return { metadata: host.metadata, key: host.key }
  } else if (model.kind === 'workbook') {
    if (descriptor.entry === FEmbedHostSurface.SheetTab) {
      const sheet = model.sheets.find(value => value.id === descriptor.hostAnchorId)
      if (sheet?.metadata) return { metadata: sheet.metadata, key: OFFICE_EMBEDDED_SHEET_TAB }
    } else if (descriptor.entry === FEmbedHostSurface.SheetFloating) {
      const shape = model.sheets.flatMap(value => value.shapes ?? []).find(value => value.id === descriptor.hostAnchorId)
      if (shape?.metadata) return { metadata: shape.metadata, key: OFFICE_EMBEDDED_SHEET_DRAWING }
    }
  }
}
export function officeEmbedStoredAnchor(model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor): OfficeEmbeddedAnchor | undefined {
  const host = carrier(model, descriptor)
  const anchor = host && readOfficeEmbeddedAnchor(host.metadata[host.key])
  return anchor?.embeddingId === descriptor.embedId ? anchor : undefined
}
export function setOfficeEmbedStoredAnchor(model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor, anchor: OfficeEmbeddedAnchor): void {
  const host = carrier(model, descriptor)
  if (!host || readOfficeEmbeddedAnchor(host.metadata[host.key])?.embeddingId !== descriptor.embedId) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { embedId: descriptor.embedId })
  }
  host.metadata[host.key] = anchor
}
export function officeEmbeddedSnapshotModel(snapshot: OfficeEmbeddedSnapshot): OfficeEmbedHostModel {
  return snapshot.model.kind === 'workbook' ? workbookFromInput({ ...snapshot.model, kind: 'workbook' })
    : documentFromInput({ ...snapshot.model, kind: 'document' })
}
/** Write prepared domain data back into the JSON snapshot without changing its
 * Unit identity or discarding retained input fields. */
export function writeOfficeEmbeddedSnapshotModel(snapshot: OfficeEmbeddedSnapshot, model: OfficeEmbedHostModel): void {
  if (model.id !== snapshot.model.id || model.kind !== snapshot.model.kind) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'snapshot identity changed' })
  }
  snapshot.model = { ...snapshot.model, ...model, id: snapshot.model.id, kind: snapshot.model.kind }
}
function assertReadable(studio: OfficeStudio, model: OfficeEmbedHostModel, purpose: OfficeEmbedSnapshotPurpose): void {
  const id = model.id!
  studio.assertContentReadAllowed(id)
  if (model.kind === 'document') assertDocumentSnapshotViewPermission(model, studio.currentUserId, purpose === 'copy' ? 'copy' : 'view')
  else for (const sheet of model.sheets) {
    if (!canViewWorksheetProtection(sheet, studio.currentUserId) || !canViewProtectedRanges(sheet,
      [{ startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 }], studio.currentUserId)) {
      throw new Error('当前用户无法读取嵌入工作簿的完整内容。')
    }
  }
  if (purpose === 'copy') studio.assertCanCopyContent(id)
  if (purpose === 'export' || purpose === 'print') {
    if (model.kind === 'document') assertDocumentPermission(model.permissionRules ?? [],
      { documentId: id, userId: studio.currentUserId }, purpose)
    const live = studio.getWorkbookModel(id) ?? studio.getDocumentModel(id)
    if (live) {
      if (model.kind === 'workbook') {
        if (purpose === 'export') studio.assertCanExportWorkbook(id)
        else studio.assertCanPrintWorkbook(id)
      } else if (purpose === 'export') studio.assertCanExportDocument(id)
      else studio.assertCanPrintDocument(id)
    }
  }
}

/** A file owns a detached copy of current children. Source locators remain
 * intact; taking a snapshot never edits the host or marks child history saved. */
export function captureOfficeEmbedModel<T extends OfficeEmbedHostModel>(studio: OfficeStudio, input: T,
  resolveChild: (hostId: string, descriptor: OfficeEmbedDescriptor) => string | undefined,
  purpose: OfficeEmbedSnapshotPurpose = 'snapshot', selectedEmbedIds?: ReadonlySet<string>, attachmentSource: 'original' | 'online' = 'online'): OfficeEmbedSnapshotCapture<T> {
  const authority = studio.authority, userId = studio.currentUserId
  const states = new Map<string, { model: OfficeEmbedHostModel; revision: number; generation: number;
    historyOwner: object | undefined; permissionGeneration: number }>()
  const archived: OfficeEmbedHostModel[] = []
  const capture = <M extends OfficeEmbedHostModel>(model: M, path: ReadonlySet<string>): M => {
    if (!model.id || path.has(model.id)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'cyclic snapshot' })
    // Range/worksheet copy has already checked its exact host footprint. Child
    // snapshots still require complete read/copy permission, including nesting.
    if (path.size === 0 && selectedEmbedIds) { studio.assertContentReadAllowed(model.id); studio.assertCanCopyContent(model.id) }
    else assertReadable(studio, model, purpose)
    const live = authority.getWorkbookModel(model.id) ?? authority.getDocumentModel(model.id)
    if (live) {
      const revision = live.kind === 'workbook' ? authority.getWorkbookRevision(model.id) : authority.getDocumentRevision(model.id)
      const savepoint = authority.editor.history.captureSavepoint(model.id)
      states.set(model.id, { model: live, revision, generation: savepoint.generation,
        historyOwner: authority.editor.history.units[model.id],
        permissionGeneration: live.kind === 'workbook' ? authority.getWorkbookOutputPermissionGeneration(model.id) : authority.getDocumentOutputPermissionGeneration(model.id) })
    } else archived.push(model)
    const next = cloneModel(model), nested = new Set(path); nested.add(model.id)
    for (const descriptor of Object.values(readOfficeEmbedResource(next).embeds)) {
      if (descriptor.lifecycle === 'soft-deleted') continue
      if (path.size === 0 && selectedEmbedIds && !selectedEmbedIds.has(descriptor.embedId)) continue
      const anchor = officeEmbedStoredAnchor(next, descriptor)
      if (!anchor?.source) continue
      const childId = resolveChild(model.id, descriptor)
      const child = childId && (authority.getWorkbookModel(childId) ?? authority.getDocumentModel(childId))
      let snapshot: OfficeEmbeddedSnapshot | undefined
      const original = anchor.originalSnapshot ?? anchor.snapshot
      if (attachmentSource === 'original' && original) {
        const prior = officeEmbeddedSnapshotModel(original), candidate = capture(prior, nested)
        snapshot = readOfficeEmbeddedSnapshot({ revision: original.revision, model: candidate }, prior.id!)
        if (!snapshot) throw new RangeError('原始嵌入附件不符合可移植 JSON 契约。')
      } else if (child) {
        const candidate = capture(child, nested)
        candidate.modified = false
        snapshot = readOfficeEmbeddedSnapshot({ revision: child.kind === 'workbook'
          ? authority.getWorkbookRevision(child.id!) : authority.getDocumentRevision(child.id!), model: candidate }, child.id!)
        if (!snapshot) throw new RangeError('嵌入文档快照超过可移植 JSON 预算或包含无效数据。')
      } else if (anchor.snapshot) {
        // An owned archived copy can be retained offline. A registered provider
        // still controls live loading; this copy never supplies its authorization.
        const prior = officeEmbeddedSnapshotModel(anchor.snapshot), candidate = capture(prior, nested)
        snapshot = readOfficeEmbeddedSnapshot({ revision: anchor.snapshot.revision, model: cloneModel(candidate) }, prior.id!)
        if (!snapshot) throw new RangeError('已有嵌入快照不符合可移植 JSON 契约。')
      } else if (purpose === 'copy') throw new EmbedError(EmbedErrorCode.MaterializedChildUnitNotLoaded, { embedId: descriptor.embedId })
      if (snapshot) setOfficeEmbedStoredAnchor(next, descriptor, { ...anchor, childId: snapshot.model.id, snapshot,
        originalSnapshot: cloneModel(anchor.originalSnapshot ?? anchor.snapshot ?? snapshot) })
    }
    return next
  }
  const model = capture(input, new Set())
  const assertAllowed = () => {
    if (studio.isDisposed || authority.isDisposed || studio.currentUserId !== userId) throw new Error('快照的工作台或用户已变化。')
    for (const state of states.values()) {
      if (selectedEmbedIds && state.model.id === input.id) { studio.assertContentReadAllowed(input.id!); studio.assertCanCopyContent(input.id!); continue }
      assertReadable(studio, authority.getWorkbookModel(state.model.id!) ?? authority.getDocumentModel(state.model.id!) ?? state.model, purpose)
    }
    for (const saved of archived) assertReadable(studio, saved, purpose)
  }
  return { model, unitIds: [...states.keys()], assertAllowed, isCurrent: () => {
    if (studio.isDisposed || authority.isDisposed || studio.currentUserId !== userId) return false
    for (const [id, state] of states) {
      const live = authority.getWorkbookModel(id) ?? authority.getDocumentModel(id)
      if (!live || live.kind !== state.model.kind || authority.editor.history.units[id] !== state.historyOwner
        || (live.kind === 'workbook' ? authority.getWorkbookRevision(id) : authority.getDocumentRevision(id)) !== state.revision
        || authority.editor.history.captureSavepoint(id).generation !== state.generation
        || (live.kind === 'workbook' ? authority.getWorkbookOutputPermissionGeneration(id) : authority.getDocumentOutputPermissionGeneration(id)) !== state.permissionGeneration) return false
    }
    try { assertAllowed(); return true } catch { return false }
  } }
}

export interface OfficeEmbedDependencyCopy { rootId: string; models: OfficeEmbedHostModel[] }
/** Rebind every copied unit owner and each nested source to the independently
 * copied child. Object/block/sheet IDs remain local to their containing unit. */
export function cloneOfficeEmbedDependencyGraph(captured: OfficeEmbedHostModel): OfficeEmbedDependencyCopy {
  const originals = new Map<string, OfficeEmbedHostModel>(), mapping = new Map<string, string>()
  const collect = (model: OfficeEmbedHostModel, path: ReadonlySet<string>) => {
    const id = model.id!
    if (path.has(id)) throw new EmbedError(EmbedErrorCode.CopyNotSupported, { reason: 'cyclic child graph' })
    if (originals.has(id)) return
    originals.set(id, model); mapping.set(id, crypto.randomUUID())
    const nested = new Set(path); nested.add(id)
    for (const descriptor of Object.values(readOfficeEmbedResource(model).embeds)) {
      if (descriptor.lifecycle === 'soft-deleted') continue
      const anchor = officeEmbedStoredAnchor(model, descriptor)
      if (!anchor?.snapshot) throw new EmbedError(EmbedErrorCode.MaterializedChildUnitNotLoaded, { embedId: descriptor.embedId })
      collect(officeEmbeddedSnapshotModel(anchor.snapshot), nested)
    }
  }
  collect(captured, new Set())
  const copies = new Map<string, OfficeEmbedHostModel>()
  for (const [id, model] of originals) {
    const copy = cloneModel(model)
    copy.id = mapping.get(id)!; copy.modified = false
    rebindOwners(copy, mapping)
    copies.set(id, copy)
  }
  const populate = (id: string, path: ReadonlySet<string>): OfficeEmbedHostModel => {
    const copy = copies.get(id)!, original = originals.get(id)!, resource = readOfficeEmbedResource(copy)
    const nested = new Set(path); nested.add(id)
    for (const descriptor of Object.values(resource.embeds)) {
      if (descriptor.lifecycle === 'soft-deleted') continue
      const prior = readOfficeEmbedResource(original).embeds[descriptor.embedId]!
      const anchor = officeEmbedStoredAnchor(original, prior)!, childId = anchor.snapshot!.model.id
      if (nested.has(childId)) throw new EmbedError(EmbedErrorCode.CopyNotSupported, { reason: 'cyclic child graph' })
      const child = populate(childId, nested), nextId = child.id!
      const source: OfficeEmbedSource = { ...descriptor.source, ref: { file: { kind: 'self' }, unit: { selector: nextId, type: child.kind === 'workbook' ? 'sheet' : 'doc' } } }
      descriptor.source = source; delete descriptor.childUnitId
      const priorCopy = officeEmbedStoredAnchor(copy, descriptor)!
      const snapshot = readOfficeEmbeddedSnapshot({ revision: 0, model: child }, nextId)
      if (!snapshot) throw new RangeError('复制后的嵌入依赖超过可移植 JSON 预算。')
      setOfficeEmbedStoredAnchor(copy, descriptor, { ...priorCopy, childId: nextId, source: cloneModel(source), snapshot })
    }
    writeOfficeEmbedResource(copy, resource)
    const publicResource = publicOfficeEmbedResource(copy)
    const rawResources: unknown = Reflect.get(copy, 'resources')
    if (Array.isArray(rawResources)) {
      const resources: readonly unknown[] = rawResources
      Reflect.set(copy, 'resources', [...resources.filter(value => !value || typeof value !== 'object'
        || Reflect.get(value, 'name') !== OFFICE_EMBED_PUBLIC_RESOURCE), ...(publicResource ? [publicResource] : [])])
    }
    return copy
  }
  const root = populate(captured.id!, new Set())
  root.name += ' 副本'
  return { rootId: root.id!, models: [...copies.values()].reverse() }
}
function rebindOwners(value: unknown, mapping: ReadonlyMap<string, string>): void {
  if (!value || typeof value !== 'object') return
  const unitFields = new Set(['unitId', 'documentId', 'workbookId', 'hostUnitId', 'parentUnitId', 'childUnitId', 'childId'])
  for (const [key, child] of Object.entries(value)) {
    if (unitFields.has(key) && typeof child === 'string' && mapping.has(child)) Reflect.set(value, key, mapping.get(child))
    else if (key === 'id' && typeof child === 'string' && mapping.has(child)
      && ['workbook', 'document'].includes(String(Reflect.get(value, 'kind')))) Reflect.set(value, key, mapping.get(child))
    else rebindOwners(child, mapping)
  }
}
