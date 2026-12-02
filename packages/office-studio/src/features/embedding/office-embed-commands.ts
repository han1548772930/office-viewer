import type { OfficeStudio } from '../../api/office-studio'
import { cloneModel } from '../../domain/serialization'
import { cloneCommandPayload } from '../../platform/commands/command-payload'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, embedDisplayTarget, embedIdentity, readOfficeEmbedSource,
  type OfficeEmbedDescriptor, type OfficeEmbedSource, type OfficeEmbedSourceMeta, type EmbedSheetDisplayTarget,
  type OfficeEmbedPlacementInput } from '../../domain/office-embed'
import type { DrawingAffineBounds } from '../../domain/drawing-affine'
import { equivalentModelData } from '../../platform/commands/model-equivalence'
import { normalizeOfficeResourceRef, officeResourceRefUnitType } from './office-resource-ref'
import { readOfficeEmbedResource, writeOfficeEmbedResource, type OfficeEmbedHostModel } from './office-embed-model'
import { createOfficeEmbedAnchor, normalizeEmbedHostContext, removeOfficeEmbedAnchor, setOfficeEmbedBounds,
  setOfficeEmbedPlacement, updateOfficeEmbedAnchor, type OfficeEmbedHostContextInput } from './office-embed-host'
import { captureOfficeEmbedSnapshot } from './office-embed-runtime'
import { officeEmbedStoredAnchor, setOfficeEmbedStoredAnchor } from './office-embed-storage'
import { copyOfficeEmbedCarrier } from './office-embed-copy'
import { readOfficeEmbeddedSnapshot } from '../../domain/office-embedded-snapshot'

export const OFFICE_EMBED_COMMANDS = Object.freeze({
  create: 'embed.command.create', copy: 'embed.command.copy', remove: 'embed.command.remove',
  bounds: 'embed.command.set-bounds', displayTarget: 'embed.command.set-display-target', placement: 'embed.command.set-sheet-placement',
} as const)
export interface OfficeEmbedCreateCommandInput {
  embedId: string; hostUnitId: string; hostType?: 1 | 2; entry: OfficeEmbedDescriptor['entry']; source: OfficeEmbedSource
  requestedHostAnchorId?: string; mode?: OfficeEmbedDescriptor['mode']; sourceMeta?: OfficeEmbedSourceMeta
  displayTarget?: EmbedSheetDisplayTarget; hostContext?: OfficeEmbedHostContextInput
}
export interface OfficeEmbedCommandTarget { hostUnitId: string; embedId: string }
export interface OfficeEmbedCopyCommandInput {
  hostUnitId: string; sourceEmbedId: string; nextEmbedId: string; requestedHostAnchorId?: string; hostContext?: OfficeEmbedHostContextInput
}
export function officeEmbedHostModel(studio: OfficeStudio, hostUnitId: string): OfficeEmbedHostModel {
  embedIdentity(hostUnitId, 'hostUnitId')
  if (studio.isDisposed) throw new Error('工作台已销毁。')
  const model = studio.getWorkbookModel(hostUnitId) ?? studio.getDocumentModel(hostUnitId)
  if (!model) throw new EmbedError(EmbedErrorCode.HostUnitNotFound, { hostUnitId })
  return model
}
export function officeEmbedDescriptor(studio: OfficeStudio, hostUnitId: string, embedId: string): OfficeEmbedDescriptor | undefined {
  const model = officeEmbedHostModel(studio, hostUnitId)
  return readOfficeEmbedResource(model).embeds[embedId]
}
function commitHost(studio: OfficeStudio, hostUnitId: string, label: string, update: (model: OfficeEmbedHostModel) => void): boolean {
  const model = officeEmbedHostModel(studio, hostUnitId)
  return model.kind === 'workbook' ? studio.commitWorkbook(hostUnitId, label, update, false) : studio.commitDocument(hostUnitId, label, update)
}
function requireDescriptor(model: OfficeEmbedHostModel, embedId: string): OfficeEmbedDescriptor {
  const descriptor = readOfficeEmbedResource(model).embeds[embedId]
  if (!descriptor || descriptor.lifecycle === 'soft-deleted') throw new EmbedError(EmbedErrorCode.DescriptorNotFound, { embedId })
  return descriptor
}
function create(studio: OfficeStudio, raw: OfficeEmbedCreateCommandInput): OfficeEmbedDescriptor {
  const input = cloneCommandPayload(raw), model = officeEmbedHostModel(studio, input.hostUnitId)
  embedIdentity(input.embedId, 'embedId')
  const hostType = model.kind === 'workbook' ? 2 : 1, source = readOfficeEmbedSource(input.source)
  if (!source) throw new EmbedError(EmbedErrorCode.DescriptorChildTypeRequired)
  const ref = normalizeOfficeResourceRef(source.ref), childType = officeResourceRefUnitType(ref)
  if (source.unitType !== childType) throw new EmbedError(EmbedErrorCode.DescriptorChildTypeMismatch)
  if (input.hostType !== undefined && input.hostType !== hostType
    || hostType === 1 && (childType !== 2 || input.entry !== FEmbedHostSurface.DocBlock)
    || hostType === 2 && (input.entry === FEmbedHostSurface.SheetTab ? childType !== 1 : input.entry !== FEmbedHostSurface.SheetFloating)) {
    throw new EmbedError(EmbedErrorCode.CapabilityNotSupported, { hostType, childType, entry: input.entry })
  }
  const context = normalizeEmbedHostContext(input.entry, input.hostContext), now = Date.now()
  const hostAnchorId = input.requestedHostAnchorId ?? `${input.entry}:${input.embedId}`
  embedIdentity(hostAnchorId, 'hostAnchorId')
  const descriptor: OfficeEmbedDescriptor = { embedId: input.embedId, hostUnitId: input.hostUnitId, hostType, childType,
    hostAnchorId, entry: input.entry, source: { ...source, ref }, mode: input.mode ?? 'interactive', lifecycle: 'active', createdAt: now, updatedAt: now,
    ...(input.sourceMeta === undefined ? {} : { sourceMeta: input.sourceMeta }),
    ...(input.displayTarget === undefined ? {} : { displayTarget: embedDisplayTarget(input.displayTarget, childType) }) }
  const child = ref.file.kind === 'self' ? studio.getWorkbookModel(ref.unit.selector) ?? studio.getDocumentModel(ref.unit.selector) : undefined
  const original = child ? captureOfficeEmbedSnapshot(studio, child, 'snapshot') : undefined
  original?.assertAllowed()
  if (original && !original.isCurrent()) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'attachment changed during insertion' })
  const changed = commitHost(studio, input.hostUnitId, '插入嵌入文档', candidate => {
    const resource = readOfficeEmbedResource(candidate)
    if (resource.embeds[input.embedId]) throw new EmbedError(EmbedErrorCode.CreateFailed, { reason: 'duplicate embed id' })
    createOfficeEmbedAnchor(studio, candidate, descriptor, context)
    resource.embeds[input.embedId] = descriptor
    if (original && child) {
      const snapshot = readOfficeEmbeddedSnapshot({ revision: child.kind === 'workbook' ? studio.getWorkbookRevision(child.id!) : studio.getDocumentRevision(child.id!), model: original.model }, child.id!)
      const anchor = officeEmbedStoredAnchor(candidate, descriptor)
      if (!snapshot || !anchor) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'attachment cannot be retained' })
      setOfficeEmbedStoredAnchor(candidate, descriptor, { ...anchor, childId: child.id!, snapshot: cloneModel(snapshot), originalSnapshot: cloneModel(snapshot) })
    }
    writeOfficeEmbedResource(candidate, resource)
  })
  if (!changed) throw new EmbedError(EmbedErrorCode.CreateFailed)
  return cloneModel(descriptor)
}

export function registerOfficeEmbedCommands(studio: OfficeStudio): void {
  studio.registerCommand<OfficeEmbedCreateCommandInput, OfficeEmbedDescriptor>(OFFICE_EMBED_COMMANDS.create, input => create(studio, input))
  studio.registerCommand<OfficeEmbedCommandTarget, boolean>(OFFICE_EMBED_COMMANDS.remove, raw => {
    const input = cloneCommandPayload(raw), descriptor = officeEmbedDescriptor(studio, input.hostUnitId, input.embedId)
    if (!descriptor || descriptor.lifecycle === 'soft-deleted') return false
    return commitHost(studio, input.hostUnitId, '删除嵌入文档', model => {
      const resource = readOfficeEmbedResource(model), current = requireDescriptor(model, input.embedId)
      removeOfficeEmbedAnchor(studio, model, current)
      resource.embeds[input.embedId] = { ...current, lifecycle: 'soft-deleted', updatedAt: Date.now() }
      writeOfficeEmbedResource(model, resource)
    })
  })
  studio.registerCommand<OfficeEmbedCommandTarget & { displayTarget?: EmbedSheetDisplayTarget }, boolean>(OFFICE_EMBED_COMMANDS.displayTarget, raw => {
    const input = cloneCommandPayload(raw)
    const descriptor = officeEmbedDescriptor(studio, input.hostUnitId, input.embedId)
    if (!descriptor || descriptor.lifecycle === 'soft-deleted') return false
    const accepted = embedDisplayTarget(input.displayTarget, descriptor.childType)
    if (equivalentModelData(descriptor.displayTarget, accepted)) return true
    return commitHost(studio, input.hostUnitId, '设置嵌入显示目标', model => {
      const descriptor = requireDescriptor(model, input.embedId), displayTarget = embedDisplayTarget(input.displayTarget, descriptor.childType)
      if (equivalentModelData(descriptor.displayTarget, displayTarget)) return
      updateOfficeEmbedAnchor(studio, model, descriptor, anchor => {
        const next = { ...anchor }; if (displayTarget) next.displayTarget = displayTarget; else delete next.displayTarget; return next
      })
      const resource = readOfficeEmbedResource(model), next = { ...descriptor, updatedAt: Date.now() }
      if (displayTarget) next.displayTarget = displayTarget; else delete next.displayTarget
      resource.embeds[input.embedId] = next; writeOfficeEmbedResource(model, resource)
    })
  })
  studio.registerCommand<OfficeEmbedCommandTarget & { bounds: DrawingAffineBounds }, boolean>(OFFICE_EMBED_COMMANDS.bounds, raw => {
    const input = cloneCommandPayload(raw)
    return commitHost(studio, input.hostUnitId, '调整嵌入尺寸', model => setOfficeEmbedBounds(studio, model, requireDescriptor(model, input.embedId), input.bounds))
  })
  studio.registerCommand<OfficeEmbedCommandTarget & { placement: OfficeEmbedPlacementInput }, boolean>(OFFICE_EMBED_COMMANDS.placement, raw => {
    const input = cloneCommandPayload(raw)
    return commitHost(studio, input.hostUnitId, '设置嵌入放置方式', model => setOfficeEmbedPlacement(studio, model, requireDescriptor(model, input.embedId), input.placement))
  })
  studio.registerCommand<OfficeEmbedCopyCommandInput, OfficeEmbedDescriptor>(OFFICE_EMBED_COMMANDS.copy, raw => {
    const input = cloneCommandPayload(raw), source = officeEmbedDescriptor(studio, input.hostUnitId, input.sourceEmbedId)
    if (!source || source.lifecycle === 'soft-deleted') throw new EmbedError(EmbedErrorCode.DescriptorNotFound)
    studio.assertCanCopyContent(input.hostUnitId)
    const captured = captureOfficeEmbedSnapshot(studio, officeEmbedHostModel(studio, input.hostUnitId), 'copy', new Set([source.embedId]))
    const anchor = officeEmbedStoredAnchor(captured.model, source)
    if (!anchor) throw new EmbedError(EmbedErrorCode.HostContextInvalid)
    const copied = copyOfficeEmbedCarrier(anchor, { hostUnitId: input.hostUnitId, hostType: source.hostType,
      hostAnchorId: input.requestedHostAnchorId ?? `${source.entry}:${input.nextEmbedId}`, entry: source.entry,
      embedId: input.nextEmbedId, descriptor: source })
    const descriptor = copied.descriptor!
    const context = normalizeEmbedHostContext(source.entry, input.hostContext)
    if (!captured.isCurrent()) throw new Error('复制期间嵌入内容或权限已变化。')
    const changed = commitHost(studio, input.hostUnitId, '复制嵌入文档', candidate => {
      const resource = readOfficeEmbedResource(candidate)
      if (resource.embeds[descriptor.embedId]) throw new EmbedError(EmbedErrorCode.CreateFailed, { reason: 'duplicate embed id' })
      createOfficeEmbedAnchor(studio, candidate, descriptor, context)
      setOfficeEmbedStoredAnchor(candidate, descriptor, copied.anchor)
      resource.embeds[descriptor.embedId] = descriptor
      writeOfficeEmbedResource(candidate, resource)
    })
    if (!changed) throw new EmbedError(EmbedErrorCode.CreateFailed)
    return cloneModel(descriptor)
  })
}
