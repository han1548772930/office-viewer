import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, OFFICE_EMBED_PUBLIC_RESOURCE, OFFICE_EMBED_RESOURCE,
  embedDisplayTarget, embedIdentity, readOfficeEmbedSource, type OfficeEmbedDescriptor, type OfficeEmbedResource } from '../../domain/office-embed'
import { normalizeOfficeResourceRef, officeResourceRefUnitType } from './office-resource-ref'

export type OfficeEmbedHostModel = WorkbookModel | DocumentModel

/** The host model owns authored relationships; runtime leases do not enter its history. */
export function readOfficeEmbedResource(model: OfficeEmbedHostModel): OfficeEmbedResource {
  const value = model.metadata?.[OFFICE_EMBED_RESOURCE]
  return value === undefined ? { version: 1, embeds: {} } : normalizeOfficeEmbedResource(value, model)
}

export function normalizeOfficeEmbedResource(value: unknown, model: OfficeEmbedHostModel): OfficeEmbedResource {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Reflect.get(value, 'version') !== 1) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { resource: OFFICE_EMBED_RESOURCE })
  }
  const raw = Reflect.get(value, 'embeds')
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || Object.keys(raw).length > 10000) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field: 'embeds' })
  }
  const embeds: Record<string, OfficeEmbedDescriptor> = {}
  for (const [id, input] of Object.entries(raw)) {
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { embedId: id })
    const descriptor = input as OfficeEmbedDescriptor, source = readOfficeEmbedSource(descriptor.source)
    if (!source) throw new EmbedError(EmbedErrorCode.DescriptorChildTypeRequired, { embedId: id })
    const ref = normalizeOfficeResourceRef(source.ref), childType = officeResourceRefUnitType(ref)
    if (descriptor.embedId !== id || descriptor.hostUnitId !== model.id
      || descriptor.hostType !== (model.kind === 'workbook' ? 2 : 1)
      || !Object.values(FEmbedHostSurface).includes(descriptor.entry)) {
      throw new EmbedError(EmbedErrorCode.HostContextInvalid, { embedId: id })
    }
    embedIdentity(id, 'embedId'); embedIdentity(descriptor.hostAnchorId, 'hostAnchorId')
    if (descriptor.childUnitId !== undefined) embedIdentity(descriptor.childUnitId, 'childUnitId')
    if (childType !== source.unitType || descriptor.childType !== childType) throw new EmbedError(EmbedErrorCode.DescriptorChildTypeMismatch, { embedId: id })
    if (descriptor.mode !== undefined && descriptor.mode !== 'readonly' && descriptor.mode !== 'interactive'
      || descriptor.lifecycle !== undefined && descriptor.lifecycle !== 'active' && descriptor.lifecycle !== 'soft-deleted') {
      throw new EmbedError(EmbedErrorCode.HostContextInvalid, { embedId: id })
    }
    for (const field of ['createdAt', 'updatedAt'] as const) if (descriptor[field] !== undefined
      && (!Number.isSafeInteger(descriptor[field]) || descriptor[field]! < 0)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field })
    Object.defineProperty(embeds, id, { enumerable: true, configurable: true, writable: true,
      value: cloneModel({ ...descriptor, source: { ...source, ref }, displayTarget: embedDisplayTarget(descriptor.displayTarget, childType) }) })
  }
  return { version: 1, embeds }
}

export function writeOfficeEmbedResource(model: OfficeEmbedHostModel, resource: OfficeEmbedResource): void {
  model.metadata = { ...model.metadata, [OFFICE_EMBED_RESOURCE]: normalizeOfficeEmbedResource(resource, model) }
}

export function importOfficeEmbedResource(model: OfficeEmbedHostModel, resources: unknown): void {
  if (resources === undefined) return
  if (!Array.isArray(resources)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field: 'resources' })
  const entries = resources.filter(value => value && typeof value === 'object' && Reflect.get(value, 'name') === OFFICE_EMBED_PUBLIC_RESOURCE)
  if (!entries.length) return
  if (entries.length > 1) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'duplicate embed resource' })
  let value: unknown = Reflect.get(entries[0], 'data')
  if (typeof value === 'string') {
    if (value.length > 16 * 1024 * 1024) throw new RangeError('嵌入资源超过单次文本预算。')
    try { value = JSON.parse(value) } catch { throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'invalid embed JSON' }) }
  }
  writeOfficeEmbedResource(model, normalizeOfficeEmbedResource(value, model))
}

export function publicOfficeEmbedResource(model: OfficeEmbedHostModel): { name: string; data: string } | undefined {
  const resource = readOfficeEmbedResource(model)
  if (!Object.keys(resource.embeds).length) return
  // A materialized id is runtime state. The source is the persisted locator.
  for (const descriptor of Object.values(resource.embeds)) delete descriptor.childUnitId
  return { name: OFFICE_EMBED_PUBLIC_RESOURCE, data: JSON.stringify(resource) }
}
