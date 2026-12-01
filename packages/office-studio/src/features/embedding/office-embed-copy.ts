import { cloneModel } from '../../domain/serialization'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, embedDisplayTarget, embedIdentity, readOfficeEmbedSource, type OfficeEmbedDescriptor } from '../../domain/office-embed'
import { readOfficeEmbeddedAnchor, type OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import { normalizeOfficeResourceRef, officeResourceRefUnitType } from './office-resource-ref'

export interface OfficeEmbedCarrierCopyOptions {
  hostUnitId: string
  hostType: 1 | 2
  hostAnchorId: string
  entry: OfficeEmbedDescriptor['entry']
  descriptor?: OfficeEmbedDescriptor
  embedId?: string
}
export interface OfficeEmbedCarrierCopy {
  anchor: OfficeEmbeddedAnchor
  descriptor?: OfficeEmbedDescriptor
}

/** Copy the authored relationship, retaining its source reference. Runtime
 * child ownership is not copied. The caller publishes carrier and descriptor
 * together in its existing content transaction. */
export function copyOfficeEmbedCarrier(input: OfficeEmbeddedAnchor, options: OfficeEmbedCarrierCopyOptions): OfficeEmbedCarrierCopy {
  const original = readOfficeEmbeddedAnchor(input), prior = options.descriptor
  if (!original || prior && (prior.embedId !== original.embeddingId
    || prior.lifecycle !== undefined && prior.lifecycle !== 'active')) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid)
  }
  embedIdentity(options.hostUnitId, 'hostUnitId')
  embedIdentity(options.hostAnchorId, 'hostAnchorId')
  const embedId = options.embedId ?? crypto.randomUUID()
  embedIdentity(embedId, 'embedId')
  if (options.hostType !== 1 && options.hostType !== 2 || options.hostType === 1 && options.entry !== FEmbedHostSurface.DocBlock
    || options.hostType === 2 && options.entry !== FEmbedHostSurface.SheetFloating && options.entry !== FEmbedHostSurface.SheetTab) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid)
  }
  const anchor = cloneModel(original), source = prior?.source ?? original.source
  anchor.embeddingId = embedId
  anchor.parentUnitId = options.hostUnitId
  if (!source) {
    // A pinned snapshot is already self-contained. A service-only ID is not:
    // generating an ID locally cannot create the corresponding server relation.
    if (!anchor.snapshot) throw new EmbedError(EmbedErrorCode.CopyNotSupported, { reason: 'server relationship requires a captured snapshot' })
    return { anchor }
  }
  if (!readOfficeEmbedSource(source)) throw new EmbedError(EmbedErrorCode.DescriptorChildTypeRequired)
  const normalizedSource = { ...cloneModel(source), ref: normalizeOfficeResourceRef(source.ref) }
  if (officeResourceRefUnitType(normalizedSource.ref) !== normalizedSource.unitType
    || prior && prior.childType !== normalizedSource.unitType
    || original.snapshot && (original.snapshot.model.kind === 'workbook' ? 2 : 1) !== normalizedSource.unitType) {
    throw new EmbedError(EmbedErrorCode.DescriptorChildTypeMismatch)
  }
  const descriptor: OfficeEmbedDescriptor = {
    ...(prior ? cloneModel(prior) : {
      childType: normalizedSource.unitType, mode: anchor.interaction ?? 'interactive',
      ...(anchor.sourceMeta ? { sourceMeta: cloneModel(anchor.sourceMeta) } : {}),
      ...(anchor.displayTarget ? { displayTarget: cloneModel(anchor.displayTarget) } : {}),
    }),
    embedId, hostUnitId: options.hostUnitId, hostType: options.hostType,
    hostAnchorId: options.hostAnchorId, entry: options.entry, source: normalizedSource, lifecycle: 'active',
  }
  delete descriptor.childUnitId
  delete descriptor.createdAt
  delete descriptor.updatedAt
  embedDisplayTarget(descriptor.displayTarget, descriptor.childType)
  if (descriptor.mode !== undefined && descriptor.mode !== 'readonly' && descriptor.mode !== 'interactive') {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid)
  }
  anchor.source = cloneModel(normalizedSource)
  if (prior) for (const [field, value] of [['interaction', descriptor.mode], ['sourceMeta', descriptor.sourceMeta],
    ['displayTarget', descriptor.displayTarget]] as const) {
    if (value === undefined) delete anchor[field]
    else Object.assign(anchor, { [field]: cloneModel(value) })
  }
  if (!anchor.snapshot) anchor.childId = normalizedSource.ref.unit.selector
  return { anchor, descriptor }
}
