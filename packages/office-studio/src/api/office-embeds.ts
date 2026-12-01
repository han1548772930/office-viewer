import type { FDocument, FOffice, FWorkbook } from './facade'
import type { OfficeStudio } from './office-studio'
import { cloneModel } from '../domain/serialization'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, type EmbedSheetDisplayTarget, type FUnitRef,
  type OfficeEmbedDescriptor, type OfficeEmbedDescriptorSnapshot, type OfficeEmbedPlacementInput,
  type OfficeEmbedSource, type OfficeEmbedSourceMeta } from '../domain/office-embed'
import type { DrawingAffineBounds } from '../domain/drawing-affine'
import { OFFICE_EMBED_COMMANDS, officeEmbedDescriptor, officeEmbedHostModel, type OfficeEmbedCreateCommandInput } from '../features/embedding/office-embed-commands'
import { resolveOfficeEmbedContext, type OfficeEmbedHostContextInput } from '../features/embedding/office-embed-host'
import { officeEmbedRuntimeFor, type OfficeLoadUnitOptions } from '../features/embedding/office-embed-runtime'

export type FUnitFacade<T extends 1 | 2 | undefined> = T extends 1 ? FDocument : T extends 2 ? FWorkbook : FDocument | FWorkbook
export interface OfficeCreateEmbedParams<T extends 1 | 2 = 1 | 2> {
  embedId?: string
  host: { unitId: string; surface: OfficeEmbedDescriptor['entry']; anchorId?: string; context?: OfficeEmbedHostContextInput }
  content: OfficeEmbedSource & { unitType: T }
  interaction?: OfficeEmbedDescriptor['mode']; sourceMeta?: OfficeEmbedSourceMeta; displayTarget?: EmbedSheetDisplayTarget
}
export interface OfficeEmbedTarget { hostUnitId: string; embedId: string }
export type OfficeLoadEmbedOptions = Omit<OfficeLoadUnitOptions, 'unitType'>

export function createOfficeEmbed<T extends 1 | 2>(studio: OfficeStudio, api: FOffice, input: OfficeCreateEmbedParams<T>): FEmbed<FUnitFacade<T>> {
  const request: OfficeEmbedCreateCommandInput = { embedId: input.embedId ?? crypto.randomUUID(), hostUnitId: input.host.unitId,
    entry: input.host.surface, source: input.content, requestedHostAnchorId: input.host.anchorId, hostContext: input.host.context,
    mode: input.interaction, sourceMeta: input.sourceMeta, displayTarget: input.displayTarget }
  const descriptor = studio.executeCommandSync<OfficeEmbedCreateCommandInput, OfficeEmbedDescriptor>(OFFICE_EMBED_COMMANDS.create, request)
  return new FEmbed(studio, api, descriptor)
}

/** Getters resolve the current author anchor. A handle survives geometry changes
 * and removal, while every mutation goes through the shared command registry. */
export class FEmbed<TUnitFacade = FDocument | FWorkbook> {
  private readonly initial: OfficeEmbedDescriptor
  private readonly studio: OfficeStudio
  private readonly api: FOffice
  constructor(studio: OfficeStudio, api: FOffice, descriptor: OfficeEmbedDescriptor) {
    this.studio = studio; this.api = api; this.initial = cloneModel(descriptor)
  }
  getId(): string { return this.initial.embedId }
  getHostUnitId(): string { return this.initial.hostUnitId }
  getHostAnchorId(): string { return this.initial.hostAnchorId }
  getChildUnitId(): string | undefined { return officeEmbedRuntimeFor(this.studio).resolvedChild(this.getHostUnitId(), this.getId()) ?? this.current().childUnitId }
  getHostType(): 1 | 2 { return this.current().hostType }
  getChildType(): 1 | 2 { return this.current().childType }
  getEntry(): OfficeEmbedDescriptor['entry'] { return this.current().entry }
  getDescriptor(): OfficeEmbedDescriptorSnapshot {
    const model = officeEmbedHostModel(this.studio, this.getHostUnitId()), descriptor = this.current(), childUnitId = this.getChildUnitId()
    return cloneModel({ ...descriptor, ...(childUnitId ? { childUnitId } : {}), context: resolveOfficeEmbedContext(model, descriptor) })
  }
  getBounds(): DrawingAffineBounds | null { const context = this.getDescriptor().context; return context.resolved && context.entry === FEmbedHostSurface.SheetFloating ? context.bounds : null }
  setBounds(bounds: DrawingAffineBounds): boolean {
    if (this.getEntry() !== FEmbedHostSurface.SheetFloating) throw new EmbedError(EmbedErrorCode.CapabilityNotSupported, this.target())
    return this.studio.executeCommandSync(OFFICE_EMBED_COMMANDS.bounds, { ...this.target(), bounds })
  }
  getPlacement() { const context = this.getDescriptor().context; return context.resolved && context.entry === FEmbedHostSurface.SheetFloating ? context.placement : null }
  setPlacement(placement: OfficeEmbedPlacementInput): boolean {
    if (this.getEntry() !== FEmbedHostSurface.SheetFloating) throw new EmbedError(EmbedErrorCode.CapabilityNotSupported, this.target())
    return this.studio.executeCommandSync(OFFICE_EMBED_COMMANDS.placement, { ...this.target(), placement })
  }
  getDisplayTarget(): EmbedSheetDisplayTarget | undefined {
    const target = this.current().displayTarget
    return target === undefined ? undefined : cloneModel(target)
  }
  setDisplayTarget(displayTarget?: EmbedSheetDisplayTarget): boolean { return this.studio.executeCommandSync(OFFICE_EMBED_COMMANDS.displayTarget, { ...this.target(), displayTarget }) }
  async loadAsync<TLoadFacade = TUnitFacade>(options: OfficeLoadEmbedOptions = {}): Promise<TLoadFacade> {
    const result = await officeEmbedRuntimeFor(this.studio).loadEmbed(this.getHostUnitId(), this.getId(), options)
    const facade = result.unitType === 1 ? this.api.getDocument(result.unitId) : this.api.getWorkbook(result.unitId)
    if (!facade) throw new EmbedError(EmbedErrorCode.MaterializedChildUnitNotLoaded, result)
    // The fixed facade permits a caller-selected public facade type. The
    // runtime has already checked the concrete unit and its current permission.
    return facade as TLoadFacade
  }
  remove(): boolean { return this.studio.executeCommandSync(OFFICE_EMBED_COMMANDS.remove, this.target()) }
  private target(): OfficeEmbedTarget { return { hostUnitId: this.getHostUnitId(), embedId: this.getId() } }
  private current(): OfficeEmbedDescriptor {
    const descriptor = officeEmbedDescriptor(this.studio, this.getHostUnitId(), this.getId())
    return descriptor ?? this.initial
  }
}
export type { OfficeLoadUnitOptions, FUnitRef }
