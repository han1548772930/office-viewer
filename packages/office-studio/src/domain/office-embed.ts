import type { DrawingAffineBounds } from './drawing-affine'
import type { SheetShapeMarker } from './sheet-shapes'

/** Fixed v1.6.0 Sheets / Docs surfaces. Rendering and resource loading are separate. */
export const FEmbedHostSurface = Object.freeze({
  DocBlock: 'docs-custom-block', SheetTab: 'sheets-sheet-tab', SheetFloating: 'sheets-floating-object',
} as const)
export type FEmbedHostSurface = typeof FEmbedHostSurface[keyof typeof FEmbedHostSurface]
export const UniverInstanceType = Object.freeze({ UNIVER_DOC: 1, UNIVER_SHEET: 2 } as const)
export type UniverInstanceType = typeof UniverInstanceType[keyof typeof UniverInstanceType]
export type OfficeResourceRefFile = { kind: 'self' } | { kind: 'relative'; path: string } | { kind: 'uri'; uri: string }
export interface OfficeResourceRef {
  file: OfficeResourceRefFile
  unit: { selector: string; type: string }
  part?: { kind: string; [key: string]: string | readonly string[] | undefined }
  extensions?: Readonly<Record<string, string | readonly string[]>>
}
export type FUnitRef = OfficeResourceRef | string
export interface OfficeEmbedSource { ref: FUnitRef; unitType: UniverInstanceType; creationConfig?: Record<string, unknown> }
export interface OfficeEmbedSourceMeta {
  renderHost?: 'dom' | 'sheets-drawing-dom'
  verticalWheelMode?: 'self' | 'host'
  horizontalWheelMode?: 'self' | 'host' | 'expand-then-self'
  floating?: false | { enabled?: boolean; layout?: string; fullscreen?: boolean }
  tab?: false | { enabled?: boolean; container?: 'sheet-tab'; replaceHostMenu?: boolean; hideHostFxBar?: boolean; lockHostRibbon?: boolean; thumbnail?: boolean }
}
export interface EmbedSheetDisplayTarget { subUnitId: string }
export type OfficeEmbedPlacement =
  | { kind: '0'; from: SheetShapeMarker; width: number; height: number }
  | { kind: '1'; from: SheetShapeMarker; to: SheetShapeMarker }
  | ({ kind: '2' } & DrawingAffineBounds)
export type OfficeEmbedPlacementInput = OfficeEmbedPlacement | { kind: OfficeEmbedPlacement['kind']; bounds: DrawingAffineBounds }
export interface OfficeEmbedDescriptor {
  embedId: string
  hostUnitId: string
  hostType: UniverInstanceType
  entry: FEmbedHostSurface
  hostAnchorId: string
  source: OfficeEmbedSource
  childUnitId?: string
  childType: UniverInstanceType
  mode?: 'readonly' | 'interactive'
  sourceMeta?: OfficeEmbedSourceMeta
  displayTarget?: EmbedSheetDisplayTarget
  lifecycle?: 'active' | 'soft-deleted'
  createdAt?: number
  updatedAt?: number
}
export type EmbedHostContext =
  | { resolved: false; entry: FEmbedHostSurface }
  | { resolved: true; entry: typeof FEmbedHostSurface.DocBlock; blockId: string; startIndex: number; index: number }
  | { resolved: true; entry: typeof FEmbedHostSurface.SheetTab; subUnitId: string; index: number; name: string }
  | { resolved: true; entry: typeof FEmbedHostSurface.SheetFloating; subUnitId: string; bounds: DrawingAffineBounds; placement: OfficeEmbedPlacement }
export type OfficeEmbedDescriptorSnapshot = OfficeEmbedDescriptor & { context: EmbedHostContext }
export interface OfficeEmbedResource { version: 1; embeds: Record<string, OfficeEmbedDescriptor> }
export const OFFICE_EMBED_RESOURCE = 'officeEmbedResource'
export const OFFICE_EMBED_PUBLIC_RESOURCE = 'UNIVER_EMBED_RESOURCE_PLUGIN'

export const EmbedErrorCode = Object.freeze({
  HostUnitNotFound: 'EMBED_HOST_UNIT_NOT_FOUND', CreateFailed: 'EMBED_CREATE_FAILED',
  CapabilityNotSupported: 'EMBED_CAPABILITY_NOT_SUPPORTED', HostContextInvalid: 'EMBED_HOST_CONTEXT_INVALID',
  SheetFloatingPlacementRequired: 'EMBED_SHEET_FLOATING_PLACEMENT_REQUIRED', DescriptorNotFound: 'EMBED_DESCRIPTOR_NOT_FOUND',
  DescriptorChildTypeRequired: 'EMBED_DESCRIPTOR_CHILD_TYPE_REQUIRED', DescriptorChildTypeMismatch: 'EMBED_DESCRIPTOR_CHILD_TYPE_MISMATCH',
  DescriptorDisplayTargetInvalid: 'EMBED_DESCRIPTOR_DISPLAY_TARGET_INVALID', ChildUnitAlreadyEmbedded: 'EMBED_CHILD_UNIT_ALREADY_EMBEDDED',
  CopyNotSupported: 'EMBED_COPY_NOT_SUPPORTED', MaterializedChildUnitNotLoaded: 'EMBED_MATERIALIZED_CHILD_UNIT_NOT_LOADED',
  MaterializedChildUnitRequired: 'EMBED_MATERIALIZED_CHILD_UNIT_REQUIRED',
  LocalRuntimeResourceRefUnsupported: 'LOCAL_RUNTIME_RESOURCE_REF_UNSUPPORTED',
  LocalRuntimeResourceRefUnitTypeMismatch: 'LOCAL_RUNTIME_RESOURCE_REF_UNIT_TYPE_MISMATCH',
  LocalRuntimeResourceRefUnitNotFound: 'LOCAL_RUNTIME_RESOURCE_REF_UNIT_NOT_FOUND',
  LocalRuntimeResourceRefDataSelectorUnsupported: 'LOCAL_RUNTIME_RESOURCE_REF_DATA_SELECTOR_UNSUPPORTED',
  LocalRuntimeResourceRefDataUnitTypeUnsupported: 'LOCAL_RUNTIME_RESOURCE_REF_DATA_UNIT_TYPE_UNSUPPORTED',
  LocalRuntimeResourceRefDataUnitNotFound: 'LOCAL_RUNTIME_RESOURCE_REF_DATA_UNIT_NOT_FOUND',
  LocalRuntimeResourceRefDataSheetNotFound: 'LOCAL_RUNTIME_RESOURCE_REF_DATA_SHEET_NOT_FOUND',
  LocalRuntimeResourceRefDataTableNotFound: 'LOCAL_RUNTIME_RESOURCE_REF_DATA_TABLE_NOT_FOUND',
  LocalRuntimeResourceRefRangeInvalid: 'LOCAL_RUNTIME_RESOURCE_REF_RANGE_INVALID',
} as const)
export type EmbedErrorCode = typeof EmbedErrorCode[keyof typeof EmbedErrorCode]
export class EmbedError extends Error {
  readonly code: EmbedErrorCode
  readonly details: unknown
  constructor(code: EmbedErrorCode, details?: unknown) {
    super(code)
    this.name = 'EmbedError'
    this.code = code
    this.details = details
  }
}
export function embedIdentity(value: unknown, field: string): string {
  if (typeof value !== 'string' || !value.trim() || /\p{Cc}/u.test(value)
    || new TextEncoder().encode(value).byteLength > 256) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field })
  return value
}
export function embedDisplayTarget(value: unknown, childType: UniverInstanceType): EmbedSheetDisplayTarget | undefined {
  if (value === undefined) return
  if (childType !== UniverInstanceType.UNIVER_SHEET || !value || typeof value !== 'object' || Array.isArray(value)
    || Object.keys(value).length !== 1 || !Object.hasOwn(value, 'subUnitId')) {
    throw new EmbedError(EmbedErrorCode.DescriptorDisplayTargetInvalid, { childType })
  }
  try { return { subUnitId: embedIdentity(Reflect.get(value, 'subUnitId'), 'subUnitId') } }
  catch { throw new EmbedError(EmbedErrorCode.DescriptorDisplayTargetInvalid, { childType }) }
}
/** Anchor hydration checks the locator without loading or interpreting a provider. */
export function readOfficeEmbedSource(value: unknown): OfficeEmbedSource | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return
  const source = value as Partial<OfficeEmbedSource>
  if (source.unitType !== 1 && source.unitType !== 2 || source.ref === undefined) return
  if (typeof source.ref !== 'string') {
    const ref = source.ref
    if (!ref || typeof ref !== 'object' || !ref.file || !['self', 'relative', 'uri'].includes(ref.file.kind)
      || !ref.unit || typeof ref.unit.selector !== 'string' || !ref.unit.selector
      || typeof ref.unit.type !== 'string' || !ref.unit.type) return
  } else if (!source.ref) return
  if (source.creationConfig !== undefined && (!source.creationConfig || typeof source.creationConfig !== 'object'
    || Array.isArray(source.creationConfig))) return
  return { ref: source.ref, unitType: source.unitType,
    ...(source.creationConfig === undefined ? {} : { creationConfig: source.creationConfig }) }
}
