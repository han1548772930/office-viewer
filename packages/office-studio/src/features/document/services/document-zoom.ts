import type { DocumentModel } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

/** The public Docs contract stores a ratio; Ribbon and Footer display percent. */
export const DOCUMENT_ZOOM_SHORTCUTS = [50, 80, 100, 130, 150, 170, 200, 400] as const
export const DOCUMENT_DEFAULT_ZOOM_RATIO = 1

// ONLYOFFICE word/sdk-all.js Iph levels (99dbe255893b), through the public 400% limit.
const DOCUMENT_WHEEL_ZOOM_LEVELS = [50, 60, 70, 80, 90, 100, 110, 120, 130, 140, 150, 160, 170, 180, 190, 200,
  210, 220, 230, 240, 250, 260, 270, 280, 290, 300, 320, 340, 360, 380, 400]

export function nextDocumentWheelZoom(current: number, direction: -1 | 1): number {
  if (direction === 1) {
    for (const level of DOCUMENT_WHEEL_ZOOM_LEVELS) if (level > current) return level
  } else {
    for (let index = DOCUMENT_WHEEL_ZOOM_LEVELS.length - 1; index >= 0; index--) {
      const level = DOCUMENT_WHEEL_ZOOM_LEVELS[index]!
      if (level < current) return level
    }
  }
  return current
}

export function documentZoomOptions(current: number): { label: string; value: number }[] {
  const values: number[] = [...DOCUMENT_ZOOM_SHORTCUTS]
  if (!values.includes(current)) values.push(current)
  return values.sort((left, right) => left - right).map(value => ({ label: `${value}%`, value }))
}

export function validateDocumentZoomRatio(value: unknown): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < 0.1 || value > 4) {
    throw new RangeError('文档缩放比例须为 0.1 到 4 之间的有限数。')
  }
  return value
}

export function documentEffectiveZoomRatio(model: Pick<DocumentModel, 'metadata'>): number {
  const value = model.metadata?.documentZoomRatio
  return value === undefined || value === null ? DOCUMENT_DEFAULT_ZOOM_RATIO : validateDocumentZoomRatio(value)
}

/** View settings must not advance the content revision or invalidate text input. */
export function equivalentDocumentContent(left: DocumentModel, right: DocumentModel): boolean {
  const content = (model: DocumentModel): DocumentModel => {
    const metadata = { ...model.metadata }
    delete metadata.documentZoomRatio
    return { ...model, metadata: Object.keys(metadata).length ? metadata : undefined }
  }
  return equivalentModelData(content(left), content(right), ['modified'])
}

/** Undo/redo restores content while retaining the user's current document view. */
export function preserveDocumentZoomRatio(target: DocumentModel, source: DocumentModel): void {
  if (source.metadata?.documentZoomRatio !== undefined) {
    target.metadata = { ...target.metadata, documentZoomRatio: documentEffectiveZoomRatio(source) }
  } else if (target.metadata) delete target.metadata.documentZoomRatio
}
