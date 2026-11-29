import type { ChartModel } from './model'

/** Shared chart painting, derived data and hit geometry require presentation
 * and a local frame, independently of worksheet/document source ownership. */
export type ChartRenderInput = Omit<ChartModel,'sheetId'|'source'>
