import type { Disposable } from '../../api/events.ts'
import type { PdfWorkbenchAction, PdfWorkbenchActionParams } from './pdf-workbench-actions.ts'
import { normalizePdfDestination } from './pdf-destination.ts'
import { normalizePdfTableTheme } from './pdf-structured-content.ts'
import { assertPdfControlData } from './pdf-control-data.ts'

export interface PdfWorkbenchHost {
  current(): boolean
  focused(): boolean
  capture(): () => boolean
  run(action: PdfWorkbenchAction, params: Readonly<PdfWorkbenchActionParams>): boolean
  prepareSequence?(): boolean
  prepareOutput?(): boolean
}

function actionParams(value: unknown): Readonly<PdfWorkbenchActionParams> {
  assertPdfControlData(value)
  if (!value || typeof value !== 'object' || !('unitId' in value) || typeof value.unitId !== 'string' || !value.unitId) {
    throw new TypeError('Invalid PDF workbench unit.')
  }
  const { unitId, pageId, objectId, annotationPlacement, tableTheme, pageIds, index, stampName, zoom, layout, value: setting, at, widgetPoint, rows, columns, selectionStart, selectionEnd, destination, direction, step, openPanel, preserveScroll } = value as PdfWorkbenchActionParams
  if (annotationPlacement !== undefined) {
    const { bounds, angle } = annotationPlacement ?? {}
    if (!pageId || !objectId || setting !== undefined || !Array.isArray(bounds) || bounds.length !== 4
      || ![...bounds].every(v => Number.isFinite(v) && v >= 0 && v <= 1) || bounds[2] <= bounds[0]
      || bounds[3] <= bounds[1] || !Number.isFinite(angle)) throw new TypeError('Invalid PDF annotation placement.')
  }
  if (pageId !== undefined && (typeof pageId !== 'string' || !pageId)
    || objectId !== undefined && (typeof objectId !== 'string' || !objectId.trim() || objectId.length > 256)
    || pageIds !== undefined && (!Array.isArray(pageIds) || !pageIds.length || pageIds.length > 4000
      || Array.from(pageIds).some(id => typeof id !== 'string' || !id.trim()) || new Set(pageIds).size !== pageIds.length)
    || index !== undefined && !Number.isSafeInteger(index)
    || preserveScroll !== undefined && typeof preserveScroll !== 'boolean'
    || openPanel !== undefined && typeof openPanel !== 'boolean'
    || direction !== undefined && !['left', 'right', 'up', 'down'].includes(direction)
    || step !== undefined && step !== 1 && step !== 10
    || stampName !== undefined && typeof stampName !== 'string'
    || setting !== undefined && typeof setting !== 'string' && !Number.isFinite(setting)
    || zoom !== undefined && zoom !== 'fit-page' && zoom !== 'fit-width' && !Number.isFinite(zoom)
    || layout !== undefined && layout !== 'single' && layout !== 'continuous'
    || widgetPoint !== undefined && (!Array.isArray(widgetPoint) || widgetPoint.length !== 2
      || !Array.from(widgetPoint).every(n => Number.isSafeInteger(n) && n >= 0 && n <= 0x7fffffff))
    || at !== undefined && (!Array.isArray(at) || at.length !== 2 || !Array.from(at).every(point => Number.isFinite(point) && point >= 0 && point <= 1))
    || rows !== undefined && (!Number.isSafeInteger(rows) || rows < 1)
    || columns !== undefined && (!Number.isSafeInteger(columns) || columns < 1)
    || selectionStart !== undefined && (!Number.isSafeInteger(selectionStart) || selectionStart < 0)
    || selectionEnd !== undefined && (!Number.isSafeInteger(selectionEnd) || selectionEnd < 0)
    || selectionStart !== undefined && selectionEnd !== undefined && selectionEnd < selectionStart) {
    throw new TypeError('Invalid PDF workbench parameters.')
  }
  return Object.freeze({ unitId, pageId, index, stampName, zoom, layout, value: setting, at: at && Object.freeze([at[0], at[1]] as const), rows, columns, selectionStart, selectionEnd,
    ...(widgetPoint === undefined ? {} : { widgetPoint: Object.freeze([widgetPoint[0], widgetPoint[1]] as const) }),
    ...(objectId === undefined ? {} : { objectId }),
    ...(annotationPlacement && { annotationPlacement: Object.freeze({ angle: annotationPlacement.angle,
      bounds: Object.freeze([...annotationPlacement.bounds] as const) }) }),
    ...(tableTheme === undefined ? {} : { tableTheme: normalizePdfTableTheme(tableTheme) }),
    ...(preserveScroll === undefined ? {} : { preserveScroll }),
    ...(openPanel === undefined ? {} : { openPanel }),
    ...(direction === undefined ? {} : { direction }), ...(step === undefined ? {} : { step }),
    ...(pageIds === undefined ? {} : { pageIds: Object.freeze([...pageIds]) }),
    ...(destination === undefined ? {} : { destination: normalizePdfDestination(destination) }) })
}

interface Binding { host: PdfWorkbenchHost; leases: number }

/** Routes view operations to a mounted workbench without storing view state in the PDF. */
export class PdfWorkbenchHosts {
  private readonly units = new Map<string, Map<PdfWorkbenchHost, Binding>>()
  private readonly explicit = new WeakMap<object, Binding | undefined>()

  bind(unitId: string, host: PdfWorkbenchHost): Disposable {
    const hosts = this.units.get(unitId) ?? new Map<PdfWorkbenchHost, Binding>()
    const binding = hosts.get(host) ?? { host, leases: 0 }
    binding.leases++
    hosts.set(host, binding)
    this.units.set(unitId, hosts)
    let released = false
    return { dispose: () => {
      if (released) return
      released = true
      if (--binding.leases > 0) return
      hosts.delete(host)
      if (!hosts.size && this.units.get(unitId) === hosts) this.units.delete(unitId)
    } }
  }

  forHost(params: PdfWorkbenchActionParams, host: PdfWorkbenchHost): Readonly<PdfWorkbenchActionParams> {
    const request = actionParams(params)
    this.explicit.set(request, this.units.get(params.unitId)?.get(host))
    return request
  }

  private choose(current: Binding[]): Binding | undefined {
    if (current.length === 1) return current[0]
    const focused = current.filter(binding => binding.host.focused())
    return focused.length === 1 ? focused[0] : undefined
  }

  private resolve(unitId: string, params: object): Binding | undefined {
    const hosts = this.units.get(unitId)
    if (!hosts) return undefined
    if (this.explicit.has(params)) {
      const binding = this.explicit.get(params)
      return binding && hosts.get(binding.host) === binding && binding.host.current() ? binding : undefined
    }
    return this.choose([...hosts.values()].filter(binding => binding.host.current()))
  }

  capture(input: unknown): { unitId: string; assertCurrent(): void } {
    const params = actionParams(input)
    const host = this.resolve(params.unitId, input as object)
    const current = host?.host.capture()
    return { unitId: params.unitId, assertCurrent: () => {
      const next = actionParams(input)
      if (JSON.stringify(params) !== JSON.stringify(next) || host !== this.resolve(params.unitId, input as object)
        || current && !current()) throw new DOMException('PDF workbench context changed.', 'AbortError')
    } }
  }

  run(action: PdfWorkbenchAction, input: unknown): boolean {
    // forHost already deep-normalized and froze this request. Preserve its
    // identity so host-only native input is never attached to public params.
    const params = this.explicit.has(input as object) ? input as Readonly<PdfWorkbenchActionParams> : actionParams(input)
    return this.resolve(params.unitId, input as object)?.host.run(action, params) ?? false
  }

  prepareSequence(unitId: string): (() => boolean) | undefined {
    const bindings = this.units.get(unitId)
    if (!bindings?.size) return () => !this.units.get(unitId)?.size
    const binding = this.resolve(unitId, {})
    if (!binding || binding.host.prepareSequence?.() === false || binding !== this.resolve(unitId, {})) return undefined
    return () => binding === this.resolve(unitId, {})
  }

  prepareOutput(unitId: string): boolean {
    const hosts = this.units.get(unitId)
    const current = hosts ? [...hosts.values()].filter(binding => binding.host.current()) : []
    if (!current.length) return true // Headless export has no editor draft.
    const binding = this.choose(current)
    if (!binding || binding.host.prepareOutput?.() === false) return false
    return binding === this.resolve(unitId, {})
  }

  close(unitId: string): void { this.units.delete(unitId) }
  dispose(): void { this.units.clear() }
}
