import type { Disposable } from '../../api/events.ts'
import type { PdfWorkbenchAction, PdfWorkbenchActionParams } from './pdf-workbench-actions.ts'
import { normalizePdfDestination } from './pdf-destination.ts'

export interface PdfWorkbenchHost {
  current(): boolean
  focused(): boolean
  capture(): () => boolean
  run(action: PdfWorkbenchAction, params: Readonly<PdfWorkbenchActionParams>): boolean
  prepareOutput?(): boolean
}

function actionParams(value: unknown): Readonly<PdfWorkbenchActionParams> {
  if (!value || typeof value !== 'object' || !('unitId' in value) || typeof value.unitId !== 'string' || !value.unitId) {
    throw new TypeError('Invalid PDF workbench unit.')
  }
  const { unitId, pageId, pageIds, index, stampName, zoom, layout, value: setting, at, rows, columns, selectionStart, selectionEnd, destination } = value as PdfWorkbenchActionParams
  if (pageId !== undefined && (typeof pageId !== 'string' || !pageId)
    || pageIds !== undefined && (!Array.isArray(pageIds) || !pageIds.length || pageIds.length > 4000
      || pageIds.some(id => typeof id !== 'string' || !id.trim()) || new Set(pageIds).size !== pageIds.length)
    || index !== undefined && !Number.isSafeInteger(index)
    || stampName !== undefined && typeof stampName !== 'string'
    || setting !== undefined && typeof setting !== 'string' && !Number.isFinite(setting)
    || zoom !== undefined && zoom !== 'fit-page' && zoom !== 'fit-width' && !Number.isFinite(zoom)
    || layout !== undefined && layout !== 'single' && layout !== 'continuous'
    || at !== undefined && (!Array.isArray(at) || at.length !== 2 || !at.every(point => Number.isFinite(point) && point >= 0 && point <= 1))
    || rows !== undefined && (!Number.isSafeInteger(rows) || rows < 1)
    || columns !== undefined && (!Number.isSafeInteger(columns) || columns < 1)
    || selectionStart !== undefined && (!Number.isSafeInteger(selectionStart) || selectionStart < 0)
    || selectionEnd !== undefined && (!Number.isSafeInteger(selectionEnd) || selectionEnd < 0)
    || selectionStart !== undefined && selectionEnd !== undefined && selectionEnd < selectionStart) {
    throw new TypeError('Invalid PDF workbench parameters.')
  }
  return Object.freeze({ unitId, pageId, index, stampName, zoom, layout, value: setting, at: at && Object.freeze([at[0], at[1]] as const), rows, columns, selectionStart, selectionEnd,
    ...(pageIds === undefined ? {} : { pageIds: Object.freeze([...pageIds]) }),
    ...(destination === undefined ? {} : { destination: normalizePdfDestination(destination) }) })
}

/** Routes view operations to a mounted workbench without storing view state in the PDF. */
export class PdfWorkbenchHosts {
  private readonly units = new Map<string, Set<PdfWorkbenchHost>>()
  private readonly explicit = new WeakMap<object, PdfWorkbenchHost>()

  bind(unitId: string, host: PdfWorkbenchHost): Disposable {
    const hosts = this.units.get(unitId) ?? new Set()
    hosts.add(host)
    this.units.set(unitId, hosts)
    return { dispose: () => {
      hosts.delete(host)
      if (!hosts.size && this.units.get(unitId) === hosts) this.units.delete(unitId)
    } }
  }

  forHost(params: PdfWorkbenchActionParams, host: PdfWorkbenchHost): Readonly<PdfWorkbenchActionParams> {
    const request = actionParams(params)
    this.explicit.set(request, host)
    return request
  }

  private resolve(unitId: string, params: object): PdfWorkbenchHost | undefined {
    const hosts = this.units.get(unitId)
    if (!hosts) return undefined
    const explicit = this.explicit.get(params)
    if (explicit) return hosts.has(explicit) && explicit.current() ? explicit : undefined
    const current = [...hosts].filter(host => host.current())
    return current.find(host => host.focused()) ?? (current.length === 1 ? current[0] : undefined)
  }

  capture(input: unknown): { unitId: string; assertCurrent(): void } {
    const params = actionParams(input)
    const host = this.resolve(params.unitId, input as object)
    const current = host?.capture()
    return { unitId: params.unitId, assertCurrent: () => {
      const next = actionParams(input)
      if (JSON.stringify(params) !== JSON.stringify(next) || host !== this.resolve(params.unitId, input as object)
        || current && !current()) throw new DOMException('PDF workbench context changed.', 'AbortError')
    } }
  }

  run(action: PdfWorkbenchAction, input: unknown): boolean {
    const params = actionParams(input)
    return this.resolve(params.unitId, input as object)?.run(action, params) ?? false
  }

  prepareOutput(unitId: string): boolean {
    return this.resolve(unitId, {})?.prepareOutput?.() ?? true
  }

  close(unitId: string): void { this.units.delete(unitId) }
  dispose(): void { this.units.clear() }
}
