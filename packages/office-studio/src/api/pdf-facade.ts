import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { changePdfPages } from '../features/pdf/pdf-page-plan.ts'
import type { PdfPage, PdfPageChange } from '../features/pdf/pdf-page-plan.ts'
import { runNativePdf } from '../features/pdf/pdf-native-client.ts'
import type { NativePdfTaskOptions } from '../features/pdf/pdf-native-client.ts'

export const PDF_COMMANDS = Object.freeze({
  changePages: 'pdf.command.change-pages',
  undo: 'pdf.command.undo',
  redo: 'pdf.command.redo',
  export: 'pdf.operation.export',
} as const)

export type PdfCapability = 'view' | 'edit' | 'export'
export type PdfPermissionProvider = (context: Readonly<{ unitId: string; userId: string; action: PdfCapability }>) => boolean
export interface PdfUnitOptions { id?: string; name?: string; makeCurrent?: boolean }
export interface PdfCreateOptions extends PdfUnitOptions { width?: number; height?: number }
export interface PdfOpenOptions extends PdfUnitOptions, NativePdfTaskOptions {}
export interface PdfExportOptions extends NativePdfTaskOptions { pageIds?: readonly string[]; fileName?: string }

export interface PdfSnapshot {
  readonly version: 1
  readonly id: string
  readonly name: string
  readonly source: Blob | null
  readonly pages: readonly PdfPage[]
  readonly paperSize?: Readonly<Pick<PdfPage, 'width' | 'height'>>
}

interface PdfUnit {
  id: string
  name: string
  source: Blob | null
  pages: readonly PdfPage[]
  paperSize: Readonly<Pick<PdfPage, 'width' | 'height'>>
  revision: number
  before: Array<readonly PdfPage[]>
  after: Array<readonly PdfPage[]>
  tasks: Set<AbortController>
  permissions: Set<PdfPermissionProvider>
}

const MAX_HISTORY = 100
const DEFAULT_WIDTH = 595.28
const DEFAULT_HEIGHT = 841.89
const registries = new WeakMap<OfficeStudio, PdfUnits>()
let nextUnit = 0

function idValue(value: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 1024) throw new TypeError('Invalid PDF unit ID.')
  return value
}

function nameValue(value: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) throw new TypeError('Invalid PDF name.')
  return value
}

function adoptPages(pages: readonly PdfPage[]): readonly PdfPage[] {
  return Object.freeze(pages.map(page => Object.isFrozen(page) ? page : Object.freeze({ ...page })))
}

function pagePlan(pages: readonly PdfPage[]) {
  return pages.map(({ sourceIndex, width, height, rotation }) => ({ sourceIndex, width, height, rotation }))
}

function cancelPdfTask(): DOMException { return new DOMException('PDF unit or revision changed.', 'AbortError') }

export class FPdf {
  constructor(private readonly owner: PdfUnits, private readonly unit: PdfUnit) {}

  getId(): string { return this.unit.id }
  getName(): string { this.owner.assert(this.unit, 'view'); return this.unit.name }
  getPages(): readonly PdfPage[] { this.owner.assert(this.unit, 'view'); return this.unit.pages }
  getRevision(): number { this.owner.assert(this.unit, 'view'); return this.unit.revision }

  can(action: PdfCapability): boolean {
    try { this.owner.assert(this.unit, action); return true }
    catch { return false }
  }

  changePages(change: PdfPageChange): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.changePages, { unitId: this.unit.id, change })
  }

  undo(): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.undo, { unitId: this.unit.id })
  }

  redo(): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.redo, { unitId: this.unit.id })
  }

  save(): PdfSnapshot {
    this.owner.assert(this.unit, 'export')
    const { id, name, source, pages, paperSize } = this.unit
    return { version: 1, id, name, source, pages, paperSize }
  }

  async exportPdf(options: PdfExportOptions = {}): Promise<File> {
    return this.owner.exportThroughCommand(this.unit, options)
  }
}

export class PdfUnits {
  private readonly units = new Map<string, PdfUnit>()
  private readonly opening = new Map<string, AbortController>()
  private readonly exportTargets = new WeakMap<object, { unit: PdfUnit; revision: number; userId: string }>()
  private readonly subscriptions: Disposable[]
  private active?: string

  constructor(readonly commands: OfficeStudio) {
    this.subscriptions = [
      commands.registerCommand(PDF_COMMANDS.changePages, ({ unitId, change }: { unitId: string; change: PdfPageChange }) => this.change(unitId, change)),
      commands.registerCommand(PDF_COMMANDS.undo, ({ unitId }: { unitId: string }) => this.travel(unitId, 'undo')),
      commands.registerCommand(PDF_COMMANDS.redo, ({ unitId }: { unitId: string }) => this.travel(unitId, 'redo')),
      commands.registerCommand(PDF_COMMANDS.export, ({ unitId, options }: { unitId: string; options?: PdfExportOptions }) =>
        this.exportUnit(this.requireUnit(unitId), options ?? {}), { asynchronous: true }),
    ]
  }

  get(id?: string): FPdf | null {
    const unit = this.units.get(id ?? this.active ?? '')
    if (!unit) return null
    this.assert(unit, 'view')
    return new FPdf(this, unit)
  }

  create(options: PdfCreateOptions = {}): FPdf {
    const id = this.availableId(options.id)
    const geometry = { width: options.width ?? DEFAULT_WIDTH, height: options.height ?? DEFAULT_HEIGHT, rotation: 0 as const }
    this.validateBlank(geometry)
    return this.adopt(id, nameValue(options.name ?? 'PDF'), null, [{ ...geometry, id: 'page-1', sourceIndex: null }], options.makeCurrent)
  }

  async open(file: File, options: PdfOpenOptions = {}): Promise<FPdf> {
    if (!(file instanceof Blob) || typeof file.name !== 'string') throw new TypeError('Expected a PDF file.')
    const id = this.availableId(options.id)
    const name = nameValue(options.name ?? file.name)
    const pages = await this.inspect(id, file, options)
    return this.adopt(id, name, file, pages, options.makeCurrent)
  }

  async restore(snapshot: PdfSnapshot, options: PdfOpenOptions = {}): Promise<FPdf> {
    if (snapshot.version !== 1 || !Array.isArray(snapshot.pages) || snapshot.pages.length < 1 || snapshot.pages.length > 4000
      || (snapshot.source !== null && !(snapshot.source instanceof Blob))) throw new TypeError('Invalid PDF snapshot.')
    const id = this.availableId(options.id ?? snapshot.id)
    const name = nameValue(options.name ?? snapshot.name)
    const pages: PdfPage[] = snapshot.pages.map(({ id, sourceIndex, width, height, rotation }) => ({
      id: idValue(id), sourceIndex, width, height, rotation,
    }))
    // The no-op move checks the durable page-plan schema before any source I/O.
    changePdfPages(pages, { type: 'move', pageId: pages[0]!.id, index: 0 })
    const source = snapshot.source
    const original = source ? await this.inspect(id, source, options) : []
    const retained = new Set<number>()
    for (const page of pages) {
      if (page.sourceIndex === null) { this.validateBlank(page); continue }
      const match = original[page.sourceIndex]
      if (!match || match.width !== page.width || match.height !== page.height || retained.has(page.sourceIndex)) {
        throw new TypeError('The PDF snapshot page does not match its source.')
      }
      retained.add(page.sourceIndex)
    }
    return this.adopt(id, name, source, pages, options.makeCurrent, original[0] ?? snapshot.paperSize)
  }

  setActive(id: string): void {
    this.assert(this.requireUnit(id), 'view')
    this.active = id
  }

  hasId(id: string): boolean { return this.units.has(id) || this.opening.has(id) }

  async exportThroughCommand(unit: PdfUnit, options: PdfExportOptions): Promise<File> {
    this.assert(unit, 'export')
    const params = { unitId: unit.id, options }
    const revision = unit.revision, userId = this.commands.currentUserId
    this.exportTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, File | false>(PDF_COMMANDS.export, params)
      if (result === false) throw new DOMException('PDF export cancelled.', 'AbortError')
      this.assert(unit, 'export')
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return result
    } finally { this.exportTargets.delete(params) }
  }

  capture(commandId: string, params: unknown): { unitId: string; assertCurrent(): void } {
    if (!params || typeof params !== 'object' || !('unitId' in params) || typeof params.unitId !== 'string') {
      throw new TypeError('Invalid PDF command unit.')
    }
    const unitId = params.unitId
    const target = this.exportTargets.get(params)
    const userId = this.commands.currentUserId
    if (target && (this.units.get(unitId) !== target.unit || target.unit.revision !== target.revision || target.userId !== userId)) {
      throw cancelPdfTask()
    }
    const unit = this.requireUnit(unitId), revision = unit.revision
    const action = commandId === PDF_COMMANDS.export ? 'export' : 'edit'
    this.assert(unit, action)
    return { unitId, assertCurrent: () => {
      this.assert(unit, action)
      if (params.unitId !== unitId || this.commands.currentUserId !== userId || unit.revision !== revision) throw cancelPdfTask()
    } }
  }

  close(id: string): boolean {
    const opening = this.opening.get(id)
    opening?.abort(cancelPdfTask())
    if (opening) this.opening.delete(id)
    const unit = this.units.get(id)
    if (!unit) return !!opening
    this.units.delete(id)
    this.cancelTasks(unit)
    if (this.active === id) this.active = Array.from(this.units.keys()).at(-1)
    return true
  }

  providePermission(id: string, provider: PdfPermissionProvider): Disposable {
    const unit = this.requireUnit(id)
    if (typeof provider !== 'function') throw new TypeError('Invalid PDF permission provider.')
    const entry: PdfPermissionProvider = context => provider(context)
    unit.permissions.add(entry)
    this.cancelTasks(unit)
    return { dispose: () => { if (unit.permissions.delete(entry)) this.cancelTasks(unit) } }
  }

  assert(unit: PdfUnit, action: PdfCapability): void {
    const studio = this.commands
    if (studio.isDisposed || this.units.get(unit.id) !== unit) throw cancelPdfTask()
    const userId = studio.currentUserId
    const revision = unit.revision
    const providers = [...unit.permissions]
    studio.assertContentReadAllowed(unit.id)
    if (action === 'export') studio.assertRegisteredOutputPermission(unit.id, 'export')
    const view = { unitId: unit.id, userId, action: 'view' } as const
    const target = { unitId: unit.id, userId, action } as const
    if (providers.some(provider => provider(view) !== true || (action !== 'view' && provider(target) !== true))) {
      throw new Error('PDF permission denied.')
    }
    if (studio.isDisposed || this.units.get(unit.id) !== unit || studio.currentUserId !== userId || unit.revision !== revision
      || providers.length !== unit.permissions.size || providers.some(provider => !unit.permissions.has(provider))) {
      throw cancelPdfTask()
    }
  }

  dispose(): void {
    for (const id of Array.from(this.opening.keys())) this.close(id)
    for (const id of Array.from(this.units.keys())) this.close(id)
    for (const registration of this.subscriptions) registration.dispose()
  }

  private requireUnit(id: string): PdfUnit {
    const unit = this.units.get(id)
    if (!unit) throw new Error('PDF unit not found.')
    return unit
  }

  private availableId(value?: string): string {
    if (this.commands.isDisposed) throw cancelPdfTask()
    const id = idValue(value ?? `pdf-${Date.now()}-${++nextUnit}`)
    if (this.units.has(id) || this.opening.has(id) || this.commands.getWorkbookModel(id) || this.commands.getDocumentModel(id)) {
      throw new Error('Office unit ID already in use.')
    }
    return id
  }

  private validateBlank({ width, height }: Pick<PdfPage, 'width' | 'height'>): void {
    if (![width, height].every(value => Number.isFinite(value) && value > 0)) {
      throw new RangeError('Invalid PDF paper size.')
    }
  }

  private adopt(id: string, name: string, source: Blob | null, pages: readonly PdfPage[], makeCurrent = true,
    paperSize: Readonly<Pick<PdfPage, 'width' | 'height'>> = pages[0]!,
  ): FPdf {
    this.availableId(id)
    this.validateBlank(paperSize)
    const unit: PdfUnit = { id, name, source, pages: adoptPages(pages), revision: 0, before: [], after: [], tasks: new Set(), permissions: new Set(),
      paperSize: Object.freeze({ width: paperSize.width, height: paperSize.height }) }
    this.units.set(id, unit)
    if (makeCurrent) this.active = id
    return new FPdf(this, unit)
  }

  private async inspect(unitId: string, source: Blob, options: PdfOpenOptions): Promise<PdfPage[]> {
    const controller = new AbortController()
    const userId = this.commands.currentUserId
    this.opening.set(unitId, controller)
    try {
      this.commands.assertContentReadAllowed(unitId)
      const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
      const pages = await runNativePdf(() => this.commands.createAuxiliaryWorker('pdfNative', unitId), unitId, 0,
        { type: 'inspect', source }, { ...options, signal })
      signal.throwIfAborted()
      this.commands.assertContentReadAllowed(unitId)
      if (this.commands.currentUserId !== userId || this.opening.get(unitId) !== controller) throw cancelPdfTask()
      return pages.map((page, index) => ({ ...page, id: `page-${index + 1}`, sourceIndex: index }))
    } finally {
      if (this.opening.get(unitId) === controller) this.opening.delete(unitId)
    }
  }

  private change(id: string, change: PdfPageChange): boolean {
    const unit = this.requireUnit(id)
    this.assert(unit, 'edit')
    const revision = unit.revision
    const sourcePages = unit.pages
    // PdfEditor::AddPage uses the first source page's unrotated crop dimensions in WASM.
    const requested = change.type === 'insert'
      ? { ...change, width: change.width ?? unit.paperSize.width, height: change.height ?? unit.paperSize.height }
      : change
    const next = changePdfPages(sourcePages, requested)
    if (next === unit.pages) return false
    if (change.type === 'insert') this.validateBlank(next[change.index]!)
    this.assert(unit, 'edit')
    if (unit.revision !== revision || unit.pages !== sourcePages) throw cancelPdfTask()
    unit.before.push(unit.pages)
    if (unit.before.length > MAX_HISTORY) unit.before.shift()
    unit.after.length = 0
    this.publish(unit, adoptPages(next))
    return true
  }

  private travel(id: string, direction: 'undo' | 'redo'): boolean {
    const unit = this.requireUnit(id)
    this.assert(unit, 'edit')
    const [from, to] = direction === 'undo' ? [unit.before, unit.after] : [unit.after, unit.before]
    const next = from.pop()
    if (!next) return false
    to.push(unit.pages)
    this.publish(unit, next)
    return true
  }

  private cancelTasks(unit: PdfUnit): void {
    const tasks = [...unit.tasks]
    unit.tasks.clear()
    for (const task of tasks) task.abort(cancelPdfTask())
  }

  private publish(unit: PdfUnit, pages: readonly PdfPage[]): void {
    unit.pages = pages
    unit.revision++
    this.cancelTasks(unit)
  }

  private async exportUnit(unit: PdfUnit, options: PdfExportOptions): Promise<File> {
    this.assert(unit, 'export')
    const revision = unit.revision, userId = this.commands.currentUserId
    let pages = unit.pages
    if (options.pageIds) {
      if (!Array.isArray(options.pageIds) || !options.pageIds.length || options.pageIds.length > unit.pages.length
        || new Set(options.pageIds).size !== options.pageIds.length) throw new TypeError('Invalid PDF export page selection.')
      const byId = new Map(unit.pages.map(page => [page.id, page]))
      pages = options.pageIds.map(id => {
        const page = byId.get(id)
        if (!page) throw new RangeError('PDF export page not found.')
        return page
      })
    }
    const requestedName = nameValue(options.fileName ?? unit.name).replace(/[\\/:*?"<>|]/g, '_')
    const fileName = /\.pdf$/i.test(requestedName) ? requestedName : `${requestedName}.pdf`
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const bytes = await runNativePdf(() => this.commands.createAuxiliaryWorker('pdfNative', unit.id), unit.id, revision,
        { type: 'write', source: unit.source, plan: pagePlan(pages) }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'export')
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return new File([bytes], fileName, { type: 'application/pdf' })
    } finally { unit.tasks.delete(controller) }
  }
}

export function pdfUnitsFor(studio: OfficeStudio): PdfUnits {
  const owner = studio.authority
  if (owner.isDisposed) throw cancelPdfTask()
  const existing = registries.get(owner)
  if (existing) return existing
  const units = new PdfUnits(owner)
  registries.set(owner, units)
  return units
}

export function disposePdfUnitsFor(studio: OfficeStudio): void {
  const owner = studio.authority
  registries.get(owner)?.dispose()
  registries.delete(owner)
}

export function hasPdfUnitId(studio: OfficeStudio, id: string): boolean {
  return registries.get(studio.authority)?.hasId(id) ?? false
}

export function capturePdfCommandTarget(studio: OfficeStudio, id: string, params: unknown) {
  if (Object.values(PDF_COMMANDS).some(command => command === id)) return registries.get(studio.authority)?.capture(id, params)
}
