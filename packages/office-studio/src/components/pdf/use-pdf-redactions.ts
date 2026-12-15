import { computed, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfRectangle, type PdfRedactionSelection } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

type RedactionRegion = PdfRedactionSelection['regions'][number]
export interface PdfRedactionMark { readonly id: number; readonly pageId: string; readonly region: RedactionRegion }
interface MarkRange { readonly pageId: string; readonly regions: readonly PdfRectangle[]; readonly textSelection?: boolean }
interface Owner { pdf: FPdf; studio: OfficeStudio; user: string; revision: number }
const MAX_REGIONS = 4096
const MAX_PAGE_REGIONS = 256

export function usePdfRedactions(options: {
  pdf: () => FPdf; studio: () => OfficeStudio; pages: Ref<readonly PdfPage[]>; pageId: Ref<string>; revision: Ref<number>; enabled: Ref<boolean>; drawing: Ref<boolean>
  queue: PdfRasterQueue; focus: () => void; captureFocus?: () => () => void; stopOtherTools: () => void; report: (reason: unknown) => void
}) {
  const marks = shallowRef<readonly PdfRedactionMark[]>([])
  const drawing = options.drawing, panelOpen = ref(false), confirming = ref(false), busy = ref(false), error = ref('')
  const selected = shallowRef<PdfRedactionMark>()
  let owner: Owner | undefined, restore: { owner: Owner; focus: () => void } | undefined, task: AbortController | undefined
  let markId = 0
  let disposed = false

  const regions = computed(() => marks.value.flatMap(mark => mark.pageId === options.pageId.value ? [mark.region] : []))

  function capture(): Owner {
    const studio = options.studio()
    return { studio, pdf: options.pdf(), user: studio.currentUserId, revision: options.revision.value }
  }

  function available(context: Owner): boolean {
    return !disposed && options.enabled.value && !context.studio.isDisposed && context.studio === options.studio() && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.pdf.can('view') && context.pdf.can('edit')
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.applyRedactions, context.pdf.getId()).length
  }

  function current(context: Owner): boolean {
    return available(context) && context.revision === options.revision.value && context.pdf.getRevision() === context.revision
  }

  function stopDrawing(): void { drawing.value = false }

  function toggleDrawing(): boolean {
    if (disposed || task) return false
    if (drawing.value) { stopDrawing(); return true }
    const context = owner ?? capture()
    const pageId = options.pageId.value
    if (!current(context) || task || !pageId) return false
    options.stopOtherTools()
    if (!current(context) || task || options.pageId.value !== pageId || drawing.value) return false
    owner = context
    drawing.value = true
    options.focus()
    return true
  }

  function add(ranges: readonly MarkRange[]): boolean {
    const context = owner ?? capture()
    if (!current(context) || task) return false
    const byPage = new Map<string, Set<string>>()
    const pageIds = new Set(options.pages.value.map(page => page.id))
    const key = ({ x, y, width, height, textSelection }: RedactionRegion) => `${x}/${y}/${width}/${height}/${textSelection === true}`
    for (const mark of marks.value) {
      let regions = byPage.get(mark.pageId)
      if (!regions) byPage.set(mark.pageId, regions = new Set())
      regions.add(key(mark.region))
    }
    const additions: PdfRedactionMark[] = []
    for (const { pageId, regions, textSelection } of ranges) {
      if (!pageIds.has(pageId)) return false
      let onPage = byPage.get(pageId)
      if (!onPage) byPage.set(pageId, onPage = new Set())
      for (const { x, y, width, height } of regions) {
        const left = Math.max(0, x), top = Math.max(0, y)
        const region: RedactionRegion = { x: left, y: top, width: Math.min(1, x + width) - left, height: Math.min(1, y + height) - top,
          ...(textSelection ? { textSelection: true } : {}) }
        if (![x, y, width, height].every(Number.isFinite) || region.width <= 0 || region.height <= 0) continue
        const id = key(region)
        if (onPage.has(id)) continue
        if (onPage.size >= MAX_PAGE_REGIONS || additions.length + marks.value.length >= MAX_REGIONS) {
          options.report(new RangeError('每页最多标记 256 个区域，整份 PDF 最多标记 4096 个区域。'))
          return false
        }
        onPage.add(id)
        additions.push({ id: ++markId, pageId, region })
      }
    }
    if (!additions.length) return false
    owner = context
    marks.value = [...marks.value, ...additions]
    panelOpen.value = true
    return true
  }

  function clear(): void {
    if (task) return
    marks.value = []
    selected.value = undefined
  }

  function remove(id: number): void {
    if (task) return
    marks.value = marks.value.filter(mark => mark.id !== id)
    if (selected.value?.id === id) selected.value = undefined
  }

  function select(mark: PdfRedactionMark): boolean {
    if (!owner || !current(owner) || task || !marks.value.includes(mark)) return false
    selected.value = mark
    return true
  }

  function openApply(): boolean {
    if (!owner || !current(owner) || !marks.value.length || busy.value || confirming.value) return false
    stopDrawing()
    confirming.value = true
    error.value = ''
    return true
  }

  function closeApply(focus = true): void {
    const pending = task
    restore = focus && confirming.value && owner && available(owner)
      ? { owner: capture(), focus: options.captureFocus?.() ?? options.focus } : undefined
    task = undefined
    busy.value = false
    confirming.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    const request = restore
    restore = undefined
    if (request && !confirming.value && current(request.owner)) request.focus()
  }

  async function apply(removeCoveredAnnotations = false, removeIntersectingObjects = false): Promise<void> {
    const context = owner
    if (!context || !current(context) || !confirming.value || !marks.value.length || task) return
    const byPage = new Map<string, RedactionRegion[]>()
    for (const mark of marks.value) {
      let regions = byPage.get(mark.pageId)
      if (!regions) byPage.set(mark.pageId, regions = [])
      regions.push(mark.region)
    }
    const selections = [...byPage].map(([pageId, regions]) => ({ pageId, regions,
      ...(removeCoveredAnnotations && regions.some(region => !region.textSelection) ? { removeCoveredAnnotations: true } : {}),
      ...(removeIntersectingObjects ? { removeIntersectingObjects: true } : {}),
    }))
    const execution = new AbortController(), { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const changed = await options.queue.run(() => {
        if (!current(context)) throw new DOMException('PDF 脱敏任务已过期。', 'AbortError')
        return context.pdf.applyRedactions(selections, { signal })
      }, signal, false)
      if (task !== execution || !available(context)) return
      if (!changed) { error.value = '脱敏操作未提交。'; return }
      closeApply()
      clear()
      owner = undefined
    } catch (reason) {
      if (task === execution && current(context) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法应用 PDF 脱敏。'
      }
    } finally {
      if (task === execution) { task = undefined; busy.value = false; if (!current(context)) reset() }
    }
  }

  function reset(): void { closeApply(false); stopDrawing(); clear(); panelOpen.value = false; owner = undefined }
  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.enabled, options.revision], () => {
    if (owner && (!available(owner) || !task && !current(owner))) reset()
  })
  onScopeDispose(() => { disposed = true; reset(); restore = undefined })
  return { marks, regions, drawing, panelOpen, selected, confirming, busy, error, toggleDrawing, stopDrawing, add,
    place: (region: PdfRectangle) => { if (drawing.value) add([{ pageId: options.pageId.value, regions: [region] }]) },
    clear, remove, select, openApply, closeApply, closed, apply,
  }
}
