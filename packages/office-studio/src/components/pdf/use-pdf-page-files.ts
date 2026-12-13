import { onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { officeConversionFor } from '../../api/office-conversion.ts'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { pdfExportGroups, pdfExportPartName } from '../../features/pdf/pdf-page-selection.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfDownloadFileType, pdfDownloadRequiresCopy } from '../../features/pdf/pdf-download-model.ts'
import type { PdfDownloadSelection } from './PdfDownloadDialog.vue'
import { pdfAppendIndex, type PdfAppendPlacement } from './pdf-page-file-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export type PdfPageFileMode = 'append' | 'extract' | 'split' | 'download'
export interface PdfPageFileRequest {
  readonly mode: PdfPageFileMode
  readonly pages: readonly PdfPage[]
  readonly pageIds?: readonly string[]
  readonly reference: string
  readonly placement?: PdfAppendPlacement
}
interface Owner { pdf: FPdf; studio: OfficeStudio; user: string; revision: number }

export function usePdfPageFiles(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  revision: Ref<number>
  canAssemble: Ref<boolean>
  canExport: Ref<boolean>
  canCopy: Ref<boolean>
  visible: () => boolean
  queue: PdfRasterQueue
  captureFocus: () => () => void
  navigate: (id: string) => void
}) {
  const request = shallowRef<PdfPageFileRequest>()
  const error = ref('')
  const warnings = shallowRef<readonly string[]>([])
  const busy = ref(false)
  const finished = ref(false)
  const exported = ref(0)
  const exportTotal = ref(0)
  const appended = ref(0)
  const readyFile = shallowRef<File>()
  let owner: Owner | undefined
  let focusOwner: (() => void) | undefined
  let active: AbortController | undefined
  let exportGroups: readonly (readonly string[])[] | undefined
  let copyingText = false

  function capture(): Owner {
    const studio = options.studio()
    return { pdf: options.pdf(), studio, user: studio.currentUserId, revision: options.revision.value }
  }

  function sameView(context: Owner): boolean {
    return options.visible() && !context.studio.isDisposed && context.studio === options.studio() && context.pdf === options.pdf()
      && context.user === context.studio.currentUserId && context.pdf.can('view')
  }

  function permitted(context: Owner, mode: PdfPageFileMode): boolean {
    if (!sameView(context)) return false
    return mode === 'append' ? options.canAssemble.value && context.pdf.can('assemble')
      && !context.studio.getCommandDisabledReasons(PDF_COMMANDS.appendPages, context.pdf.getId()).length
      : options.canExport.value && context.pdf.can('export')
      && !context.studio.getCommandDisabledReasons(mode === 'download' ? PDF_COMMANDS.downloadAs : PDF_COMMANDS.export, context.pdf.getId()).length
  }

  function current(context: Owner, mode: PdfPageFileMode): boolean {
    return owner === context && request.value?.mode === mode && permitted(context, mode)
      && context.revision === options.revision.value && context.pdf.getRevision() === context.revision
  }

  function cancel(): void {
    const before = active
    active = undefined
    copyingText = false
    busy.value = false
    before?.abort()
  }

  function close(restore = true): void {
    const context = owner
    focusOwner = restore && context && sameView(context) ? options.captureFocus() : undefined
    cancel()
    request.value = undefined
    owner = undefined
    readyFile.value = undefined
    exportGroups = undefined
  }

  function closed(): void {
    const restoreFocus = focusOwner
    focusOwner = undefined
    if (!request.value) restoreFocus?.()
  }

  function open(mode: PdfPageFileMode, reference: string, placement?: PdfAppendPlacement, pageIds?: readonly string[]): boolean {
    const context = capture()
    if (request.value || !permitted(context, mode) || context.revision !== context.pdf.getRevision()) return false
    const pages = context.pdf.getPages()
    if (!pages.some(page => page.id === reference)) return false
    owner = context
    focusOwner = undefined
    error.value = ''
    warnings.value = []
    finished.value = false
    exportTotal.value = exported.value = appended.value = 0
    request.value = { mode, pages, reference, placement, pageIds }
    return true
  }

  function start(): AbortController {
    const task = new AbortController()
    active = task
    busy.value = true
    error.value = ''
    return task
  }

  function failure(task: AbortController, reason: unknown): void {
    if (active === task && !task.signal.aborted && !(reason instanceof DOMException && reason.name === 'AbortError')) {
      error.value = reason instanceof Error ? reason.message : 'PDF 页面操作失败。'
    }
  }

  function settle(task: AbortController): void {
    if (active === task) { active = undefined; copyingText = false; busy.value = false }
  }

  async function append(files: readonly File[], placement: PdfAppendPlacement): Promise<void> {
    const context = owner, input = request.value
    if (!context || input?.mode !== 'append' || !files.length || active || finished.value || !current(context, 'append')) return
    const task = start()
    const { signal } = task
    try {
      const index = pdfAppendIndex(input.pages, input.reference, placement)
      const result = await options.queue.run(() => {
        if (!current(context, 'append')) throw new DOMException('PDF 页面状态已变化。', 'AbortError')
        return context.pdf.appendPdf(files, { index, signal })
      }, signal, false)
      if (active !== task || owner !== context || !permitted(context, 'append')) return
      owner = capture()
      warnings.value = result.warnings
      appended.value = result.pageIds.length
      finished.value = true
      if (result.pageIds[0]) options.navigate(result.pageIds[0])
    } catch (reason) { failure(task, reason) }
    finally { settle(task) }
  }

  async function prepareExport(groups?: readonly (readonly string[])[]): Promise<void> {
    const context = owner, input = request.value
    if (!context || !input || input.mode !== 'extract' && input.mode !== 'split' || active || finished.value || readyFile.value || !current(context, input.mode)) return
    const mode = input.mode
    if (!exportGroups && groups?.length) {
      try { exportGroups = pdfExportGroups(input.pages, groups) }
      catch (reason) { error.value = reason instanceof Error ? reason.message : '无法拆分所选页面。'; return }
      exportTotal.value = exportGroups.length
    }
    const part = exportGroups?.[exported.value]
    if (!part) return
    const task = start()
    const { signal } = task
    const title = context.pdf.getName().replace(/\.pdf$/i, '') || 'PDF'
    const fileName = mode === 'split' ? pdfExportPartName(context.pdf.getName(), exported.value, exportTotal.value) : `${title}-提取页面.pdf`
    try {
      const file = await options.queue.run(() => {
        if (!current(context, mode)) throw new DOMException('PDF 页面状态已变化。', 'AbortError')
        return context.pdf.exportPdf({ pageIds: part, fileName, signal })
      }, signal, false)
      if (active !== task || !current(context, mode)) return
      readyFile.value = file
      if (mode === 'extract') download()
    } catch (reason) { failure(task, reason) }
    finally { settle(task) }
  }

  function download(): void {
    const context = owner, input = request.value, file = readyFile.value
    if (!context || !input || input.mode === 'append' || !file || !current(context, input.mode)) return
    try {
      officeConversionFor(context.studio).downloadFile(file, file.name, 'pdf')
      if (owner !== context || readyFile.value !== file || !current(context, input.mode)) return
      readyFile.value = undefined
      exported.value++
      finished.value = exported.value === exportTotal.value
      if (!finished.value) void prepareExport()
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '无法下载 PDF。' }
  }

  async function downloadFormat({ format, ...settings }: PdfDownloadSelection): Promise<void> {
    const context = owner
    if (!context || active || !current(context, 'download')) return
    const requiresCopy = pdfDownloadRequiresCopy(format)
    const allowed = () => current(context, 'download') && (!requiresCopy || options.canCopy.value && context.pdf.can('copy'))
    if (!allowed()) return
    const task = start(), { signal } = task
    copyingText = requiresCopy
    try {
      const file = await options.queue.run(() => {
        if (!allowed()) throw new DOMException('PDF 导出任务已取消。', 'AbortError')
        return context.pdf.downloadAs(format, { ...settings, signal })
      }, signal, false)
      if (active !== task || !allowed()) return
      officeConversionFor(context.studio).downloadFile(file, file.name, pdfDownloadFileType(format, settings.pageIds.length).suffix)
      if (active === task && allowed()) close()
    } catch (reason) { failure(task, reason) }
    finally { settle(task) }
  }

  watch([() => request.value && owner && permitted(owner, request.value.mode), options.revision], ([allowed]) => {
    const context = owner, input = request.value
    if (!context || !input) return
    if (!allowed || (options.revision.value !== context.revision && !(input.mode === 'append' && busy.value))) close(false)
  })
  watch(options.canCopy, value => { if (!value && copyingText) cancel() })
  onBeforeUnmount(() => close(false))

  return { request, busy, error, warnings, finished, exported, exportTotal, appended, readyFile, open, close, closed, cancel, append,
    prepareExport, download, downloadFormat }
}
