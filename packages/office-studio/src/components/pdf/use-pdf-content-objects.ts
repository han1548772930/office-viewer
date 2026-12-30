import { PDF_SELECT_OBJECT_TOOL, PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { pdfObjectInteractive } from '../../features/pdf/pdf-content-object-model.ts'
import { computed, nextTick, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { insertPdfDivider } from '../../api/pdf-divider.ts'
import { PDF_DIVIDER_DEFAULT_WIDTH } from '../../features/pdf/pdf-divider-properties.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfStructuredKind } from '../../features/pdf/pdf-structured-content.ts'
import { withPdfTextInsertionDefaults } from '../../features/pdf/pdf-content-text-defaults.ts'
import { pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { movedObjectBounds, type PdfObjectBounds, type PdfObjectTool } from './pdf-content-interaction.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

interface Context { pdf: FPdf; studio: OfficeStudio; userId: string; pageId: string; revision: number }

export function usePdfContentObjects(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  revision: Ref<number>
  page: () => PdfPage | undefined
  editable: Ref<boolean>
  mode: Ref<PdfObjectTool | null>
  visible: () => boolean
  focus: () => void
  report: (reason: unknown) => void
  queue: PdfRasterQueue
  stopOtherTools: () => void
}) {
  const mode = options.mode
  const selectedId = ref('')
  const groupIds = shallowRef<readonly string[]>([])
  const selectedCellId = ref('')
  const panelOpen = ref(false)
  const focusText = ref(0)
  const imageRequest = shallowRef<{ owner: Context; target?: string }>()
  const imageBusy = ref(false)
  const imageError = ref('')
  let stagedImage: { owner: Context; file: File } | undefined
  let imageTask: AbortController | undefined
  let restoreImageFocus: Context | undefined
  const objects = computed(() => {
    void options.revision.value
    const page = options.page(), pdf = options.pdf()
    if (!options.visible() || !page || !pdf.can('view')) return []
    try { return pdf.getContentObjects(page.id) } catch { return [] }
  })
  const selected = computed(() => objects.value.find(object => object.id === selectedId.value && pdfObjectInteractive(object)))
  const selection = computed(() => {
    if (!groupIds.value.length) return selected.value ? [selected.value] : []
    const ids = new Set(groupIds.value)
    const group = objects.value.filter(object => ids.has(object.id) && pdfObjectInteractive(object))
    return group.length === ids.size ? group : []
  })
  const selectionKey = computed(() => JSON.stringify(selection.value.map(item => item.id)))
  const selectedCell = computed<PdfTableCellPosition | undefined>(() => {
    const table = selected.value?.body
    if (table?.kind !== PdfObjectKind.TABLE) return
    const index = Math.max(0, table.cells.findIndex(cell => cell.id === selectedCellId.value))
    const range = pdfTableRangeAtCell(table, { row: Math.floor(index / table.columnCount), column: index % table.columnCount })
    return { row: range.top, column: range.left }
  })

  function capture(): Context | undefined {
    const page = options.page(), studio = options.studio()
    if (page) return { pdf: options.pdf(), studio, userId: studio.currentUserId, pageId: page.id, revision: options.revision.value }
  }

  function sameView(owner: Context): boolean {
    return options.visible() && !owner.studio.isDisposed && owner.pdf === options.pdf() && owner.studio === options.studio()
      && owner.userId === owner.studio.currentUserId && owner.pageId === options.page()?.id && owner.pdf.can('view')
  }

  function owns(owner: Context, revision = owner.revision): boolean {
    return sameView(owner) && options.editable.value && owner.pdf.can('edit') && revision === options.revision.value
      && owner.pdf.getRevision() === revision
  }

  function restoreSoon(): void {
    const owner = capture()
    void nextTick(() => { if (owner && sameView(owner) && owner.revision === options.revision.value) options.focus() })
  }

  function cancelImage(): void {
    const previous = imageTask
    imageTask = undefined
    imageBusy.value = false
    imageRequest.value = undefined
    imageError.value = ''
    stagedImage = undefined
    previous?.abort()
    if (mode.value === PdfObjectKind.IMAGE) mode.value = null
  }

  function clearSelection(): void { groupIds.value = []; selectedId.value = ''; selectedCellId.value = ''; panelOpen.value = false }

  function stop(): void { cancelImage(); mode.value = null; clearSelection() }

  function activate(tool: PdfObjectTool): boolean {
    const owner = capture()
    if (!owner || !owns(owner)) return false
    if (mode.value === tool) {
      // Selection is a mode choice, not an insertion-tool toggle.
      if (tool !== PDF_SELECT_OBJECT_TOOL) stop()
      restoreSoon()
      return true
    }
    if (tool !== PDF_SELECT_OBJECT_TOOL && owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addContentObject, owner.pdf.getId()).length) return false
    cancelImage()
    options.stopOtherTools()
    mode.value = tool
    clearSelection()
    options.focus()
    return true
  }

  function selectCell(cell: PdfTableCellPosition): void {
    const table = selected.value?.body
    if (table?.kind !== PdfObjectKind.TABLE || cell.row < 0 || cell.row >= table.rowCount || cell.column < 0 || cell.column >= table.columnCount) return
    const range = pdfTableRangeAtCell(table, cell)
    selectedCellId.value = table.cells[range.top * table.columnCount + range.left]?.id ?? ''
  }

  // Selection is a canvas operation. Opening the inspector is an explicit
  // command (or a property menu item), so a normal click never steals space
  // from the page with the right side panel.
  function select(id: string, openPanel = false, cell?: PdfTableCellPosition): boolean {
    const owner = capture()
    if (!owner || !owns(owner)) return false
    if (id && !objects.value.some(object => object.id === id && pdfObjectInteractive(object))) return false
    mode.value = PDF_SELECT_OBJECT_TOOL
    if (id) {
      groupIds.value = []
      if (id !== selectedId.value) selectedCellId.value = ''
      selectedId.value = id
      if (cell) selectCell(cell)
      if (openPanel) panelOpen.value = true
    } else clearSelection()
    options.focus()
    return true
  }

  function selectGroup(ids: readonly string[]): boolean {
    const wanted = new Set(ids)
    if (wanted.size <= 1) return select(ids[0] ?? '')
    const owner = capture()
    if (!owner || !owns(owner)) return false
    const next = objects.value.filter(object => wanted.has(object.id) && pdfObjectInteractive(object))
    if (next.length !== wanted.size) return false
    clearSelection()
    mode.value = PDF_SELECT_OBJECT_TOOL
    groupIds.value = next.map(object => object.id)
    options.focus()
    return true
  }

  function create(input: PdfContentObjectInput, revision: number): string | undefined {
    const owner = capture()
    if (!owner || !owns(owner, revision) || mode.value !== input.kind) return
    if (input.kind === PdfObjectKind.IMAGE) {
      const staged = stagedImage
      if (staged && owns(staged.owner) && !imageTask) void processImage(staged.owner, staged.file, { bounds: input.bounds })
      return
    }
    try {
      const id = owner.pdf.addContentObject(owner.pageId, withPdfTextInsertionDefaults(input, options.page()))
      if (!id || !sameView(owner)) return
      if (!select(id, false) || !sameView(owner) || selected.value?.id !== id) return
      if (input.kind === PdfObjectKind.TEXT || pdfStructuredKind(input.kind)) focusText.value++
      else restoreSoon()
      return id
    } catch (reason) { options.report(reason) }
  }

  function insertDivider(): boolean {
    const owner = capture()
    const geometry = options.page()
    if (!owner || !geometry || !owns(owner)
      || owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addContentObject, owner.pdf.getId()).length) return false
    const page = owner.pdf.getPageById(owner.pageId)
    if (!page) return false
    try {
      const divider = insertPdfDivider(page, { strokeWidth: PDF_DIVIDER_DEFAULT_WIDTH })
      if (!sameView(owner)) return true
      cancelImage()
      options.stopOtherTools()
      select(divider.getId(), false)
      return true
    } catch (reason) { options.report(reason); return false }
  }

  function chooseImage(replace = false): boolean {
    const owner = capture(), target = replace ? selected.value : undefined
    if (!owner || !owns(owner) || imageBusy.value || imageRequest.value || replace && target?.kind !== PdfObjectKind.IMAGE) return false
    const command = replace ? PDF_COMMANDS.replaceImage : PDF_COMMANDS.addImage
    if (owner.studio.getCommandDisabledReasons(command, owner.pdf.getId()).length) return false
    if (!replace) { options.stopOtherTools(); stop() }
    restoreImageFocus = owner
    imageRequest.value = { owner, target: target?.id }
    return true
  }

  function confirmImage(file: File, placement: 'center' | 'manual' = 'center'): void {
    const request = imageRequest.value
    if (!request || imageTask || !owns(request.owner)) return
    if (request.target) { void processImage(request.owner, file, { id: request.target }); return }
    if (placement === 'center') { void processImage(request.owner, file, {}); return }
    if (placement !== 'manual') return
    stagedImage = { owner: request.owner, file }
    mode.value = 'image'
    imageRequest.value = undefined
  }

  async function processImage(owner: Context, file: File, target: { id: string } | { bounds?: PdfObjectBounds }): Promise<void> {
    const task = new AbortController()
    const { signal } = task
    imageTask = task
    imageBusy.value = true
    imageError.value = ''
    try {
      const result = await options.queue.run<string | boolean | null>(() => {
        if (!owns(owner)) throw new DOMException('PDF 页面状态已变化。', 'AbortError')
        return 'id' in target ? owner.pdf.replaceImage(owner.pageId, target.id, file, { signal }) : owner.pdf.addImage(owner.pageId, file, target.bounds, { signal })
      }, signal, false)
      if (imageTask !== task || !sameView(owner) || !options.editable.value) return
      if ('id' in target ? result !== true : typeof result !== 'string' || !result) throw new Error('图片命令未提交。')
      if ('id' in target) {
        restoreImageFocus = capture()
        imageRequest.value = undefined
      } else if (typeof result === 'string') {
        stagedImage = undefined
        restoreImageFocus = capture()
        imageRequest.value = undefined
        select(result, false)
        restoreSoon()
      }
    } catch (reason) {
      if (imageTask !== task || signal.aborted || !sameView(owner)) return
      if (imageRequest.value?.owner === owner) imageError.value = reason instanceof Error ? reason.message : '无法处理 PDF 图片。'
      else if (!(reason instanceof DOMException && reason.name === 'AbortError')) options.report(reason)
    } finally {
      if (imageTask === task) { imageTask = undefined; imageBusy.value = false }
      if (stagedImage && !owns(stagedImage.owner)) cancelImage()
    }
  }

  function imageDialogClosed(): void {
    const owner = restoreImageFocus
    restoreImageFocus = undefined
    if (!imageRequest.value && owner && owns(owner)) options.focus()
  }

  function patch(id: string, patch: Partial<PdfContentObjectInput>, revision = options.revision.value, focus = false): boolean {
    const owner = capture()
    if (!owner || !owns(owner, revision) || !objects.value.some(object => object.id === id && pdfObjectInteractive(object))) return false
    try {
      const changed = owner.pdf.updateContentObject(owner.pageId, id, patch)
      if (focus && sameView(owner)) restoreSoon()
      return changed
    } catch (reason) { options.report(reason); return false }
  }

  function transform(id: string, bounds: PdfObjectBounds, revision: number, angle?: number): boolean {
    return patch(id, angle === undefined ? { bounds } : { bounds, angle }, revision, true)
  }

  function remove(): boolean {
    if (groupIds.value.length) {
      const owner = capture(), group = groupIds.value
      if (!owner || !owns(owner) || !selection.value.length) return false
      try {
        const changed = owner.pdf.removeContentObjects(owner.pageId, group)
        if (changed && sameView(owner) && groupIds.value === group) { clearSelection(); restoreSoon() }
        return changed
      } catch (reason) { options.report(reason); return false }
    }
    const owner = capture(), object = selected.value
    if (!owner || !object || !owns(owner)) return false
    try {
      const changed = owner.pdf.removeContentObject(owner.pageId, object.id)
      if (changed && sameView(owner) && selectedId.value === object.id) { clearSelection(); restoreSoon() }
      return changed
    } catch (reason) { options.report(reason); return false }
  }

  function layer(direction: 'front' | 'back' | 'forward' | 'backward'): boolean {
    const owner = capture(), object = selected.value
    if (!owner || !object || !owns(owner)) return false
    const slots = owner.pdf.getElementOrder(owner.pageId)
    const from = slots.findIndex(value => value.layer === 'content' && value.id === object.id)
    const index = direction === 'front' ? slots.length - 1 : direction === 'back' ? 0 : direction === 'forward' ? from + 1 : from - 1
    if (from < 0 || index < 0 || index >= slots.length || from === index) return false
    try {
      const changed = owner.pdf.moveElement(owner.pageId, 'content', object.id, index)
      if (changed && sameView(owner) && selectedId.value === object.id) restoreSoon()
      return changed
    } catch (reason) { options.report(reason); return false }
  }

  function nudge(dx: number, dy: number): boolean {
    const page = options.page()
    if (!page) return false
    const [width, height] = page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
    if (groupIds.value.length > 1) {
      const owner = capture(), group = selection.value
      if (!owner || !group.length || !owns(owner)) return false
      const updates = group.flatMap(object => {
        const bounds = movedObjectBounds(object.bounds, dx / width, dy / height, width, height)
        return bounds.some((value, i) => value !== object.bounds[i]) ? [{ id: object.id, patch: { bounds } }] : []
      })
      if (!updates.length) return false
      try {
        const changed = owner.pdf.updateContentObjects(owner.pageId, updates)
        if (changed && sameView(owner)) restoreSoon()
        return changed
      } catch (reason) { options.report(reason); return false }
    }
    const object = selected.value
    if (!object) return false
    const bounds = movedObjectBounds(object.bounds, dx / width, dy / height, width, height)
    return bounds.some((value, i) => value !== object.bounds[i]) && transform(object.id, bounds, options.revision.value)
  }

  // Clear the old document's tools before the workbench selects the new document's default.
  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.editable, options.visible], stop, { flush: 'sync' })
  watch(() => options.page()?.id, () => {
    clearSelection()
    const pending = stagedImage, owner = capture()
    if (pending && owner && !imageTask && owner.pdf === pending.owner.pdf && owner.studio === pending.owner.studio
      && owner.userId === pending.owner.userId && owner.revision === pending.owner.revision && owns(owner)) {
      stagedImage = { ...pending, owner }
    } else cancelImage()
  }, { flush: 'sync' })
  watch(options.revision, () => {
    if ((selectedId.value || groupIds.value.length) && !selection.value.length) clearSelection()
    if (!imageTask && (imageRequest.value && !owns(imageRequest.value.owner) || stagedImage && !owns(stagedImage.owner))) cancelImage()
  })
  watch(mode, value => { if (!value) clearSelection() })
  onScopeDispose(cancelImage)
  return { mode, objects, selected, selection, selectionKey, selectGroup, selectedCell, panelOpen, focusText, activate, select, selectCell, create, insertDivider, patch, transform, remove, layer, nudge, stop,
    imageRequest, imageBusy, imageError, chooseImage, confirmImage, cancelImage, imageDialogClosed }
}
