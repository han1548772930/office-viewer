import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { insertPdfDivider } from '../../api/pdf-divider.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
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
  const selected = computed(() => objects.value.find(object => object.id === selectedId.value))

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
    if (mode.value === 'image') mode.value = null
  }

  function stop(): void { cancelImage(); mode.value = null; selectedId.value = ''; panelOpen.value = false }

  function activate(tool: PdfObjectTool): void {
    const owner = capture()
    if (!owner || !owns(owner)) return
    if (mode.value === tool) { stop(); restoreSoon(); return }
    if (tool !== 'select-object' && owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addContentObject, owner.pdf.getId()).length) return
    cancelImage()
    options.stopOtherTools()
    mode.value = tool
    selectedId.value = ''
    panelOpen.value = false
    options.focus()
  }

  function select(id: string, openPanel = true): boolean {
    const owner = capture()
    if (!owner || !owns(owner)) return false
    if (id && !objects.value.some(object => object.id === id)) return false
    mode.value = 'select-object'
    selectedId.value = id
    if (id && openPanel) panelOpen.value = true
    if (!id) panelOpen.value = false
    options.focus()
    return true
  }

  function create(input: PdfContentObjectInput, revision: number): void {
    const owner = capture()
    if (!owner || !owns(owner, revision) || mode.value !== input.kind) return
    if (input.kind === 'image') {
      const staged = stagedImage
      if (staged && owns(staged.owner) && !imageTask) void processImage(staged.owner, staged.file, { bounds: input.bounds })
      return
    }
    try {
      const id = owner.pdf.addContentObject(owner.pageId, input)
      if (!id || !sameView(owner)) return
      select(id)
      if (input.kind === 'text') focusText.value++
      else restoreSoon()
    } catch (reason) { options.report(reason) }
  }

  function insertDivider(): void {
    const owner = capture()
    const geometry = options.page()
    if (!owner || !geometry || !owns(owner)
      || owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addContentObject, owner.pdf.getId()).length) return
    const page = owner.pdf.getPageById(owner.pageId)
    if (!page) return
    const [width, height] = geometry.rotation % 180 === 0 ? [geometry.width, geometry.height] : [geometry.height, geometry.width]
    const dividerWidth = Math.min(200, width * .8)
    try {
      const divider = insertPdfDivider(page, { left: (width - dividerWidth) / 2, top: height / 2, width: dividerWidth })
      if (!sameView(owner)) return
      cancelImage()
      options.stopOtherTools()
      select(divider.getId())
    } catch (reason) { options.report(reason) }
  }

  function chooseImage(replace = false): void {
    const owner = capture(), target = replace ? selected.value : undefined
    if (!owner || !owns(owner) || imageBusy.value || imageRequest.value || replace && target?.kind !== 'image') return
    const command = replace ? PDF_COMMANDS.replaceImage : PDF_COMMANDS.addImage
    if (owner.studio.getCommandDisabledReasons(command, owner.pdf.getId()).length) return
    if (!replace) { options.stopOtherTools(); stop() }
    restoreImageFocus = owner
    imageRequest.value = { owner, target: target?.id }
  }

  function confirmImage(file: File): void {
    const request = imageRequest.value
    if (!request || imageTask || !owns(request.owner)) return
    if (request.target) { void processImage(request.owner, file, { id: request.target }); return }
    stagedImage = { owner: request.owner, file }
    mode.value = 'image'
    imageRequest.value = undefined
  }

  async function processImage(owner: Context, file: File, target: { id: string } | { bounds: PdfObjectBounds }): Promise<void> {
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
      if (!result) throw new Error('图片命令未提交。')
      if ('id' in target) {
        restoreImageFocus = capture()
        imageRequest.value = undefined
      } else if (typeof result === 'string') {
        stagedImage = undefined
        select(result)
        restoreSoon()
      }
    } catch (reason) {
      if (imageTask !== task || signal.aborted || !sameView(owner)) return
      if ('id' in target) imageError.value = reason instanceof Error ? reason.message : '无法替换 PDF 图片。'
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
    if (!owner || !owns(owner, revision) || !objects.value.some(object => object.id === id)) return false
    try {
      const changed = owner.pdf.updateContentObject(owner.pageId, id, patch)
      if (focus && sameView(owner)) restoreSoon()
      return changed
    } catch (reason) { options.report(reason); return false }
  }

  function transform(id: string, bounds: PdfObjectBounds, revision: number): void { patch(id, { bounds }, revision, true) }

  function remove(): void {
    const owner = capture(), object = selected.value
    if (!owner || !object || !owns(owner)) return
    try {
      if (owner.pdf.removeContentObject(owner.pageId, object.id)) { selectedId.value = ''; panelOpen.value = false; restoreSoon() }
    } catch (reason) { options.report(reason) }
  }

  function layer(direction: 'front' | 'back' | 'forward' | 'backward'): void {
    const owner = capture(), object = selected.value
    if (!owner || !object || !owns(owner)) return
    const from = objects.value.findIndex(value => value.id === object.id)
    const index = direction === 'front' ? objects.value.length - 1 : direction === 'back' ? 0 : direction === 'forward' ? from + 1 : from - 1
    if (index < 0 || index >= objects.value.length || from === index) return
    try { if (owner.pdf.moveContentObject(owner.pageId, object.id, index)) restoreSoon() }
    catch (reason) { options.report(reason) }
  }

  function nudge(dx: number, dy: number): void {
    const object = selected.value, page = options.page()
    if (!object || !page) return
    const [width, height] = page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
    transform(object.id, movedObjectBounds(object.bounds, dx / width, dy / height, width, height), options.revision.value)
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, () => options.page()?.id, options.editable, options.visible], stop)
  watch(options.revision, () => {
    if (selectedId.value && !selected.value) { selectedId.value = ''; panelOpen.value = false }
    if (!imageTask && (imageRequest.value && !owns(imageRequest.value.owner) || stagedImage && !owns(stagedImage.owner))) cancelImage()
  })
  watch(mode, value => { if (!value) { selectedId.value = ''; panelOpen.value = false } })
  onBeforeUnmount(cancelImage)
  return { mode, objects, selected, panelOpen, focusText, activate, select, create, insertDivider, patch, transform, remove, layer, nudge, stop,
    imageRequest, imageBusy, imageError, chooseImage, confirmImage, cancelImage, imageDialogClosed }
}
