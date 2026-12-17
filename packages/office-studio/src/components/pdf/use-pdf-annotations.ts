import { PdfAnnotationType } from '../../features/pdf/pdf-kinds.ts'
import { pdfReplyPrefix, retainPdfMentions, type PdfAnnotationMention } from '../../features/pdf/pdf-annotation-mentions.ts'
import { computed, nextTick, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfAnnotation, PdfAnnotationBounds, PdfAnnotationInput, PdfAnnotationKind, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { PDF_BUILTIN_STAMPS, PDF_CUSTOM_IMAGE_STAMP, PDF_CUSTOM_TEXT_STAMP, type PdfBuiltinStamp } from '../../features/pdf/pdf-stamps.ts'
import { annotationRgb, isPdfMarker, pdfAnnotationStyle, pdfInkAnnotation, pdfMarkerAnnotation, pdfNoteBounds, type PdfAnnotationStyle } from './pdf-annotation-tools.ts'
import { transformPdfAnnotation } from '../../features/pdf/pdf-annotation-transform.ts'
import { PDF_WORKBENCH_ACTIONS } from '../../features/pdf/pdf-workbench-actions.ts'
import { pdfStampBounds, pdfStampDate } from './pdf-stamp-tools.ts'

interface Context { pdf: FPdf; studio: OfficeStudio; userId: string; page: PdfPage; revision: number }
export interface PdfAnnotationDialogRequest {
  readonly kind: PdfAnnotationKind
  readonly style: PdfAnnotationStyle
  readonly annotation?: PdfAnnotation
  readonly input?: PdfAnnotationInput
}

export function usePdfAnnotations(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  page: () => PdfPage | undefined
  revision: Ref<number>
  editable: Ref<boolean>
  mode: Ref<PdfAnnotationKind | null>
  visible: () => boolean
  rectangles: () => readonly PdfRectangle[]
  clearSelection: () => void
  activateSelect: () => void
  focus: () => void
  captureFocus: () => () => void
  report: (reason: unknown) => void
}) {
  const mode = options.mode
  const lastKind = ref<PdfAnnotationKind>('highlight')
  const lastStamp = ref<PdfBuiltinStamp>('D_Approved')
  const styles = shallowRef<Partial<Record<PdfAnnotationKind, PdfAnnotationStyle>>>({})
  const style = computed(() => styles.value[lastKind.value] ?? pdfAnnotationStyle(lastKind.value))
  const show = ref(true)
  const panelOpen = ref(false)
  const selectedId = ref('')
  const request = shallowRef<{ owner: Context; value: PdfAnnotationDialogRequest }>()
  const imageStamp = shallowRef<{ owner: Context; center: PdfPoint }>()
  const imageStampBusy = ref(false)
  let imageTask: AbortController | undefined
  const error = ref('')
  const dialog = computed(() => request.value?.value)
  let focusOwner: (() => void) | undefined
  let disposed = false

  const annotations = computed(() => {
    void options.revision.value
    const page = options.page(), pdf = options.pdf()
    if (!page || !options.visible() || !pdf.can('view')) return []
    try { return pdf.getAnnotations(page.id) } catch { return [] }
  })
  const selected = computed(() => annotations.value.find(annotation => annotation.id === selectedId.value && annotation.visible !== false && !annotation.locked && !annotation.readOnly))
  const canResolve = computed(() => options.editable.value && options.visible()
    && !options.studio().getCommandDisabledReasons(PDF_COMMANDS.addAnnotation, options.pdf().getId()).length)

  function capture(): Context | undefined {
    const page = options.page(), studio = options.studio()
    if (page) return { pdf: options.pdf(), studio, userId: studio.currentUserId, page, revision: options.revision.value }
  }

  function sameView(owner: Context): boolean {
    return !disposed && options.visible() && !owner.studio.isDisposed && owner.pdf === options.pdf() && owner.studio === options.studio()
      && owner.userId === owner.studio.currentUserId && owner.page.id === options.page()?.id && owner.pdf.can('view')
  }

  function owns(owner: Context): boolean {
    return sameView(owner) && options.editable.value && owner.pdf.can('annotate') && options.page() === owner.page
      && owner.revision === options.revision.value && owner.pdf.getRevision() === owner.revision
  }

  function close(restore = true): void {
    const before = request.value ?? imageStamp.value
    imageStamp.value = undefined
    imageTask?.abort()
    imageTask = undefined
    imageStampBusy.value = false
    request.value = undefined
    error.value = ''
    focusOwner = restore && before && sameView(before.owner) ? options.captureFocus() : undefined
  }

  function closed(): void {
    const owner = focusOwner
    focusOwner = undefined
    if (!request.value && !imageStamp.value) owner?.()
  }

  function restoreSoon(): void {
    const owner = capture(), revision = owner?.pdf.getRevision(), selected = selectedId.value
    const restore = options.captureFocus()
    void nextTick(() => {
      if (owner && !request.value && sameView(owner) && owner.pdf.getRevision() === revision && selectedId.value === selected) restore()
    })
  }

  function select(id: string, openPanel = true): void {
    if (!annotations.value.some(annotation => annotation.id === id && annotation.visible !== false && !annotation.locked && !annotation.readOnly)) return
    selectedId.value = id
    if (openPanel) panelOpen.value = true
    show.value = true
  }

  function create(input: PdfAnnotationInput, selectNew = false): boolean {
    const owner = capture()
    if (!owner || !owns(owner)) return false
    const previousMode = mode.value, previousSelection = selectedId.value, previousRequest = request.value
    try {
      const id = owner.pdf.addAnnotation(owner.page.id, { ...input, author: input.author ?? owner.userId })
      if (!id) return false
      if (sameView(owner) && owner.pdf.getRevision() === owner.revision + 1
        && mode.value === previousMode && selectedId.value === previousSelection && request.value === previousRequest) {
        options.clearSelection()
        if (selectNew) select(id, false)
        restoreSoon()
      }
      return true
    } catch (reason) { options.report(reason); return false }
  }

  function applyMarker(): void {
    const kind = mode.value, page = options.page(), rectangles = options.rectangles()
    if (!page || !isPdfMarker(kind) || !rectangles.length) return
    const input = pdfMarkerAnnotation(kind, rectangles, page.rotation)
    if (!input) { options.report(new Error('选中文字的批注区域超过单次限制。')); return }
    create({ ...input, ...style.value })
  }

  function activate(kind: PdfAnnotationKind): boolean {
    const owner = capture()
    if (!owner || !owns(owner) || owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addAnnotation, owner.pdf.getId()).length) return false
    if (mode.value === kind) { mode.value = null; return true }
    lastKind.value = kind
    mode.value = kind
    selectedId.value = ''
    show.value = true
    if (isPdfMarker(kind)) { options.activateSelect(); applyMarker() }
    else { options.clearSelection(); options.focus() }
    return true
  }

  function finishInk(points: readonly PdfPoint[]): void {
    const page = options.page()
    if (!page || mode.value !== PdfAnnotationType.INK) return
    const input = pdfInkAnnotation(points, style.value, page)
    if (input) create(input)
  }

  function open(owner: Context, value: PdfAnnotationDialogRequest): boolean {
    if (!owns(owner)) return false
    error.value = ''
    focusOwner = undefined
    request.value = { owner, value }
    return true
  }

  function placeNote(point: PdfPoint): void {
    const owner = capture()
    if (!owner || mode.value !== PdfAnnotationType.TEXT) return
    const input: PdfAnnotationInput = { kind: 'text', bounds: pdfNoteBounds(point, owner.page), ...style.value, author: owner.userId }
    mode.value = null
    open(owner, { kind: 'text', style: style.value, input })
  }

  function canPlaceImageStamp(owner: Context) {
    return owns(owner) && [PDF_COMMANDS.addAnnotation, PDF_COMMANDS.addImageStamp, PDF_WORKBENCH_ACTIONS.annotationStamp]
      .every(command => !owner.studio.getCommandDisabledReasons(command, owner.pdf.getId()).length)
  }

  async function submitImageStamp(file: File) {
    const current = imageStamp.value
    if (!current || imageTask || !canPlaceImageStamp(current.owner)) return
    const { owner, center } = current
    const task = new AbortController()
    imageTask = task
    imageStampBusy.value = true
    error.value = ''
    try {
      const id = await owner.pdf.addImageStamp(owner.page.id, file, undefined, { center, signal: task.signal })
      if (imageStamp.value !== current || task.signal.aborted) return
      if (!id) { error.value = '图片图章未提交。'; return }
      if (sameView(owner) && owner.pdf.getRevision() === owner.revision + 1) {
        options.clearSelection()
        select(id, false)
      }
      if (imageStamp.value === current) close()
    } catch (reason) {
      if (imageStamp.value === current && !task.signal.aborted) error.value = reason instanceof Error ? reason.message : '无法添加图片图章。'
    } finally {
      if (imageTask === task) {
        imageTask = undefined
        imageStampBusy.value = false
        if (!owns(owner)) close(false)
      }
    }
  }

  function placeStamp(point: PdfPoint, requested: unknown): boolean {
    const owner = capture()
    if (imageStamp.value) return false
    if (requested === PDF_CUSTOM_IMAGE_STAMP) {
      if (!owner || request.value || !canPlaceImageStamp(owner)) return false
      mode.value = null
      focusOwner = undefined
      error.value = ''
      imageStamp.value = { owner, center: [point[0], point[1]] }
      return true
    }
    if (requested === PDF_CUSTOM_TEXT_STAMP) {
      if (!owner || !owns(owner) || owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addAnnotation, owner.pdf.getId()).length) return false
      if (request.value || owner.studio.getCommandDisabledReasons(PDF_WORKBENCH_ACTIONS.annotationStamp, owner.pdf.getId()).length) return false
      const bounds = pdfStampBounds('SB_Approved', point, owner.page)
      if (!bounds) return false
      mode.value = null
      return open(owner, { kind: 'stamp', style: pdfAnnotationStyle('stamp'),
        input: { kind: 'stamp', stampName: PDF_CUSTOM_TEXT_STAMP, bounds, author: owner.userId } })
    }
    const stamp = PDF_BUILTIN_STAMPS.find(entry => entry.name === (requested ?? lastStamp.value))
    if (!owner || !stamp || !owns(owner) || owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addAnnotation, owner.pdf.getId()).length) return false
    const bounds = pdfStampBounds(stamp.name, point, owner.page), previousMode = mode.value, previousRequest = request.value
    if (!bounds) return false
    const placed = create({ kind: 'stamp', stampName: stamp.name, color: stamp.color, bounds,
      ...(stamp.group === 'dynamic' ? { stampDate: pdfStampDate(new Date()) } : {}),
    }, true)
    if (placed && sameView(owner) && owner.pdf.getRevision() === owner.revision + 1
      && mode.value === previousMode && request.value === previousRequest) {
      mode.value = null; lastStamp.value = stamp.name
    }
    return placed
  }

  function moveStamp(id: string, bounds: PdfAnnotationBounds, revision: number): boolean {
    const owner = capture(), stamp = selected.value
    if (!owner || revision !== owner.revision || !owns(owner) || stamp?.id !== id || stamp.kind !== PdfAnnotationType.STAMP
      || bounds.every((v, i) => v === (stamp.frame?.bounds ?? stamp.bounds)[i])) return false
    try {
      const { width, height, rotation } = owner.page
      const patch = stamp.frame ? transformPdfAnnotation(stamp, { ...stamp.frame, bounds },
        rotation % 180 ? [height, width] : [width, height]) : { bounds }
      const changed = !!patch.bounds && owner.pdf.updateAnnotation(owner.page.id, id, patch)
      if (changed && sameView(owner) && selectedId.value === id) restoreSoon()
      return changed
    } catch (reason) { options.report(reason); return false }
  }

  function settings(): boolean {
    const owner = capture()
    return !!owner && open(owner, { kind: lastKind.value, style: style.value })
  }

  function setInkColor(value: string): boolean {
    const owner = capture(), color = annotationRgb(value)
    if (!color || !owner || !owns(owner) || mode.value !== PdfAnnotationType.INK
      || owner.studio.getCommandDisabledReasons(PDF_COMMANDS.addAnnotation, owner.pdf.getId()).length) return false
    const appearance = { ...(styles.value.ink ?? pdfAnnotationStyle('ink')), color }
    styles.value = { ...styles.value, ink: appearance }
    return sameView(owner) && mode.value === PdfAnnotationType.INK && styles.value.ink === appearance
  }

  function edit(annotation: PdfAnnotation): boolean {
    const owner = capture()
    if (owner && owns(owner) && annotations.value.some(item => item.id === annotation.id && item.visible !== false && !item.locked && !item.readOnly)) {
      mode.value = null
      select(annotation.id)
      return open(owner, { kind: annotation.kind, style: annotation, annotation })
    }
    return false
  }

  function reply(annotation: PdfAnnotation): boolean {
    const owner = capture()
    if (!owner || annotation.kind !== PdfAnnotationType.TEXT || !annotations.value.some(item => item.id === annotation.id && item.visible !== false && !item.locked && !item.readOnly)) return false
    const current = annotations.value.find(item => item.id === annotation.id)
    if (!current || current.kind !== PdfAnnotationType.TEXT || request.value) return false
    mode.value = null
    return open(owner, { kind: 'text', style: pdfAnnotationStyle('text'), input: { kind: 'text', bounds: current.bounds,
      parentId: current.id, author: owner.userId, ...pdfReplyPrefix(current.author) } })
  }

  function resolve(annotation: PdfAnnotation): boolean {
    const owner = capture()
    const current = annotations.value.find(item => item.id === annotation.id && item.visible !== false && !item.locked && !item.readOnly)
    if (!owner || !current || current.parentId || !canResolve.value || !owns(owner)) return false
    return create({ kind: 'text', bounds: current.bounds, parentId: current.id,
      reviewState: current.resolved ? 'none' : 'completed' })
  }

  const submitLocked = computed(() => {
    const before = request.value
    if (!before) return false
    const native = before.value.annotation ? PDF_COMMANDS.updateAnnotation : before.value.input ? PDF_COMMANDS.addAnnotation : undefined
    const { studio, pdf } = before.owner
    if (before.value.input?.parentId && studio.getCommandDisabledReasons(PDF_WORKBENCH_ACTIONS.replyAnnotation, pdf.getId()).length) return true
    if (before.value.annotation && studio.getCommandDisabledReasons(PDF_WORKBENCH_ACTIONS.editAnnotation, pdf.getId()).length) return true
    if (before.value.input?.stampName === PDF_CUSTOM_TEXT_STAMP
      && studio.getCommandDisabledReasons(PDF_WORKBENCH_ACTIONS.annotationStamp, pdf.getId()).length) return true
    return !!native && !!studio.getCommandDisabledReasons(native, pdf.getId()).length
  })

  function submit(appearance: PdfAnnotationStyle, content: string, editedMentions?: readonly PdfAnnotationMention[]): void {
    const before = request.value
    if (!before || !owns(before.owner)) { close(false); return }
    if (submitLocked.value) return
    const { owner, value } = before
    const source = value.annotation ?? value.input
    const mentions = editedMentions ?? retainPdfMentions(source?.content ?? '', content, source?.mentions)
    const stylePatch = source?.stampName === PDF_CUSTOM_IMAGE_STAMP
      ? source.stampImageAssetId ? { opacity: appearance.opacity } : {}
      : appearance
    const patch = { ...stylePatch, content, ...(value.kind === PdfAnnotationType.TEXT && (mentions || source?.mentions) && { mentions }) }
    try {
      if (value.annotation) {
        const changed = owner.pdf.updateAnnotation(owner.page.id, value.annotation.id, patch)
        if (request.value !== before) return
        if (!changed) { error.value = '批注未修改。'; return }
      } else if (value.input) {
        const id = owner.pdf.addAnnotation(owner.page.id, { ...value.input, ...patch })
        if (request.value !== before) return
        if (!id) { error.value = '批注命令未提交。'; return }
        if (sameView(owner)) select(id)
      } else styles.value = { ...styles.value, [value.kind]: appearance }
      if (request.value === before) close()
    } catch (reason) { if (request.value === before) error.value = reason instanceof Error ? reason.message : '无法保存批注。' }
  }

  function remove(annotation: PdfAnnotation): boolean {
    const owner = capture()
    if (!owner || !owns(owner) || !annotations.value.some(item => item.id === annotation.id && item.visible !== false && !item.locked && !item.readOnly)) return false
    try {
      if (!owner.pdf.removeAnnotation(owner.page.id, annotation.id)) return false
      if (sameView(owner) && selectedId.value === annotation.id) selectedId.value = ''
      if (sameView(owner)) restoreSoon()
      return true
    } catch (reason) { options.report(reason); return false }
  }

  const stop = () => { mode.value = null }
  const clearSelection = () => { selectedId.value = '' }
  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.editable, options.visible], () => {
    stop(); selectedId.value = ''; close(false)
  })
  watch(() => options.page()?.id, () => { selectedId.value = ''; close(false) }, { flush: 'sync' })
  watch(() => imageStamp.value && canPlaceImageStamp(imageStamp.value.owner), allowed => {
    if (imageStamp.value && !allowed && (!imageTask || imageStamp.value.owner.pdf.getRevision() === imageStamp.value.owner.revision)) close(false)
  }, { flush: 'sync' })
  watch(options.revision, () => {
    if (imageStamp.value && !imageTask && !owns(imageStamp.value.owner)) close(false)
    if (request.value && !owns(request.value.owner)) close(false)
    if (selectedId.value && !selected.value) selectedId.value = ''
  })
  watch(() => options.pdf(), () => { panelOpen.value = false; show.value = true; styles.value = {}; lastStamp.value = 'D_Approved' })
  onScopeDispose(() => { disposed = true; stop(); selectedId.value = ''; panelOpen.value = false; close(false) })

  return { imageStamp, imageStampBusy, submitImageStamp, mode, lastKind, lastStamp, style, show, panelOpen, annotations, selected, dialog, error, activate, applyMarker, stop, finishInk, placeNote, placeStamp, moveStamp,
    select, clearSelection, edit, remove, reply, resolve, canResolve, settings, setInkColor, submitLocked, submit, close, closed }
}
