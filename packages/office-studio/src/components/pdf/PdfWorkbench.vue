<script setup lang="ts">
import { PDF_SELECT_OBJECT_TOOL, PdfAnnotationType, PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { pdfObjectInteractive } from '../../features/pdf/pdf-content-object-model.ts'
import { computed, inject, nextTick, onBeforeUnmount, provide, ref, shallowRef, useId, watch } from 'vue'
import { Alert, Button, ConfigProvider, Spin, Splitter, SplitterPanel, Tooltip, theme } from 'antdv-next'
import { ArrowLeftRight, ArrowUpDown } from 'lucide-vue-next'
import { ListOrdered, Subscript, Superscript } from 'lucide-vue-next'
import { AlignCenter, Bold, Italic, ArrowDown, ArrowDownToLine, ArrowUp, ArrowUpToLine, BookmarkPlus, Brush, ChevronDown, ChevronLeft, ChevronRight, Circle, CircleDot, ClipboardPaste, Copy, Crop, Download, Eraser, Eye, FileMinus, FileOutput, Files, FileText, FileUp, Highlighter, ImagePlus, ImageUp, Info, Keyboard, Link2, List, ListChecks, ListTree, LockKeyhole, Maximize2, MessageSquare, Minus, Palette, PanelLeft, Pencil, Plus, Printer, Redo2, RemoveFormatting, ReplaceAll, RotateCcw, RotateCw, Save, ScanText, Scissors, Search, ShieldOff, Signature, Square, SquareCheck, SquarePen, Stamp, StickyNote, Strikethrough, Table2, Trash2, Type, Underline, Undo2, Waves } from 'lucide-vue-next'
import type { Component } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { officeConversionFor } from '../../api/office-conversion.ts'
import type { OfficeDirectoryPage, OfficeDirectoryQuery } from '../../features/collaboration/office-external-access.ts'
import { pdfMentionKey } from '../../features/pdf/pdf-annotation-mentions.ts'
import { pdfServerUnitsFor } from '../../api/pdf-server-facade.ts'
import { PDF_COMMANDS, pdfUnitsFor, type FPdf, type PdfContentObject, type PdfContentObjectInput, type PdfPoint, type PdfRectangle } from '../../api/pdf-facade.ts'
import type { PdfPage, PdfPageChange } from '../../features/pdf/pdf-page-plan.ts'
import { pdfSelectedPageIndices, stepPdfPageSelection } from '../../features/pdf/pdf-page-selection.ts'
import { pdfPageCaption } from '../../features/pdf/pdf-page-labels.ts'
import { projectPdfLinkMove, type PdfLinkTarget } from '../../features/pdf/pdf-link-model.ts'
import { isPaintDestination, pdfDestinationView, pdfFitSurplus, type PdfDestination } from '../../features/pdf/pdf-destination.ts'
import { bindPdfTouchNavigation } from './pdf-touch-navigation.ts'
import { pdfWheelPercent, pdfWheelPage, PDF_MIN_VIEW_PERCENT, PDF_ZOOM_PRESETS } from '../../features/pdf/pdf-view-input.ts'
import { PDF_EDITOR_PAGE_VIEWPORT, PDF_READER_PAGE_VIEWPORT, pdfThumbnailFitPercent, pdfActivePageIndex, pdfPageIntersectsViewport, pdfPageIndexAt, restorePdfZoom, pdfPageSize, pdfReadingPosition, pdfVisiblePageRegions, positionPdfPages, restorePdfScroll, restorePdfScrollLeft, visiblePdfPages } from '../../features/pdf/pdf-page-viewport.ts'
import { canFormatPdfObject, pdfClearFormattingPatch, pdfFormattingPatch, pdfObjectFormatting, type PdfObjectFormatting } from '../../features/pdf/pdf-object-formatting.ts'
import { defaultPdfStructuredContent, newPdfTable, PDF_LIST_PRESETS, PDF_TABLE_THEMES, type PdfListPreset, pdfStructuredKind, pdfStructuredRgb, pdfTableSize, type PdfStructuredContent, type PdfTableCellStyle, type PdfTableTheme } from '../../features/pdf/pdf-structured-content.ts'
import { formatPdfStructuredText, formatPdfTextList, pdfTextRecordListStyle, readPdfTextFormatting } from '../../features/pdf/pdf-text-formatting.ts'
import { PDF_FONT_SIZE_PRESETS, pdfFontFamilyOptions } from '../../features/pdf/pdf-font-controls.ts'
import { pdfTextBoxContent } from '../../features/pdf/pdf-text-box-content.ts'
import type { PdfTextListStyle } from '../../features/pdf/pdf-structured-content.ts'
import { pdfImageTransformPatch } from '../../features/pdf/pdf-image-transform.ts'
import { assertPdfControlData } from '../../features/pdf/pdf-control-data.ts'
import { formatPdfTableCell } from '../../features/pdf/pdf-table-formatting.ts'
import { navigatePdfTableCell, pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { pdfFormSubmissionMessage, type PdfFormAction } from '../../features/pdf/pdf-form-submission.ts'
import type { PdfPageNumberChange, PdfPageNumberTarget } from '../../features/pdf/pdf-page-numbering.ts'
import type { PdfChartData } from '../../features/pdf/pdf-chart.ts'
import type { PdfAnnotationKind, PdfAnnotationBounds } from '../../features/pdf/pdf-annotation-model.ts'
import { PDF_BUILTIN_STAMPS, PDF_CUSTOM_IMAGE_STAMP, PDF_CUSTOM_TEXT_STAMP } from '../../features/pdf/pdf-stamps.ts'
import { provideWorkbenchRegionalSettings } from '../../i18n/office-i18n.ts'
import WorkbenchRibbon from '../../platform/ribbon/WorkbenchRibbon.vue'
import WorkbenchUIPart from '../../platform/ribbon/WorkbenchUIPart.vue'
import WorkbenchExtensionHost from '../../platform/ribbon/WorkbenchExtensionHost.vue'
import { INVOKE_WORKBENCH_MENU, WorkbenchMenuRegistryKey } from '../../platform/ribbon/workbench-menu-registry.ts'
import { visibleRibbonItems, type RibbonGroup, type RibbonItem, type RibbonTab, type RibbonVariant } from '../../platform/ribbon/ribbon-schema.ts'
import { WorkbenchThemeKey, workbenchThemeColorTokens } from '../../platform/workbench-theme-colors.ts'
import { RibbonEditorFocusScopeKey } from '../../platform/ribbon/ribbon-popup-scope.ts'
import { OfficeFontListKey } from '../../platform/ribbon/ribbon-fonts.ts'
import { OPEN_FEATURE_SEARCH, TOGGLE_SHORTCUT_PANEL } from '../../platform/ribbon/workbench-operations'
import PdfInformationDialog from './PdfInformationDialog.vue'
import { OFFICE_PLATFORM_SERVICES } from '../../api/office-platform-services.ts'
import { officePluginsFor } from '../../api/office-plugins.ts'
import type { PdfRecordingParameter } from '../../features/pdf/pdf-recording-parameters.ts'
import { editPdfRecording } from '../../features/pdf/pdf-command-sequence.ts'
import PdfRecordingDialog from './PdfRecordingDialog.vue'
import PdfCrossRecordingDialog from './PdfCrossRecordingDialog.vue'
import type { PdfRecordingMapping, PdfRecordingSource } from '../../features/pdf/pdf-cross-recording.ts'
import PdfCertificateDialog from './PdfCertificateDialog.vue'
import PdfChartDialog from './PdfChartDialog.vue'
import PdfHistoryDialog from './PdfHistoryDialog.vue'
import PdfInlineTextEditor from './PdfInlineTextEditor.vue'
import PdfInlineContentCanvas from './PdfInlineContentCanvas.vue'
import PdfImageDialog from './PdfImageDialog.vue'
import PdfAnnotationDialog from './PdfAnnotationDialog.vue'
import PdfAnnotationPanel from './PdfAnnotationPanel.vue'
import type { PdfPanelAnnotation } from '../../features/pdf/pdf-comment-threads.ts'
import { PDF_MENU_KEYS, PDF_CANVAS_CONTEXT, PDF_THUMBNAIL_CONTEXT } from '../../features/pdf/pdf-menu-keys.ts'
import { pdfObjectMenuItems } from './pdf-object-menu.ts'
import PdfImageCropper from './PdfImageCropper.vue'
import { pdfImageFrameAspect } from '../../features/pdf/pdf-image-crop.ts'
import PdfContentObjectPanel from './PdfContentObjectPanel.vue'
import PdfDownloadDialog from './PdfDownloadDialog.vue'
import PdfFindBar from './PdfFindBar.vue'
import PdfFormControl from './PdfFormControl.vue'
import PdfFormDesignDialog from './PdfFormDesignDialog.vue'
import PdfFormPanel from './PdfFormPanel.vue'
import PdfLinkDialog from './PdfLinkDialog.vue'
import PdfOcrDialog, { type PdfOcrLanguage } from './PdfOcrDialog.vue'
import PdfPageCanvas from './PdfPageCanvas.vue'
import PdfPageFilesDialog from './PdfPageFilesDialog.vue'
import PdfPageFrameDialog from './PdfPageFrameDialog.vue'
import PdfPageNumberDialog from './PdfPageNumberDialog.vue'
import PdfPageOutline from './PdfPageOutline.vue'
import { pdfRangeScrollDelta, usePdfPanelReveal } from './use-pdf-panel-reveal.ts'
import PdfPageOrganizer from './PdfPageOrganizer.vue'
import PdfOutlineEditDialog from './PdfOutlineEditDialog.vue'
import type { PdfThumbnailZoomSession } from './use-pdf-thumbnail-resize.ts'
import PdfThumbnailHost from './PdfThumbnailHost.vue'
import PdfPageThumbnails from './PdfPageThumbnails.vue'
import PdfPrintDialog from './PdfPrintDialog.vue'
import PdfProtectionDialog from './PdfProtectionDialog.vue'
import PdfRedactionDialog from './PdfRedactionDialog.vue'
import PdfRedactionPanel from './PdfRedactionPanel.vue'
import PdfSanitizeDialog from './PdfSanitizeDialog.vue'
import PdfSignatureDialog from './PdfSignatureDialog.vue'
import PdfStatusBar from './PdfStatusBar.vue'
import PdfTablePicker from './PdfTablePicker.vue'
import PdfTableThemeGallery from './PdfTableThemeGallery.vue'
import { buildDefaultPdfTableThemes, isPdfTableThemePreset, resolvePdfTableThemePalette } from '../../features/pdf/pdf-table-theme.ts'
import PdfRibbonColorPicker from './PdfRibbonColorPicker.vue'
import PdfInkOptions from './PdfInkOptions.vue'
import { createPdfRasterQueue } from './pdf-raster-queue.ts'
import { annotationHex, isPdfMarker } from './pdf-annotation-tools.ts'
import { bindPdfRibbonPlacementDrag } from './pdf-ribbon-text-drag.ts'
import { projectAnnotationGesture } from './use-pdf-page-pointer.ts'
import { pdfPlacementBounds, type PdfPlacement, type PdfObjectTool } from './pdf-content-interaction.ts'
import type { PdfAppendPlacement } from './pdf-page-file-plan.ts'
import { isPdfWorkbenchAction, PDF_WORKBENCH_ACTIONS as actions, type PdfPageLayout, type PdfWorkbenchAction, type PdfWorkbenchActionParams, type PdfZoom } from '../../features/pdf/pdf-workbench-actions.ts'
import type { PdfWorkbenchHost } from '../../features/pdf/pdf-workbench-hosts.ts'
import { PDF_STAMP_GROUPS, pdfStampCenter } from './pdf-stamp-tools.ts'
import { usePdfFind } from './use-pdf-find.ts'
import { usePdfFormFill } from './use-pdf-form-fill.ts'
import { usePdfFormDesign } from './use-pdf-form-design.ts'
import { usePdfAnnotations } from './use-pdf-annotations.ts'
import { usePdfContentObjects } from './use-pdf-content-objects.ts'
import { pdfRibbonMenuKeys } from './pdf-ribbon-menu-keys.ts'
import { usePdfClipboard } from './use-pdf-clipboard.ts'
import { usePdfInlineText } from './use-pdf-inline-text.ts'
import { pdfClipboardEventContent, type PdfBrowserClipboardContent } from './pdf-browser-clipboard.ts'
import { usePdfHandTool } from './use-pdf-hand-tool.ts'
import { usePdfInformation } from './use-pdf-information.ts'
import { usePdfOutlineEdit } from './use-pdf-outline-edit.ts'
import { usePdfLinkEditor } from './use-pdf-link-editor.ts'
import { usePdfOcr } from './use-pdf-ocr.ts'
import { usePdfPageText } from './use-pdf-page-text.ts'
import { usePdfPageFiles, type PdfPageFileMode } from './use-pdf-page-files.ts'
import { usePdfPageCopy } from './use-pdf-page-copy.ts'
import { usePdfPageFrame } from './use-pdf-page-frame.ts'
import { usePdfStatusZoom } from './use-pdf-status-zoom.ts'
import { usePdfPrint } from './use-pdf-print.ts'
import { usePdfProtection } from './use-pdf-protection.ts'
import { usePdfRedactions, type PdfRedactionMark } from './use-pdf-redactions.ts'
import { usePdfSanitize } from './use-pdf-sanitize.ts'
import { usePdfSignature } from './use-pdf-signature.ts'

defineOptions({ inheritAttrs: false })
const actionDependencies: Readonly<Partial<Record<PdfWorkbenchAction, string>>> = {
  [actions.first]: actions.goToPage, [actions.previous]: actions.goToPage,
  [actions.next]: actions.goToPage, [actions.last]: actions.goToPage,
  [actions.fitPage]: actions.setZoom, [actions.fitWidth]: actions.setZoom,
  [actions.zoomIn]: actions.setZoom, [actions.zoomOut]: actions.setZoom,
  [actions.save]: PDF_COMMANDS.export, [actions.saveCopy]: PDF_COMMANDS.export,
  [actions.inspectSignatures]: PDF_COMMANDS.inspectSignatures,
  [actions.startRecording]: PDF_COMMANDS.startRecording, [actions.stopRecording]: PDF_COMMANDS.stopRecording,
  [actions.cancelRecording]: PDF_COMMANDS.cancelRecording, [actions.replayRecording]: PDF_COMMANDS.runSequence,
  [actions.importRecording]: PDF_COMMANDS.runSequenceAsync,
  [actions.print]: PDF_COMMANDS.print, [actions.quickPrint]: PDF_COMMANDS.print,
  [actions.replace]: PDF_COMMANDS.replaceText, [actions.replaceSelection]: PDF_COMMANDS.replaceText,
  [actions.replacePage]: PDF_COMMANDS.replaceText, [actions.replaceDocument]: PDF_COMMANDS.replaceText,
  [actions.find]: PDF_COMMANDS.search, [actions.selectAllText]: PDF_COMMANDS.readText, [actions.copyText]: PDF_COMMANDS.readText,
  [actions.findNext]: actions.goToPage, [actions.findPrevious]: actions.goToPage,
  [actions.toggleReplace]: PDF_COMMANDS.replaceText,
  [actions.cut]: PDF_COMMANDS.removeContentObject, [actions.paste]: PDF_COMMANDS.pasteContentObject,
  [actions.formatPainter]: PDF_COMMANDS.updateContentObject, [actions.clearFormatting]: PDF_COMMANDS.updateContentObject,
  [actions.formatPainterContinuous]: PDF_COMMANDS.updateContentObject,
  [actions.splitTextRecord]: PDF_COMMANDS.updateContentObject, [actions.navigateTextRecord]: PDF_COMMANDS.updateContentObject,
  [actions.deleteTextRecordBoundary]: PDF_COMMANDS.updateContentObject,
  [actions.textFont]: PDF_COMMANDS.updateContentObject, [actions.textSize]: PDF_COMMANDS.updateContentObject,
  [actions.textBold]: PDF_COMMANDS.updateContentObject, [actions.textItalic]: PDF_COMMANDS.updateContentObject,
  [actions.textUnderline]: PDF_COMMANDS.updateContentObject, [actions.textStrikeout]: PDF_COMMANDS.updateContentObject,
  [actions.textSubscript]: PDF_COMMANDS.updateContentObject, [actions.textSuperscript]: PDF_COMMANDS.updateContentObject,
  [actions.textColor]: PDF_COMMANDS.updateContentObject, [actions.textBackgroundColor]: PDF_COMMANDS.updateContentObject,
  [actions.textAlign]: PDF_COMMANDS.updateContentObject, [actions.textOrderList]: PDF_COMMANDS.updateContentObject,
  [actions.textBulletList]: PDF_COMMANDS.updateContentObject,
  [actions.moveStamp]: PDF_COMMANDS.updateAnnotation, [actions.editAnnotation]: PDF_COMMANDS.updateAnnotation, [actions.removeAnnotation]: PDF_COMMANDS.removeAnnotation,
  [actions.replyAnnotation]: PDF_COMMANDS.addAnnotation, [actions.resolveAnnotation]: PDF_COMMANDS.addAnnotation,
  [actions.insertBefore]: PDF_COMMANDS.changePages, [actions.insertAfter]: PDF_COMMANDS.changePages,
  [actions.copyPage]: PDF_COMMANDS.copyPage,
  [actions.rotateLeft]: PDF_COMMANDS.changePages, [actions.rotateRight]: PDF_COMMANDS.changePages, [actions.remove]: PDF_COMMANDS.changePages,
  [actions.moveEarlier]: PDF_COMMANDS.changePages, [actions.moveLater]: PDF_COMMANDS.changePages, [actions.movePage]: PDF_COMMANDS.changePages,
  [actions.reorderPages]: PDF_COMMANDS.changePages,
  [actions.pageNumbers]: PDF_COMMANDS.pageNumbers,
  [actions.cropPage]: PDF_COMMANDS.changePageFrame, [actions.pageSize]: PDF_COMMANDS.changePageFrame,
  [actions.insertLink]: PDF_COMMANDS.addLink, [actions.editLink]: PDF_COMMANDS.updateLink, [actions.moveLink]: PDF_COMMANDS.updateLink, [actions.removeLink]: PDF_COMMANDS.removeLink,
  [actions.addBookmark]: PDF_COMMANDS.editOutline,
  [actions.addChildBookmark]: PDF_COMMANDS.editOutline, [actions.editBookmark]: PDF_COMMANDS.editOutline,
  [actions.moveBookmark]: PDF_COMMANDS.editOutline, [actions.removeBookmark]: PDF_COMMANDS.editOutline,
  [actions.appendPdf]: PDF_COMMANDS.appendPages, [actions.appendBefore]: PDF_COMMANDS.appendPages, [actions.appendAfter]: PDF_COMMANDS.appendPages,
  [actions.extractPages]: PDF_COMMANDS.export, [actions.splitPdf]: PDF_COMMANDS.export,
  [actions.downloadFormats]: PDF_COMMANDS.downloadAs,
  [actions.protect]: PDF_COMMANDS.protect, [actions.removeProtection]: PDF_COMMANDS.removeProtection, [actions.sanitizePdf]: PDF_COMMANDS.sanitize,
  [actions.annotationHighlight]: PDF_COMMANDS.addAnnotation, [actions.annotationUnderline]: PDF_COMMANDS.addAnnotation,
  [actions.annotationStrikeout]: PDF_COMMANDS.addAnnotation, [actions.annotationSquiggly]: PDF_COMMANDS.addAnnotation,
  [actions.annotationOrder]: PDF_COMMANDS.moveAnnotation,
  [actions.annotationTransform]: PDF_COMMANDS.updateAnnotation,
  [actions.annotationState]: PDF_COMMANDS.updateAnnotation,
  [actions.annotationInk]: PDF_COMMANDS.addAnnotation, [actions.annotationText]: PDF_COMMANDS.addAnnotation,
  [actions.inkColor]: PDF_COMMANDS.addAnnotation, [actions.clearInk]: PDF_COMMANDS.clearInk,
  [actions.annotationStamp]: PDF_COMMANDS.addAnnotation, [actions.visualSignature]: PDF_COMMANDS.addVisualSignature,
  [actions.insertDefaultTextBox]: PDF_COMMANDS.addContentObject,
  [actions.insertTextBox]: PDF_COMMANDS.addContentObject, [actions.insertParagraph]: PDF_COMMANDS.addContentObject,
  [actions.insertWordArt]: PDF_COMMANDS.addContentObject,
  [actions.editTextBox]: PDF_COMMANDS.updateContentObject,
  [actions.insertChart]: PDF_COMMANDS.addContentObject, [actions.editChart]: PDF_COMMANDS.updateContentObject,
  [actions.insertTable]: PDF_COMMANDS.addContentObject, [actions.insertContentList]: PDF_COMMANDS.addContentObject,
  [actions.insertRectangle]: PDF_COMMANDS.addContentObject, [actions.insertDivider]: PDF_COMMANDS.addContentObject,
  [actions.insertEllipse]: PDF_COMMANDS.addContentObject, [actions.insertLine]: PDF_COMMANDS.addContentObject,
  [actions.insertImage]: PDF_COMMANDS.addImage, [actions.replaceImage]: PDF_COMMANDS.replaceImage,
  [actions.tableTheme]: PDF_COMMANDS.updateContentObject, [actions.tableVerticalAlign]: PDF_COMMANDS.updateContentObject, [actions.tableCellFill]: PDF_COMMANDS.updateContentObject,
  [actions.objectState]: PDF_COMMANDS.updateContentObject,
  [actions.cropImage]: PDF_COMMANDS.cropImage,
  [actions.rotateImageLeft]: PDF_COMMANDS.updateContentObject, [actions.rotateImageRight]: PDF_COMMANDS.updateContentObject,
  [actions.flipImageHorizontal]: PDF_COMMANDS.updateContentObject, [actions.flipImageVertical]: PDF_COMMANDS.updateContentObject,
  [actions.navigateTableCell]: PDF_COMMANDS.updateContentObject,
  [actions.nudgeObject]: PDF_COMMANDS.updateContentObject,
  [actions.objectFront]: PDF_COMMANDS.moveContentObject, [actions.objectBack]: PDF_COMMANDS.moveContentObject,
  [actions.objectForward]: PDF_COMMANDS.moveContentObject, [actions.objectBackward]: PDF_COMMANDS.moveContentObject,
  [actions.removeObject]: PDF_COMMANDS.removeContentObject, [actions.clearFields]: PDF_COMMANDS.clearFormFields, [actions.resetFields]: PDF_COMMANDS.resetFormFields,
  [actions.submitForm]: PDF_COMMANDS.submitForm,
  [actions.designForm]: PDF_COMMANDS.designFormFields, [actions.insertFormText]: PDF_COMMANDS.designFormFields,
  [actions.insertCheckbox]: PDF_COMMANDS.designFormFields, [actions.insertRadio]: PDF_COMMANDS.designFormFields,
  [actions.insertDropdown]: PDF_COMMANDS.designFormFields, [actions.insertList]: PDF_COMMANDS.designFormFields,
  [actions.removeFormField]: PDF_COMMANDS.designFormFields, [actions.redactApply]: PDF_COMMANDS.applyRedactions,
}

const props = withDefaults(defineProps<{ pdf: FPdf; studio: OfficeStudio; ribbonVariant?: RibbonVariant; showHeader?: boolean; ocrLanguages?: readonly PdfOcrLanguage[] }>(), {
  ribbonVariant: 'classic', showHeader: false,
  ocrLanguages: () => [{ value: 'eng', label: '英语' }, { value: 'chi_sim', label: '简体中文' }],
})
const emit = defineEmits<{ save: []; saveCopy: [] }>()
const { componentLocale, direction } = provideWorkbenchRegionalSettings(() => props.studio.regionalSettings)
const componentTheme = computed(() => props.studio.workbenchTheme.config.value)
provide(WorkbenchThemeKey, computed(() => props.studio.workbenchTheme.currentTheme.value))
const ribbonEditorOwner = useId()
provide(RibbonEditorFocusScopeKey, { ownerId: ribbonEditorOwner })
const unitId = computed(() => props.pdf.getId())
const remotePdf = computed(() => pdfServerUnitsFor(props.studio).binding(unitId.value))
const unreadMentions = computed(() => new Set((canView.value && remotePdf.value?.unreadMentions || [])
  .map(item => pdfMentionKey(item.pageId, item.annotationId))))
const mentionDirectory = computed(() => {
  const remote = remotePdf.value, studio = props.studio, id = unitId.value
  if (!remote?.session || !canAnnotate.value || !remote.policy.capabilities.view) return
  const generation = remote.policy.generation, owner = studio.currentUserId
  return async (query: OfficeDirectoryQuery, signal: AbortSignal): Promise<OfficeDirectoryPage | false> => {
    const current = () => !signal.aborted && remote === remotePdf.value && studio.currentUserId === owner
      && generation === remote.policy.generation && canAnnotate.value && id === unitId.value
    if (!current()) return false
    const result = await studio.executeCommand<Record<string, unknown>, OfficeDirectoryPage | false>(
      'office.operation.query-members', { unitId: id, query, signal })
    return current() && result
  }
})
const signatureReportOpen = ref(false)
const versionsOpen = ref(false)
type AuxiliaryModal = 'importRecording' | 'recording' | 'chart' | 'certificate' | 'history'
const modalRestoreFocus = new Map<AuxiliaryModal, () => void>()
const historyOwner = computed(() => ({ pdf: props.pdf, studio: props.studio, userId: props.studio.currentUserId,
  session: remotePdf.value?.session }))
const pendingCopies = shallowRef<ReadonlySet<object>>(new Set())
const copyingFromServer = computed(() => !!remotePdf.value?.session && pendingCopies.value.has(remotePdf.value.session))
const pendingSaves = shallowRef<ReadonlySet<object>>(new Set())
const savingToServer = computed(() => !!remotePdf.value?.session && pendingSaves.value.has(remotePdf.value.session))
const uiHost = computed(() => props.studio.isDisposed ? undefined : props.studio.workbenchUiHost(unitId.value))
const extensions = computed(() => uiHost.value?.extensions)
const officeFonts = inject(OfficeFontListKey, undefined)
const pdfFontList = computed(() => extensions.value?.fonts(officeFonts?.value) ?? officeFonts?.value)
provide(WorkbenchMenuRegistryKey, extensions)
const token = computed(() => theme.getDesignToken(componentTheme.value))

const queue = createPdfRasterQueue()
const root = ref<HTMLElement>()
const viewport = ref<HTMLElement>()
const viewportSize = shallowRef({ width: 0, height: 0 })
const scrollTop = ref(0)
const scrollLeft = ref(0)
const scrollRequest = ref(0)
let controlledScrollTop: number | undefined
const pages = shallowRef<readonly PdfPage[]>([])
const visibleTextPages = shallowRef<readonly PdfPage[]>([])
const outline = shallowRef<ReturnType<FPdf['getOutline']>>([])
const sourceInformation = shallowRef<ReturnType<FPdf['getInformation']>['source']>(null)
const labelChoices = computed(() => {
  const labels = sourceInformation.value?.pageLabels
  if (!labels) return undefined
  const choices = pages.value.map((page, index) => {
    const caption = pdfPageCaption(page, index, labels)
    return { value: page.id, label: caption.title, custom: caption.text !== String(index + 1) }
  })
  return choices.some(choice => choice.custom) ? choices : undefined
})
const currentId = ref('')
const revision = ref(0)
const name = ref('')
const canView = ref(false)
const signingAvailable = ref(false)
const certificateRequest = computed(() => signatureReportOpen.value && canView.value
  ? { pdf: props.pdf, revision: revision.value, studio: props.studio, userId: props.studio.currentUserId, canSign: signingAvailable.value } : undefined)
const canEdit = ref(false)
const canAssemble = ref(false)
const canAnnotate = ref(false)
const canFillForms = ref(false)
const formSubmitting = ref(false)
const formSubmitted = ref(false)
let formSubmitTask: AbortController | undefined
const formActions = computed(() => {
  void revision.value
  if (!canView.value) return []
  try { return props.pdf.getFormActions().filter(action => action.actionType === 'SubmitForm' || action.actionType === 'ResetForm') } catch { return [] }
})
const submitActions = computed(() => formActions.value.filter(action => action.actionType === 'SubmitForm'))
const canSave = ref(false)
const canCopy = ref(false)
const canExport = ref(false)
const canPrint = ref(false)
const printEnabled = computed(() => canPrint.value && !props.studio.isDisposed
  && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.print, unitId.value).length
  && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false))
// A permission notification need not advance the content revision. Read command
// availability inside the computed so releasing a lock also updates the ribbon.
const historyEpoch = ref(0)
const canUndo = computed(() => { void historyEpoch.value; return canView.value && props.pdf.canUndo() })
const canRedo = computed(() => { void historyEpoch.value; return canView.value && props.pdf.canRedo() })
const error = ref('')
const tab = ref(props.studio.pdfEditorEnabled ? 'home' : 'view')
const auxiliaryTab = ref<'file' | 'forms' | 'redact'>()
const organizerOpen = ref(false)
const pageNumberDialog = shallowRef<PdfPageNumberTarget & { revision: number; pdf: FPdf; studio: OfficeStudio; userId: string }>()
const pageNumberError = ref('')
const chartRequest = shallowRef<{ pdf: FPdf; studio: OfficeStudio; revision: number; userId: string; pageId: string; objectId?: string; chart?: PdfChartData }>()
const chartError = ref('')
const fullscreen = ref(false)
const sidebar = ref<'thumbnails' | 'outline' | null>(props.studio.pdfEditorEnabled && !props.studio.pdfMobilePagePanel ? 'thumbnails' : null)
const thumbnailDock = computed(() => sidebar.value === 'thumbnails' && !organizerOpen.value
  && !props.studio.pdfMobilePagePanel && extensions.value?.isUIVisible('left-sidebar') !== false)
const thumbnailWidth = ref(220)
const thumbnailSplitterStyles = {
  root: { flex: '1 1 0', height: 'auto', minWidth: 0, minHeight: 0, overflow: 'hidden' },
  panel: { display: 'flex', minWidth: 0, minHeight: 0, overflow: 'hidden' },
}
function resizeThumbnailDock([width]: number[]) {
  if (thumbnailDock.value && width !== undefined && Number.isFinite(width)) thumbnailWidth.value = width
}
const shortcutPanelOpen = ref(false)
const recording = computed(() => props.pdf.isRecording())
let recordingOwner: FPdf | undefined
const recordedSteps = shallowRef<ReturnType<FPdf['stopRecording']>>([])
const recordingDraft = shallowRef<ReturnType<FPdf['stopRecording']>>()
const recordingError = ref('')
const sourceDraft = shallowRef<{ sources: readonly PdfRecordingSource[]; revision: number }>()
const replayTask = shallowRef<AbortController>()
function resetSourceReplay() {
  sourceDraft.value = undefined
  replayTask.value?.abort()
  replayTask.value = undefined
  modalRestoreFocus.delete('importRecording')
}
onBeforeUnmount(resetSourceReplay)
async function replayFrom(source: PdfRecordingSource, mapping: PdfRecordingMapping) {
  const owner = canvasInteractionOwner.value, draft = sourceDraft.value
  if (!draft?.sources.includes(source) || !props.studio.pdfCommandRecording || !commandHost.current() || recording.value || replayTask.value
    || actionLocked(actions.importRecording) || actionLocked(PDF_COMMANDS.runSequence)) return
  closeAuxiliaryModal('importRecording')
  if (draft.revision !== owner.pdf.getRevision()) { error.value = '目标文档已更改，请重新指定目标页。'; return }
  const task = new AbortController()
  replayTask.value = task
  try {
    const result = await owner.pdf.replayRecordingFrom(source, mapping, { signal: task.signal })
    if (owner !== canvasInteractionOwner.value || task.signal.aborted || !commandHost.current()) return
    if (!result.result) error.value = result.index < 0 ? '无法开始回放。' : `回放在第 ${result.index + 1} 步停止。`
  } catch (reason) {
    if (owner === canvasInteractionOwner.value && !task.signal.aborted && commandHost.current()) {
      if (reason instanceof DOMException && reason.name === 'AbortError') error.value = '来源或目标文档已更改，请重新选择录制。'
      else report(reason)
    }
  } finally { if (replayTask.value === task) replayTask.value = undefined }
}
function saveRecordingSteps(order: number[], edits: PdfRecordingParameter[]) {
  const draft = recordingDraft.value
  if (!draft || draft !== recordedSteps.value || !commandHost.current() || !props.studio.pdfCommandRecording
    || !canCopy.value || !props.pdf.can('copy') || recording.value || actionLocked(actions.editRecording)) return
  try {
    const edited = editPdfRecording(draft, order, edits)
    if (recordingDraft.value !== draft || recordedSteps.value !== draft || !commandHost.current()) return
    recordedSteps.value = edited
    closeAuxiliaryModal('recording')
  } catch (reason) { recordingError.value = reason instanceof Error ? reason.message : '录制步骤无效。' }
}
const zoom = ref<PdfZoom>(props.studio.pdfEditorEnabled ? 'fit-page' : 'fit-width')
const layout = ref<PdfPageLayout>('continuous')
const editingMode = ref(props.studio.pdfEditorEnabled)
const readingTool = ref<'select' | 'hand'>('select')
// The PDF insertion service rejects VIEW (hand mode), including insertion
// from the organizer. Keep the same predicate for the menu, drag and command.
const viewBlockedInserts = new Set<string>([actions.insertBefore, actions.insertAfter, actions.insertTextBox, actions.insertDefaultTextBox,
  actions.insertImage, actions.insertParagraph, actions.insertDivider, actions.insertTable, actions.insertContentList])

const annotationMode = ref<PdfAnnotationKind | null>(null)
const textWritingMode = ref<'vertical-rl' | 'horizontal-tb'>('horizontal-tb')
const objectMode = ref<PdfObjectTool | null>(null)
const fillMode = ref(false)
const formDesignActive = ref(false)
const contentProperties = ref<{ commitDraft(): boolean; hasPendingDraft(): boolean }>()
const redactionDrawing = ref(false)
const canEditContent = computed(() => canEdit.value && editingMode.value && !fillMode.value)
const canOrganizePages = computed(() => canAssemble.value && editingMode.value && !fillMode.value)
const canEditAnnotations = computed(() => canAnnotate.value && !fillMode.value)
const selectedIndex = computed(() => pages.value.findIndex(page => page.id === currentId.value))
const selected = computed(() => pages.value[selectedIndex.value])
const pageLinks = computed(() => {
  void revision.value
  if (!canView.value || !currentId.value) return []
  try { return props.pdf.getLinks(currentId.value) } catch { return [] }
})
const findBar = ref<{ focus(): void; isComposing(): boolean }>()
const canSearch = computed(() => canView.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.search, unitId.value).length)
const { open: findOpen, query: findQuery, wholeWord: findWholeWord, matchCase: findMatchCase, outcome: findOutcome,
  index: findIndex, selectionRequest: findSelectionRequest, busy: findBusy, error: findError, rectangles: findRectangles, step: stepFind,
  replaceOpen, replacement, replacing, replaced, replaceError, hasPageHits, hasDocumentHits, replace, cancelReplacement } = usePdfFind(
  () => props.pdf, revision, canSearch, () => props.studio.currentUserId, currentId, queue,
  id => execute(actions.goToPage, { pageId: id, preserveScroll: id === currentId.value && !!continuous.value }), canEditContent,
  scope => !actionLocked(scope === 'page' ? actions.replacePage : actions.replaceDocument),
)
const { request: printDialog, busy: printing, blocked: printBlocked, preparing: printPreparing, error: printError, ready: printReady, open: openPrintDialog,
  cancel: cancelPrint, closed: restorePrintFocus, print, quickPrint } = usePdfPrint(
  () => props.pdf, () => props.studio.currentUserId, printEnabled, revision, currentId, queue, root, focus, report,
)
const { drawing: drawingLink, dialog: linkDialog, locked: linkLocked, error: linkError, begin: beginLink, place: placeLink,
  edit: editLink, submit: submitLink, remove: removeLink, cancel: cancelLink, closed: restoreLinkFocus, retarget: retargetLink } = usePdfLinkEditor({
  pdf: () => props.pdf, studio: () => props.studio, pageId: currentId, revision, editable: canEditContent,
  visible: () => canView.value && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
  focus, report,
})
const text = usePdfPageText({
  pdf: () => props.pdf, studio: () => props.studio, page: () => selected.value, revision, queue, focus, report,
  visiblePages: () => visibleTextPages.value,
  permitted: () => canCopy.value && !fillMode.value && !formDesignActive.value && !redactionDrawing.value && !objectMode.value && readingTool.value === 'select' && !drawingLink.value && !linkDialog.value
    && (annotationMode.value === null || isPdfMarker(annotationMode.value))
    && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const { ready: textReady, rectangles: textRectangles } = text
const annotation = usePdfAnnotations({
  pdf: () => props.pdf, studio: () => props.studio, page: () => selected.value, revision, editable: canEditAnnotations, mode: annotationMode,
  visible: () => canView.value && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
  rectangles: () => textRectangles.value, clearSelection: text.clear, activateSelect: () => { readingTool.value = 'select'; focus() }, focus, captureFocus: captureWorkbenchFocus, report,
})
const { show: showAnnotations, panelOpen: annotationPanelOpen, annotations, selected: selectedAnnotation, dialog: annotationDialog, imageStamp, imageStampBusy,
  style: annotationStyle, error: annotationError, submitLocked: annotationSubmitLocked, lastStamp } = annotation
const form = usePdfFormFill({
  pdf: () => props.pdf, studio: () => props.studio, revision, pageId: currentId, enabled: canFillForms, active: fillMode,
  permitted: () => props.pdf.can('fill'),
  visible: () => canView.value && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
  hasSubmitAction: pageId => formActions.value.some(action => !action.diagnostic && (pageId === undefined || action.pageId === pageId)
    && (action.actionType === 'SubmitForm' || canResetAction(action.id))),
  navigationLocked: () => actionLocked(actions.goToPage),
  navigate: pageId => execute(actions.goToPage, { pageId }), focus, captureFocus: captureWorkbenchFocus, report,
  stopOtherTools: () => { redactions.stopDrawing(); objectMode.value = null; cancelLink(false); annotation.stop(); annotationPanelOpen.value = false; findOpen.value = false; text.clear() },
})
const { fields: formFields, navigationFields: formNavigationFields, pageFields: pageFormFields, editableFields, selected: activeField, draft: fieldDraft,
  focusRequest: fieldFocusRequest, properties: formProperties, error: formError, composing: fieldComposing } = form
const formDesignEnabled = computed(() => canEditContent.value && canView.value
  && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false)
  && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.designFormFields, unitId.value).length)
const formDesign = usePdfFormDesign({
  pdf: () => props.pdf, studio: () => props.studio, pageId: currentId, revision, enabled: formDesignEnabled, active: formDesignActive,
  queue, fields: () => formFields.value, focus, captureFocus: captureWorkbenchFocus, report,
  stopOtherTools: () => { redactions.stopDrawing(); objectMode.value = null; cancelLink(false); annotation.stop(); annotationPanelOpen.value = false; findOpen.value = false; text.clear() },
})
const { drawing: designDrawing, dialogOpen: designOpen, busy: designBusy, draft: designDraft, error: designError, selected: designSelection } = formDesign
const designFrames = computed(() => (designDraft.value?.widgets ?? []).flatMap(widget => {
  if (widget.pageId !== currentId.value) return []
  const [x, y, right, bottom] = widget.bounds
  return [{ x, y, width: right - x, height: bottom - y }]
}))
const content = usePdfContentObjects({
  pdf: () => props.pdf, studio: () => props.studio, revision, page: () => selected.value, editable: canEditContent, mode: objectMode,
  visible: () => canView.value && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
  focus, report, queue,
  stopOtherTools: () => { readingTool.value = 'select'; redactions.stopDrawing(); formDesign.stop(); cancelLink(false); annotation.stop(); annotationPanelOpen.value = false; findOpen.value = false; text.clear() },
})
const { objects: contentObjects, selected: selectedObject, panelOpen: contentPanelOpen, focusText: contentFocusText,
  imageRequest, imageBusy, imageError } = content
const stagedStructuredContent = shallowRef<PdfStructuredContent>()
const placementSpec = computed<PdfPlacement | undefined>(() => {
  const kind = objectMode.value, body = stagedStructuredContent.value
  if (kind === PdfObjectKind.TEXT) return { kind, vertical: textWritingMode.value === 'vertical-rl' }
  if (kind === PdfObjectKind.PARAGRAPH) return { kind }
  if (kind === PdfObjectKind.TABLE && body?.kind === kind) return { kind, rows: body.rowCount, columns: body.columnCount }
  if (kind === PdfObjectKind.LIST && body?.kind === kind) return { kind, preset: body.preset }
})
const canCrossLayers = computed(() => canEditContent.value && canEditAnnotations.value
  && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.moveElement, unitId.value).length)
const selectedStack = computed(() => {
  void revision.value
  return currentId.value && canView.value ? props.pdf.getElementOrder(currentId.value) : []
})
const selectedObjectIndex = computed(() => selectedStack.value.findIndex(slot => slot.layer === 'content' && slot.id === selectedObject.value?.id))
function layerBlocked(index: number, from = selectedObjectIndex.value) {
  if (from < 0 || index < 0 || index >= selectedStack.value.length || index === from) return true
  return !canCrossLayers.value && selectedStack.value.slice(Math.min(from, index), Math.max(from, index) + 1).some(slot => slot.layer === 'annotation')
}
function annotationLayers(pageId: string) { return props.pdf.getElementOrder(pageId) }
const formatPainter = shallowRef<{ pdf: FPdf; studio: OfficeStudio; userId: string; revision: number; sourceId: string; sourcePage: string;
  sourceRecordId?: string; format?: PdfObjectFormatting; continuous: boolean; task?: AbortController }>()
let applyingFormat = false
watch([() => props.pdf, () => props.studio, () => props.studio.currentUserId, revision, canEditContent], () => {
  const session = formatPainter.value
  if (session && (session.pdf !== props.pdf || session.studio !== props.studio || session.studio.isDisposed || session.userId !== props.studio.currentUserId
    || session.revision !== revision.value || !canEditContent.value)) formatPainter.value = undefined
})
watch(formatPainter, (session, previous) => { if (previous?.task !== session?.task) previous?.task?.abort() }, { flush: 'sync' })
watch([currentId, () => selectedObject.value?.id, () => content.selectedCell.value, objectMode,
  () => extensions.value?.isUIVisible('content')], () => {
  const session = formatPainter.value
  if (session && (objectMode.value !== PDF_SELECT_OBJECT_TOOL || extensions.value?.isUIVisible('content') === false
    || session.task && (session.sourcePage !== currentId.value || session.sourceId !== selectedObject.value?.id
      || session.sourceRecordId !== selectedTextRecordId()))) formatPainter.value = undefined
})
onBeforeUnmount(() => { formatPainter.value = undefined })
watch(currentId, () => { if (formatPainter.value) content.select('', false) }, { flush: 'post' })
const pageFiles = usePdfPageFiles({
  pdf: () => props.pdf, studio: () => props.studio, revision, canAssemble: canOrganizePages, canExport, canCopy, queue, captureFocus: captureWorkbenchFocus, navigate: pick,
  visible: () => canView.value && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const { request: pageFileDialog, busy: pageFileBusy, error: pageFileError, warnings: pageFileWarnings, finished: pageFileDone,
  exported: pageFilesExported, exportTotal: pageFilesTotal, appended: pagesAppended, readyFile: pageFileReady } = pageFiles
const nativeAppendEnabled = computed(() => canOrganizePages.value && pages.value.length < 4000
  && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.appendPages, unitId.value).length)
const nativeExportEnabled = computed(() => canExport.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.export, unitId.value).length)
const nativeDownloadEnabled = computed(() => canExport.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.downloadAs, unitId.value).length)
const downloadRequest = computed(() => pageFileDialog.value?.mode === 'download'
  ? { pages: pageFileDialog.value.pages, pageId: pageFileDialog.value.reference, pageIds: pageFileDialog.value.pageIds } : undefined)
const outlineEditable = computed(() => canOrganizePages.value && canView.value && (['global', 'unit', 'left-sidebar'] as const).every(part => extensions.value?.isUIVisible(part) !== false))
const outlineEditEnabled = computed(() => outlineEditable.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.editOutline, unitId.value).length)
const outlineEdit = usePdfOutlineEdit({
  pdf: () => props.pdf, studio: () => props.studio, revision, queue, enabled: outlineEditable, entries: () => outline.value,
  pageId: currentId, captureFocus: captureWorkbenchFocus, report,
})
const { request: outlineDialog, selected: selectedBookmark, busy: outlineBusy, error: outlineError } = outlineEdit
const redactEnabled = computed(() => canView.value && canEditContent.value && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false)
  && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.applyRedactions, unitId.value).length)
const redactions = usePdfRedactions({
  pdf: () => props.pdf, studio: () => props.studio, pages, pageId: currentId, revision, queue, enabled: redactEnabled, drawing: redactionDrawing,
  focus, captureFocus: captureWorkbenchFocus, report,
  stopOtherTools: () => { formDesign.stop(); content.stop(); cancelLink(false); annotation.stop(); annotationPanelOpen.value = false; text.clear() },
})
const { marks: redactionMarks, regions: pageRedactions, panelOpen: redactionPanelOpen, selected: selectedRedactionMark,
  confirming: redactionConfirming, busy: redactionBusy, error: redactionError } = redactions
const redactionRangeOpen = ref(false)
let redactionRangeOwner: { pdf: FPdf; user: string; revision: number } | undefined
let redactionRangeFocus: (() => void) | undefined
const redactionDialogMode = computed(() => redactionConfirming.value ? 'apply' : redactionRangeOpen.value ? 'range' : undefined)
watch([() => props.pdf, () => props.studio.currentUserId, revision, redactEnabled], () => {
  if (redactionRangeOpen.value) { redactionRangeOwner = undefined; redactionRangeOpen.value = false }
})
const frameEnabled = computed(() => canEditContent.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.changePageFrame, unitId.value).length)
const pageFrame = usePdfPageFrame({
  pdf: () => props.pdf, studio: () => props.studio, revision, queue, enabled: frameEnabled,
  modeAllowed: mode => !actionLocked(mode === 'crop' ? actions.cropPage : actions.pageSize),
  readingPage: () => currentId.value, navigate: id => execute(actions.goToPage, { pageId: id }), captureFocus: captureWorkbenchFocus,
  visible: () => canView.value && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const { request: pageFrameDialog, busy: pageFrameBusy, error: pageFrameError } = pageFrame
const informationEditable = computed(() => canEditContent.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.updateMetadata, unitId.value).length)
const { open: informationOpen, busy: informationBusy, error: informationError, information, show: openInformation,
  close: closeInformation, closed: restoreInformationFocus, submit: updateInformation } = usePdfInformation({
  pdf: () => props.pdf, studio: () => props.studio, revision, queue, editable: informationEditable, captureFocus: captureWorkbenchFocus,
  visible: () => canView.value && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const sanitizeEnabled = computed(() => canExport.value && !props.studio.getCommandDisabledReasons(PDF_COMMANDS.sanitize, unitId.value).length)
const { request: sanitizeDialog, busy: sanitizing, error: sanitizeError, open: openSanitize, close: closeSanitize,
  closed: restoreSanitizeFocus, sanitize } = usePdfSanitize({
  pdf: () => props.pdf, studio: () => props.studio, revision, queue, enabled: sanitizeEnabled, captureFocus: captureWorkbenchFocus,
  visible: () => canView.value && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const protection = usePdfProtection({
  pdf: () => props.pdf, studio: () => props.studio, revision, source: sourceInformation, canExport, queue, captureFocus: captureWorkbenchFocus,
  visible: () => canView.value && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const { request: protectionDialog, canProtect, canRemove: canRemoveProtection, busy: protectionBusy, error: protectionError } = protection
const sourceEncrypted = computed(() => !!sourceInformation.value?.permissions)
const ocr = usePdfOcr({
  pdf: () => props.pdf, studio: () => props.studio, revision, queue, pages, pageId: currentId, canEdit: canEditContent, captureFocus: captureWorkbenchFocus,
  visible: () => !!props.ocrLanguages.length && canView.value && (['global', 'unit'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
})
const { request: ocrDialog, enabled: ocrEnabled, busy: recognizing, error: ocrError, progress: ocrProgress } = ocr
const signature = usePdfSignature({
  pdf: () => props.pdf, studio: () => props.studio, page: () => selected.value, revision, queue, editable: canEditContent, captureFocus: (action = focus) => captureWorkbenchActionFocus(action),
  visible: () => canView.value && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
  select: id => { if (!content.select(id, false)) focus() },
})
const { request: signatureDialog, enabled: signatureEnabled, busy: signatureBusy, error: signatureError } = signature
const otherModalOpen = computed(() => !!(sourceDraft.value || recordingDraft.value || versionsOpen.value || signatureReportOpen.value || informationOpen.value || shortcutPanelOpen.value || printDialog.value || linkDialog.value || annotationDialog.value
  || pageFileDialog.value || imageStamp.value || imageRequest.value || sanitizeDialog.value || protectionDialog.value || pageFrameDialog.value || pageNumberDialog.value || designOpen.value
  || outlineDialog.value || redactionDialogMode.value || ocrDialog.value || signatureDialog.value || chartRequest.value))
const modalOpen = computed(() => organizerOpen.value || otherModalOpen.value)
const inlineText = usePdfInlineText({ pdf: () => props.pdf, studio: () => props.studio, pageId: () => currentId.value, revision: () => revision.value,
  selectedId: () => selectedObject.value?.id,
  allowed: () => canEditContent.value && canView.value && objectMode.value === PDF_SELECT_OBJECT_TOOL
    && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false),
  focus, report, zoom: () => pageSize.value.percentage / 100,
})
const inlineDraft = inlineText.draft
const inlineContentReady = shallowRef(false)
watch(() => inlineDraft.value?.object.id, () => { inlineContentReady.value = false }, { flush: 'sync' })
function inlineContentMounted(objectId: string): void { if (inlineDraft.value?.object.id === objectId) inlineContentReady.value = true }
function inlineContentFailed(objectId: string, reason: unknown): void {
  if (inlineDraft.value?.object.id !== objectId) return
  inlineContentReady.value = false
  report(reason)
}
const canFormatSelection = computed(() => {
  const object = selectedObject.value
  return canEditContent.value && !inlineText.busy.value && !inlineDraft.value?.composing && !!object && canFormatPdfObject(object)
})
const selectedTextFormatting = computed(() => {
  const object = selectedObject.value
  if (!object || object.kind !== PdfObjectKind.TEXT && !pdfStructuredKind(object.kind)) return undefined
  const editing = inlineDraft.value
  const selection = editing?.body && editing.object.id === object.id
    ? { body: editing.body, recordId: editing.recordId, ...inlineText.selection.value }
    : { recordId: selectedTextRecordId() }
  const value = readPdfTextFormatting(object, selection)
  const pending = editing?.object.id === object.id ? inlineText.insertionStyle.value : undefined
  return pending ? { ...value, fontName: pending.fontFamily ?? object.fontName, fontSize: pending.fontSize ?? object.fontSize,
    bold: pending.bold ?? object.bold, italic: pending.italic ?? object.italic,
    underline: pending.underline ?? object.underline ?? false, strikeout: pending.strikeout ?? object.strikeout ?? false,
    baseline: pending.baseline ?? object.baseline ?? 'normal',
    textBackgroundColor: pending.textBackgroundColor === undefined ? value.textBackgroundColor
      : pending.textBackgroundColor === null ? null : annotationHex(pdfStructuredRgb(pending.textBackgroundColor)),
    textColor: annotationHex(pending.fill ? pdfStructuredRgb(pending.fill) : object.textColor) } : value
})
const annotationScope = ref<'current' | 'all'>('all')
let annotationSelectionEpoch = 0
watch([() => props.pdf, () => props.studio, () => props.studio.currentUserId, annotationPanelOpen, annotationScope], () => {
  annotationSelectionEpoch++
}, { flush: 'sync' })
const panelAnnotations = computed<readonly PdfPanelAnnotation[]>(() => {
  void revision.value
  if (!annotationPanelOpen.value || !canView.value) return []
  const all = pages.value
  return all.flatMap((page, index) => {
    if (annotationScope.value === 'current' && page.id !== currentId.value) return []
    try { return props.pdf.getAnnotations(page.id).map(item => ({ ...item, pageId: page.id, pageNumber: index + 1 })) }
    catch { return [] }
  })
})
watch(canView, value => {
  if (!value) { versionsOpen.value = false; signatureReportOpen.value = false; chartRequest.value = undefined; modalRestoreFocus.clear() }
})
const stampMovable = computed(() => canEditAnnotations.value && showAnnotations.value && !modalOpen.value && readingTool.value === 'select'
  && !formDesignActive.value && !redactionDrawing.value && !objectMode.value && !drawingLink.value && !annotationMode.value)
const annotationTool = computed(() => annotationMode.value === PdfAnnotationType.INK || annotationMode.value === PdfAnnotationType.TEXT ? annotationMode.value : undefined)
const clipboardVisible = () => !!viewport.value?.isConnected && canView.value && !modalOpen.value
  && (['global', 'unit', 'content'] as const).every(part => extensions.value?.isUIVisible(part) !== false)
const objectClipboardReady = () => !inlineDraft.value && !inlineText.busy.value
const canCopyObject = () => objectClipboardReady() && canCopy.value && !actionLocked(actions.copy) && !actionLocked(PDF_COMMANDS.copyContentObject)
const groupSelected = computed(() => content.selection.value.length > 1)
const canCopySelection = () => content.selection.value.length ? canCopyObject() && (!groupSelected.value || !actionLocked(PDF_COMMANDS.copyContentObjects))
  : canCopy.value && !actionLocked(actions.copy) && !actionLocked(actions.copyText) && !!textRectangles.value.length
const canCutObject = () => readingTool.value !== 'hand' && !!content.selection.value.length && canEditContent.value
  && canCopySelection() && !actionLocked(actions.cut) && !actionLocked(PDF_COMMANDS.removeContentObject) && (!groupSelected.value || !actionLocked(PDF_COMMANDS.removeContentObjects))
const selectionMode = computed(() => objectMode.value === PDF_SELECT_OBJECT_TOOL ? 'object' : readingTool.value)
function selectionModeAvailable(command: PdfWorkbenchAction): boolean {
  return !!selected.value && canView.value && !modalOpen.value && extensions.value?.isUIVisible('content') !== false
    && (command !== actions.selectObject || canEditContent.value) && !actionLocked(command)
}
const canPasteIntoPage = (): boolean => !actionLocked(PDF_COMMANDS.pasteContentObject)
  && (!actionLocked(PDF_COMMANDS.pasteContentObjects) || !clipboard.hasLocalGroup()) && objectClipboardReady() && !!selected.value && canEditContent.value && !actionLocked(actions.paste) && !formatPainter.value
  && (objectMode.value === null || objectMode.value === PDF_SELECT_OBJECT_TOOL)
  && selectionMode.value !== 'hand' && !annotationMode.value && !drawingLink.value && !redactionDrawing.value && !formDesignActive.value
const clipboard = usePdfClipboard({
  pdf: () => props.pdf, studio: () => props.studio, page: () => selected.value, selection: () => selectedObject.value,
  selectionGroup: () => content.selection.value, selectGroup: ids => { text.clear(); content.selectGroup(ids) },
  editable: () => canEditContent.value, visible: clipboardVisible, browser: () => root.value?.ownerDocument.defaultView,
  canCopy: () => clipboardVisible() && canCopySelection(),
  sourceAllowed: (pdf, studio, multiple) => pdf.can('copy') && !studio.getCommandDisabledReasons(actions.copy, pdf.getId()).length
    && !studio.getCommandDisabledReasons(PDF_COMMANDS.copyContentObject, pdf.getId()).length
    && (!multiple || !studio.getCommandDisabledReasons(PDF_COMMANDS.copyContentObjects, pdf.getId()).length),
  canCut: () => clipboardVisible() && canCutObject(), canPaste: () => clipboardVisible() && canPasteIntoPage(),
  removed: () => { content.select('', false) }, select: id => { text.clear(); content.select(id, false) }, report,
})
type PdfHostInput = { kind: 'copy'; event: ClipboardEvent } | { kind: 'paste'; content: PdfBrowserClipboardContent } | { kind: 'follow-page-edit' | 'pan-thumbnail' }
  | { kind: 'remove-inspected-object'; generation: number; revision: number; objectId: string }
const hostInputs = new WeakMap<Readonly<PdfWorkbenchActionParams>, PdfHostInput>()
watch([canCopy, canView, recording], ([copy, view, active]) => {
  if (!view || active) resetSourceReplay()
  if (!copy || !view || active) {
    recordingDraft.value = undefined
    recordedSteps.value = []
    modalRestoreFocus.delete('recording')
  }
  if (!copy && isPdfMarker(annotationMode.value)) annotation.stop()
}, { flush: 'sync' })
const canvasInteractionOwner = computed(() => ({ pdf: props.pdf, studio: props.studio, userId: props.studio.currentUserId }))
const redactionReveal = usePdfPanelReveal(() => viewport.value)
const contentPropertyGeneration = ref(0)
const imageCrop = shallowRef<ReturnType<typeof createImageCrop>>()
const cropAvailable = computed(() => canEditContent.value && canCopy.value && !imageBusy.value && !imageRequest.value
  && !actionLocked(PDF_COMMANDS.copyContentObject) && !actionLocked(PDF_COMMANDS.updateContentObject)
  && !actionLocked(actions.cropImage) && !actionLocked(actions.objectProperties))
function createImageCrop(page: PdfPage, object: PdfContentObject, initial: PdfAnnotationBounds, assetId: string) {
  const owner = canvasInteractionOwner.value, version = revision.value, pdf = props.pdf
  const current = (): boolean => imageCrop.value?.load === load && commandHost.current() && canvasInteractionCurrent(owner, version, page.id)
    && contentPanelOpen.value && !annotationPanelOpen.value && !fillMode.value && cropAvailable.value
    && selectedObject.value?.id === object.id && selectedObject.value?.image?.assetId === assetId
  async function load(signal: AbortSignal): Promise<Blob | undefined> {
    if (!current()) return
    const data = await pdf.copyContentObject(page.id, object.id, { signal })
    if (current() && !signal.aborted && data?.object.image?.assetId === assetId) return data.image
  }
  function apply(crop: PdfAnnotationBounds | null): boolean {
    return current() && pdf.cropImage(page.id, object.id, assetId, crop, version, current)
  }
  return { initial, aspect: pdfImageFrameAspect(page, object), load, apply }
}
watch([contentPropertyGeneration, revision, contentPanelOpen, annotationPanelOpen, fillMode, canView, canCopy, canEditContent],
  () => { imageCrop.value = undefined }, { flush: 'sync' })
watch([canvasInteractionOwner, currentId, () => selectedObject.value?.id], () => { contentPropertyGeneration.value++ }, { flush: 'sync' })
function canvasInteractionCurrent(owner: unknown, sourceRevision: number, pageId: string): boolean {
  return owner === canvasInteractionOwner.value && currentId.value === pageId && sourceRevision === revision.value
    && canView.value && !props.studio.isDisposed && !modalOpen.value && props.pdf.getRevision() === sourceRevision
}
function organizerInteractionCurrent(owner: unknown, sourceRevision: number): boolean {
  return organizerOpen.value && !otherModalOpen.value && owner === canvasInteractionOwner.value && commandHost.current()
    && sourceRevision === revision.value && props.pdf.getRevision() === sourceRevision
}
function formInputCurrent(owner: unknown, pageId: string, widgetId: string): boolean {
  return owner === canvasInteractionOwner.value && currentId.value === pageId && activeField.value?.id === widgetId
    && fillMode.value && canFillForms.value && canView.value && !props.studio.isDisposed && !modalOpen.value
}
const handEnabled = () => canView.value && !props.studio.isDisposed && !modalOpen.value && !fillMode.value && !formDesignActive.value && !redactionDrawing.value && !objectMode.value && readingTool.value === 'hand' && !drawingLink.value && !linkDialog.value && !annotationMode.value && !annotationDialog.value
const { grabbing, down: handDown, move: handMove, end: handEnd, leave: handLeave, reset: resetHand } = usePdfHandTool(handEnabled, () => selected.value, () => canvasInteractionOwner.value)
let nextBlankId = 0

function report(reason: unknown): void {
  if (reason instanceof DOMException && reason.name === 'AbortError') return
  error.value = reason instanceof Error ? reason.message : 'PDF 操作失败。'
}

function refresh(pdf: FPdf): void {
  const previousIndex = selectedIndex.value
  try {
    if (!pdf.can('view')) throw new Error('当前用户无权查看此 PDF。')
    pages.value = pdf.getPages()
    outline.value = pdf.getOutline()
    sourceInformation.value = pdf.getInformation().source
    name.value = pdf.getName()
    revision.value = pdf.getRevision()
    canView.value = true
    signingAvailable.value = pdf.canSignCopy()
    canEdit.value = pdf.can('edit')
    canAssemble.value = pdf.can('assemble')
    canAnnotate.value = pdf.can('annotate')
    canFillForms.value = pdf.can('fill')
    canSave.value = pdf.can('save')
    canCopy.value = pdf.can('copy')
    canExport.value = pdf.can('export')
    canPrint.value = pdf.can('print')
    historyEpoch.value++
    if (selectedIndex.value < 0) {
      currentId.value = pages.value[Math.max(0, Math.min(previousIndex, pages.value.length - 1))]?.id ?? ''
      scrollRequest.value++
    }
  } catch (reason) {
    signingAvailable.value = false
    canView.value = canEdit.value = canAssemble.value = canAnnotate.value = canFillForms.value = canSave.value = false
    canCopy.value = canExport.value = canPrint.value = false
    pages.value = []
    outline.value = []
    sourceInformation.value = null
    name.value = ''
    currentId.value = ''
    closeInformation(false)
    report(reason)
  }
}

watch([() => props.pdf, () => props.studio, () => props.studio.currentUserId], ([pdf, studio], previous, cleanup) => {
  error.value = ''
  modalRestoreFocus.clear()
  resetSourceReplay()
  chartRequest.value = undefined
  versionsOpen.value = false
  signatureReportOpen.value = false
  recordingDraft.value = undefined
  recordingOwner = undefined
  recordedSteps.value = []
  const changed = !previous || pdf !== previous[0] || studio !== previous[1]
  if (changed) {
    currentId.value = ''
    zoom.value = studio.pdfEditorEnabled ? 'fit-page' : 'fit-width'
    layout.value = 'continuous'
    editingMode.value = studio.pdfEditorEnabled
    readingTool.value = 'select'
    sidebar.value = studio.pdfEditorEnabled && !studio.pdfMobilePagePanel ? 'thumbnails' : null
    tab.value = studio.pdfEditorEnabled ? 'home' : 'view'
    auxiliaryTab.value = undefined
    organizerOpen.value = false
    pageNumberDialog.value = undefined
    annotationScope.value = 'all'
  }
  refresh(pdf)
  if (changed && canEditContent.value) objectMode.value = PDF_SELECT_OBJECT_TOOL
  let release: ReturnType<FPdf['subscribe']> | undefined
  const signer = officePluginsFor(studio.authority).onServiceChanged(OFFICE_PLATFORM_SERVICES.pdfSigner, () => {
    signingAvailable.value = pdf.canSignCopy()
  })
  try { release = pdf.subscribe(() => refresh(pdf)) }
  catch (reason) { if (canView.value) report(reason) }
  cleanup(() => {
    signer.dispose()
    release?.dispose()
    if (recordingOwner === pdf && pdf.isRecording()) {
      try { pdf.cancelRecording() } catch { /* The document may already have closed. */ }
      recordingOwner = undefined
    }
    recordedSteps.value = []
  })
}, { immediate: true, flush: 'sync' })

watch(viewport, (element, _, cleanup) => {
  if (!element) return
  const measure = () => { viewportSize.value = { width: element.clientWidth, height: element.clientHeight } }
  measure()
  if (typeof ResizeObserver === 'undefined') return
  let frame = 0
  const observer = new ResizeObserver(() => {
    cancelAnimationFrame(frame)
    frame = requestAnimationFrame(measure)
  })
  observer.observe(element)
  cleanup(() => { observer.disconnect(); cancelAnimationFrame(frame) })
}, { flush: 'post' })

watch(root, (element, _, cleanup) => {
  const document = element?.ownerDocument
  if (!document) return
  const change = () => { fullscreen.value = document.fullscreenElement === element }
  document.addEventListener('fullscreenchange', change)
  cleanup(() => document.removeEventListener('fullscreenchange', change))
  change()
}, { flush: 'post' })

watch(tab, name => { if (auxiliaryTab.value !== name) auxiliaryTab.value = undefined })

function openAuxiliary(name: NonNullable<typeof auxiliaryTab.value>): void {
  auxiliaryTab.value = name
  tab.value = name
}

const fullscreenPending = ref(false)
function fullscreenAvailable(): boolean {
  const element = root.value
  if (!element || !canView.value || fullscreenPending.value) return false
  const doc = element.ownerDocument
  return doc.fullscreenElement === element ? typeof doc.exitFullscreen === 'function'
    : doc.fullscreenEnabled && typeof element.requestFullscreen === 'function'
}

function toggleFullscreen(): boolean {
  const element = root.value
  if (!element || !fullscreenAvailable()) return false
  const doc = element.ownerDocument, pdf = props.pdf, studio = props.studio, user = studio.currentUserId
  fullscreenPending.value = true
  try {
    const request = doc.fullscreenElement === element ? doc.exitFullscreen() : element.requestFullscreen()
    void request.catch(reason => {
      if (element === root.value && props.pdf === pdf && props.studio === studio && studio.currentUserId === user && commandHost.current()) report(reason)
    }).finally(() => { fullscreenPending.value = false })
    return true
  } catch (reason) { fullscreenPending.value = false; report(reason); return false }
}

const pageViewport = computed(() => props.studio.pdfEditorEnabled ? PDF_EDITOR_PAGE_VIEWPORT : PDF_READER_PAGE_VIEWPORT)
const continuous = computed(() => layout.value === 'continuous' ? positionPdfPages(pages.value, viewportSize.value, zoom.value, pageViewport.value) : undefined)
const pageSize = computed(() => continuous.value?.frames[selectedIndex.value]
  ?? (selected.value ? pdfPageSize(selected.value, viewportSize.value, zoom.value, pageViewport.value) : { width: 1, height: 1, percentage: 100 }))
const pageLayout = computed(() => continuous.value ?? {
  frames: selected.value ? [{ ...pageSize.value, id: selected.value.id, top: pageViewport.value.padding, index: selectedIndex.value }] : [],
  contentWidth: pageSize.value.width + 2 * pageViewport.value.padding, contentHeight: pageSize.value.height + 2 * pageViewport.value.padding,
})
const mountedPages = computed(() => continuous.value
  ? visiblePdfPages(continuous.value.frames, scrollTop.value, viewportSize.value.height)
  : pageLayout.value.frames)
const visiblePageRegions = computed(() => pdfVisiblePageRegions(mountedPages.value, {
  ...viewportSize.value, top: scrollTop.value, left: scrollLeft.value,
}, pageLayout.value.contentWidth))
const pageVisible = (frame: typeof pageLayout.value.frames[number]) =>
  pdfPageIntersectsViewport(frame, scrollTop.value, viewportSize.value.height)
watch(() => mountedPages.value.filter(pageVisible).flatMap(frame => pages.value[frame.index] ?? []), visible => {
  const previous = visibleTextPages.value
  if (visible.length !== previous.length || visible.some((page, index) => page !== previous[index])) visibleTextPages.value = visible
}, { immediate: true })
const canvasContextPosition = computed(() => objectMode.value === PDF_SELECT_OBJECT_TOOL ? 'contextMenu.drawing' : 'contextMenu.mainArea')
const canvasContextAliases = [PDF_CANVAS_CONTEXT]
const pasteMenu = computed(() => extensions.value?.decorateItems([{ id: 'paste-object', menuId: PDF_MENU_KEYS.canvas[actions.paste],
  title: '粘贴', type: 'button', commandId: actions.paste }], unitId.value)[0])
const addTextMenu = computed(() => {
  const entry: RibbonItem = { id: 'add-text', menuId: PDF_MENU_KEYS.canvas[actions.insertDefaultTextBox], type: 'button',
    title: '添加文字', commandId: actions.insertDefaultTextBox, disabled: !canEditContent.value || actionLocked(actions.insertDefaultTextBox)
      || actionLocked(actions.editTextBox) || actionLocked(actions.insertTextBox) }
  return extensions.value?.decorateItems([entry], unitId.value)[0] ?? entry
})
const thumbnailContextItems = computed(() => extensions.value?.contextGroups(PDF_THUMBNAIL_CONTEXT, unitId.value)
  ?? [])
function decorateThumbnailItems(items: RibbonItem[]): RibbonItem[] {
  return extensions.value?.decorateItems(items, unitId.value) ?? items
}
const canvasContextItems = computed(() => extensions.value?.contextGroups(canvasContextPosition.value, unitId.value, canvasContextAliases)
  ?? [])
function objectContextItems(hit: PdfContentObject): RibbonItem[] {
  if (objectMode.value !== PDF_SELECT_OBJECT_TOOL || !clipboardVisible()) return []
  const object = contentObjects.value.find(candidate => candidate.id === hit.id)
  const index = selectedStack.value.findIndex(slot => slot.layer === 'content' && slot.id === hit.id)
  if (!object || index < 0) return []
  const group = groupSelected.value && content.selection.value.some(item => item.id === hit.id)
  const items = pdfObjectMenuItems(object, { index, count: selectedStack.value.length, unitId: unitId.value, pageId: currentId.value,
    layerBlocked: target => layerBlocked(target, index),
    editable: canEditContent.value, copy: canCopyObject(), imageBusy: imageBusy.value, cropAvailable: cropAvailable.value, locked: actionLocked })
  if (!group) return items
  return items.filter(item => item.commandId === actions.copy || item.commandId === actions.cut || item.commandId === actions.removeObject)
    .map(item => ({ ...item, disabled: item.disabled || (item.commandId === actions.copy ? !canCopySelection()
      : item.commandId === actions.cut ? !canCutObject() : actionLocked(PDF_COMMANDS.removeContentObjects)) }))
}
function visibleObjectMenu(hit: PdfContentObject): RibbonItem[] {
  const items = objectContextItems(hit)
  const layers = items.filter(item => item.commandId === actions.objectForward || item.commandId === actions.objectBackward)
  if (layers.length) {
    const index = items.indexOf(layers[0]!)
    items.splice(index, layers.length, { id: 'pdf.context.arrange', menuId: PDF_MENU_KEYS.canvas.arrange, title: '排列',
      type: 'menu', children: layers, disabled: !!hit.locked || !canEditContent.value })
  }
  return visibleRibbonItems(extensions.value?.decorateItems(items, unitId.value) ?? items)
}
function pdfSearchContext(): RibbonGroup[] {
  const target = content.selection.value[0]
  if (!target) return []
  return [{ id: 'pdf-object-context', title: '对象', items: objectContextItems(target) }]
}
const inlineTableCell = computed(() => {
  const editing = inlineDraft.value, body = editing?.body
  if (body?.kind !== PdfObjectKind.TABLE || !editing) return undefined
  const index = body.cells.findIndex(cell => cell.id === editing.recordId)
  return index >= 0 ? { row: Math.floor(index / body.columnCount), column: index % body.columnCount } : undefined
})
const tableFormatting = computed(() => {
  const object = selectedObject.value
  const editing = inlineDraft.value?.object.id === object?.id ? inlineDraft.value : undefined
  const body = editing?.body ?? object?.body
  if (body?.kind !== PdfObjectKind.TABLE) return undefined
  const record = editing?.recordId ?? selectedTextRecordId()
  const cell = record ? body.cells.find(cell => cell.id === record) : undefined
  return { body, cell }
})
const ribbonColorOwner = computed(() => ({ owner: canvasInteractionOwner.value, page: currentId.value, revision: revision.value,
  object: selectedObject.value?.id, record: inlineDraft.value?.recordId ?? selectedTextRecordId(), selection: inlineText.selection.value }))
const ribbonPrimaryColor = computed(() => workbenchThemeColorTokens(props.studio.workbenchTheme.currentTheme.value)['primary.600'])
const clearInkAvailable = computed(() => {
  void revision.value
  try { return canEditAnnotations.value && props.pdf.canClearInk(currentId.value) } catch { return false }
})
watch(() => [selectedObject.value?.id, selectedObject.value?.kind, inlineDraft.value?.object.id] as const,
  ([id, kind, text], previous) => {
    // pdfs-ui 1.6.3 px._updateContext: text editing takes precedence over table
    // selection; otherwise image/table context activates only for a new object.
    if (text && (text !== previous?.[2] || id !== previous?.[0])) tab.value = 'text'
    else if (id && id !== previous?.[0] && kind === PdfObjectKind.IMAGE) tab.value = 'image'
    else if (id && id !== previous?.[0] && kind === PdfObjectKind.TABLE) tab.value = 'table'
    else if (tab.value === 'text' && !text || tab.value === 'image' && kind !== PdfObjectKind.IMAGE || tab.value === 'table' && kind !== PdfObjectKind.TABLE) tab.value = 'home'
  })
const selectedLinkId = ref<string>()
const selectedCanvasLink = computed(() => selectedLinkId.value ? pageLinks.value.find(link => link.id === selectedLinkId.value) : undefined)
const linkMovable = computed(() => canEditContent.value && !modalOpen.value && !formatPainter.value && !imageBusy.value
  && objectMode.value === PDF_SELECT_OBJECT_TOOL && !actionLocked(actions.moveLink))
watch([canvasInteractionOwner, currentId, objectMode], () => { selectedLinkId.value = undefined }, { flush: 'sync' })
watch([selectedCanvasLink, linkMovable, selectedObject], ([link, movable, object]) => {
  if (!link || !movable || object) selectedLinkId.value = undefined
}, { flush: 'sync' })
function selectCanvasLink(id: string): boolean {
  const owner = canvasInteractionOwner.value, page = currentId.value, before = revision.value
  if (!linkMovable.value || !selectCanvasObject('', false) || !linkMovable.value
    || !canvasInteractionCurrent(owner, before, page) || !pageLinks.value.some(link => link.id === id)) return false
  selectedLinkId.value = id
  return true
}
function applyCanvasLink(id: string, at: Pick<PdfRectangle, 'x' | 'y'>, before: number, owner: unknown, pageId: string): boolean {
  return canvasInteractionCurrent(owner, before, pageId) && selectedCanvasLink.value?.id === id && linkMovable.value
    && execute(actions.moveLink, { pageId, value: id, at: [at.x, at.y] })
}
const activeCanvasTools = computed(() => ({
  selectedLinkId: selectedLinkId.value, linkMovable: linkMovable.value,
  highlights: findRectangles.value, links: pageLinks.value, pageNumber: linkedPageNumber, followDisabled: linkFollowDisabled,
  drawingRegion: redactionDrawing.value ? 'redact' as const : drawingLink.value ? 'link' as const : designDrawing.value ? 'form' as const : undefined,
  selectionRegion: linkDialog.value?.rectangle, editableLinks: canEditContent.value,
  updateLink: canEditContent.value && !actionLocked(actions.editLink), removeLink: canEditContent.value && !actionLocked(actions.removeLink),
  redactionMarks: pageRedactions.value, selectedRedaction: selectedRedactionMark.value?.region, textSelection: textRectangles.value,
  replaceTextSelection: canEditContent.value && !modalOpen.value && !actionLocked(actions.replaceSelection),
  startText: textReady.value && !drawingLink.value && !linkDialog.value && !annotationDialog.value && !annotationTool.value && !objectMode.value
    && readingTool.value === 'select' ? text.start : undefined,
  markerKind: isPdfMarker(annotationMode.value) ? annotationMode.value : undefined,
  markingText: isPdfMarker(annotationMode.value), annotationTool: annotationDialog.value ? undefined : annotationTool.value, annotationStyle: annotationStyle.value,
  annotations: showAnnotations.value ? annotations.value : [], selectedAnnotation: showAnnotations.value ? selectedAnnotation.value : undefined,
  editableAnnotations: canEditAnnotations.value && showAnnotations.value, stampMovable: stampMovable.value && !actionLocked(actions.moveStamp),
  annotationTransformable: stampMovable.value && !fillMode.value && !actionLocked(actions.annotationTransform),
  updateAnnotation: canEditAnnotations.value && !actionLocked(actions.editAnnotation),
  removeAnnotation: canEditAnnotations.value && !actionLocked(actions.removeAnnotation),
  designingFields: formDesignActive.value, filling: fillMode.value || formDesignActive.value && !designDrawing.value, formFields: fillMode.value || formDesignActive.value ? pageFormFields.value : undefined,
  activeFieldId: fillMode.value ? activeField.value?.id : designSelection.value?.id, fieldFrames: designFrames.value,
  transformLocked: !canEditContent.value || actionLocked(PDF_COMMANDS.updateContentObject),
  placementSpec: placementSpec.value, verticalText: textWritingMode.value === 'vertical-rl', objectTool: imageBusy.value ? undefined : objectMode.value, paintingFormat: !!formatPainter.value,
  objects: inlineDraft.value?.body ? contentObjects.value.map(object => object.id === inlineDraft.value!.object.id
    ? { ...inlineDraft.value!.object, body: inlineDraft.value!.body } : object) : contentObjects.value, selectedObject: inlineDraft.value?.body
    ? { ...inlineDraft.value.object, body: inlineDraft.value.body } : selectedObject.value,
  objectSelection: content.selection.value, selectedCell: inlineTableCell.value ?? content.selectedCell.value,
  objectContextItems: visibleObjectMenu, addTextMenu: addTextMenu.value, pasteObject: canPasteIntoPage() && !pasteMenu.value?.hidden, pasteMenu: pasteMenu.value,
  contextItems: modalOpen.value ? undefined : canvasContextItems.value,
}))
function canvasTools(pageId: string) {
  if (pageId === currentId.value) return activeCanvasTools.value
  if (!canView.value || modalOpen.value) return {}
  void revision.value
  try {
    return {
      ...activeCanvasTools.value, highlights: [], textSelection: [], selectionRegion: undefined,
      selectedAnnotation: undefined, selectedLinkId: undefined, selectedObject: undefined, objectSelection: undefined, selectedCell: undefined, selectedRedaction: undefined,
      activeFieldId: undefined, fieldFrames: [],
      links: props.pdf.getLinks(pageId), annotations: showAnnotations.value ? props.pdf.getAnnotations(pageId) : [],
      objects: props.pdf.getContentObjects(pageId), formFields: formFields.value.filter(field => field.pageId === pageId),
      redactionMarks: redactionMarks.value.filter(mark => mark.pageId === pageId).map(mark => mark.region),
      startText: text.readyOnPage(pageId) && !drawingLink.value && !annotationTool.value && !objectMode.value
        && readingTool.value === 'select' ? text.start : undefined,
      objectContextItems: undefined, addTextMenu: undefined, replaceTextSelection: false,
    }
  } catch { return {} }
}

// Flush the selected page's input/session owners before the same pointer gesture
// enters the neighbor Canvas. Failed IME commits leave the original page active.
async function activateCanvasPage(pageId: string): Promise<boolean> {
  if (pageId === currentId.value) return !modalOpen.value && canView.value
  if (handEnabled() || modalOpen.value || actionLocked(actions.goToPage)) return false
  const pdf = props.pdf, studio = props.studio, userId = studio.currentUserId
  if (!execute(actions.goToPage, { pageId, preserveScroll: true })) return false
  const acceptedRevision = revision.value
  await nextTick()
  return props.pdf === pdf && props.studio === studio && !studio.isDisposed && studio.currentUserId === userId
    && currentId.value === pageId && revision.value === acceptedRevision && pdf.getRevision() === acceptedRevision && commandHost.current() && !modalOpen.value
}

function setScrollTop(top: number, left?: number): void {
  const element = viewport.value
  if (!element) return
  const previous = element.scrollTop
  const previousLeft = element.scrollLeft
  element.scrollTo({ top, ...(left === undefined ? {} : { left }) })
  scrollTop.value = element.scrollTop
  scrollLeft.value = element.scrollLeft
  if (previous !== element.scrollTop || previousLeft !== element.scrollLeft) controlledScrollTop = element.scrollTop
}

watch([pageLayout, viewportSize, canvasInteractionOwner, zoom, currentId, scrollRequest],
  ([next, size, owner, scale, active, request], [previous, oldSize, oldOwner, oldScale, oldActive, oldRequest]) => {
  if (owner !== oldOwner || request !== oldRequest) return
  if (restoreWheelAnchor(next)) return
  if (scale !== oldScale && active === oldActive) {
    const position = restorePdfZoom(previous.frames, next.frames, active, scrollTop.value, scrollLeft.value, props.studio.pdfEditorEnabled)
    if (position) { setScrollTop(position.top, position.left); return }
  }
  if (previous === next && size === oldSize) return
  const top = restorePdfScroll(previous.frames, next.frames, scrollTop.value, oldSize.height, size.height)
  if (top === undefined) return
  const from = previous.frames[pdfPageIndexAt(previous.frames, pdfReadingPosition(scrollTop.value, oldSize.height))]
  const to = from && next.frames.find(frame => frame.id === from.id)
  const left = from && to && (previous.contentWidth !== next.contentWidth || oldSize.width !== size.width || from.width !== to.width)
    ? restorePdfScrollLeft(from, to, scrollLeft.value, previous.contentWidth, next.contentWidth, oldSize.width, size.width) : undefined
  setScrollTop(top, left)
}, { flush: 'post' })

watch([layout, scrollRequest], () => {
  const frame = continuous.value?.frames[selectedIndex.value]
  setScrollTop(frame ? Math.max(0, frame.top - pageViewport.value.padding) : 0, frame ? undefined : 0)
}, { flush: 'post' })

function updateScroll(previousTop = scrollTop.value): void {
  const element = viewport.value
  if (!element) return
  scrollTop.value = element.scrollTop
  scrollLeft.value = element.scrollLeft
  const controlled = controlledScrollTop === element.scrollTop
  controlledScrollTop = undefined
  if (controlled || !continuous.value || grabbing.value || modalOpen.value || thumbnailZoomPreview.value || wheelPreview.value || touchPreview.value) return
  if (deferStatusScroll(() => updateScroll(previousTop))) return
  const activeAt = (frames: typeof pageLayout.value.frames, top: number) => props.studio.pdfEditorEnabled
    ? pdfActivePageIndex(frames, top, { width: element.clientWidth, height: element.clientHeight }, selectedIndex.value, pageViewport.value.padding)
    : pdfPageIndexAt(frames, pdfReadingPosition(top, element.clientHeight))
  const index = activeAt(continuous.value.frames, element.scrollTop)
  const page = pages.value[index]
  if (!page || page.id === currentId.value) return
  const owner = canvasInteractionOwner.value, previous = currentId.value, request = scrollRequest.value
  if ((actionLocked(actions.goToPage) || !execute(actions.goToPage, { pageId: page.id, preserveScroll: true }))
    && owner === canvasInteractionOwner.value && previous === currentId.value && viewport.value === element && request === scrollRequest.value) {
    const frames = continuous.value?.frames
    const active = frames?.[selectedIndex.value]
    if (frames && active) {
      const previousPage = frames[activeAt(frames, previousTop)]
      setScrollTop(previousPage?.id === active.id ? previousTop : Math.max(0, active.top - pageViewport.value.padding))
    }
  }
}

let scrollFrame: number | undefined
let scrollWindow: Window | null | undefined
function onScroll(): void {
  if (scrollFrame !== undefined) return
  const owner = viewport.value?.ownerDocument.defaultView
  if (!owner) { updateScroll(); return }
  scrollWindow = owner
  scrollFrame = owner.requestAnimationFrame(() => {
    scrollFrame = undefined
    scrollWindow = undefined
    updateScroll()
  })
}
function cancelScrollFrame(): void {
  if (scrollFrame !== undefined) scrollWindow?.cancelAnimationFrame(scrollFrame)
  scrollFrame = undefined
  scrollWindow = undefined
}
watch(canvasInteractionOwner, cancelScrollFrame, { flush: 'sync' })
onBeforeUnmount(cancelScrollFrame)

watch(grabbing, (active, previous) => { if (previous && !active) onScroll() }, { flush: 'post' })

function activePaper(): HTMLElement | null | undefined {
  return viewport.value?.querySelector<HTMLElement>('[data-pdf-current-page="true"] .pdf-page-canvas')
}

function focus(): void { (viewport.value ?? root.value)?.focus({ preventScroll: true }) }

function pick(id: string, completeForm = true, scroll = true): boolean {
  if (!props.pdf.can('view') || !pages.value.some(page => page.id === id)) return false
  if (id !== currentId.value) {
    const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
    if (completeForm && !prepareCurrentInput()) return false
    if (props.pdf !== pdf || props.studio !== studio || studio.isDisposed || studio.currentUserId !== user
      || !canView.value || !pages.value.some(page => page.id === id)) return false
    currentId.value = id
    retargetLink()
  } else if (!continuous.value) return true
  if (scroll) scrollRequest.value++
  return true
}

function navigate(index: number): boolean {
  const page = pages.value[index]
  return !!page && pick(page.id)
}

const thumbnailZoomPreview = shallowRef<symbol>()
function beginThumbnailZoom(pageId: string): PdfThumbnailZoomSession | undefined {
  const owner = canvasInteractionOwner.value, before = revision.value, view = viewport.value, mode = layout.value
  let expected = zoom.value
  const current = () => canvasInteractionOwner.value === owner && currentId.value === pageId && commandHost.current()
    && revision.value === before && props.pdf.getRevision() === before && viewport.value === view && layout.value === mode
    && zoom.value === expected && canView.value && !modalOpen.value && !actionLocked(actions.setZoom)
  if (!view || !current()) return
  const page = pageSize.value, gesture = Symbol()
  return { preview(active) {
    if (active) thumbnailZoomPreview.value = gesture
    else if (thumbnailZoomPreview.value === gesture) thumbnailZoomPreview.value = undefined
  }, page: { width: page.width, height: page.height }, viewport: { width: view.clientWidth, height: view.clientHeight },
    start: typeof expected === 'number' ? expected : page.percentage, current,
    apply(percentage) {
      if (!current() || !execute(actions.setZoom, { pageId, zoom: percentage })) return false
      expected = percentage
      return current()
    } }
}

function selectThumbnailPage(id: string, fit = true): boolean {
  const page = pages.value.find(candidate => candidate.id === id)
  if (!page) return false
  if (!fit || !viewport.value || actionLocked(actions.setZoom)) return execute(actions.goToPage, { pageId: id })
  const sideways = page.rotation % 180 !== 0
  const percentage = pdfThumbnailFitPercent({ width: (sideways ? page.height : page.width) / .75, height: (sideways ? page.width : page.height) / .75 }, viewportSize.value)
  return navigateThumbnailRegion(id, 0, 0, percentage / 100)
}
function navigateThumbnailRegion(id: string, x: number, y: number, scale: number | null = null): boolean {
  const page = pages.value.find(candidate => candidate.id === id)
  if (!page) return false
  const [left, top] = page.rotation === 90 ? [y, x] : page.rotation === 180 ? [1 - x, y] : page.rotation === 270 ? [1 - y, 1 - x] : [x, 1 - y]
  return execute(actions.goToPage, { pageId: id, destination: { kind: 'xyz', left, top, zoom: scale } }, scale === null ? { kind: 'pan-thumbnail' } : undefined)
}

let paintNavigation: AbortController | undefined
function cancelPaintNavigation() {
  const pending = paintNavigation
  paintNavigation = undefined
  pending?.abort()
}
onBeforeUnmount(cancelPaintNavigation)
watch([() => props.pdf, () => props.studio, () => props.studio.currentUserId, revision, zoom, layout, currentId, scrollRequest],
  cancelPaintNavigation, { flush: 'sync' })

function navigateDestination(targetPage: PdfPage, destination: PdfDestination, inset = pageViewport.value.padding,
  paint?: readonly [number, number, number, number]): boolean {
  const originalPdf = props.pdf, originalStudio = props.studio, originalUser = originalStudio.currentUserId
  const sourcePage = currentId.value, sourceRequest = scrollRequest.value, sourceLayout = layout.value
  if (!paint && !prepareCurrentInput()) return false
  if (actionLocked(actions.goToPage) || !commandHost.current() || !props.pdf.can('view')) return false
  if (props.pdf !== originalPdf || props.studio !== originalStudio || originalStudio.currentUserId !== originalUser || originalStudio.isDisposed
    || currentId.value !== sourcePage || scrollRequest.value !== sourceRequest || layout.value !== sourceLayout) return false
  const pdf = props.pdf, studio = props.studio, userId = studio.currentUserId, before = revision.value
  const element = viewport.value
  const page = pages.value.find(entry => entry.id === targetPage.id)
  if (!element || !page) return false
  if (!paint) cancelPaintNavigation()
  const padding = pageViewport.value.padding
  if (isPaintDestination(destination) && !paint) {
    if (actionLocked(actions.setZoom) || actionLocked(PDF_COMMANDS.paintedBounds)) return false
    const task = new AbortController(), validHost = commandHost.capture(), startZoom = zoom.value
    const top = element.scrollTop, left = element.scrollLeft, width = element.clientWidth, height = element.clientHeight
    const formDraft = form.draft.value, field = form.selected.value?.id
    const properties = contentProperties.value
    paintNavigation = task
    const live = () => paintNavigation === task && !task.signal.aborted && validHost() && commandHost.current()
      && props.pdf === pdf && props.studio === studio && !studio.isDisposed && studio.currentUserId === userId
      && revision.value === before && pdf.getRevision() === before && currentId.value === sourcePage
      && zoom.value === startZoom && layout.value === sourceLayout && scrollRequest.value === sourceRequest
      && viewport.value === element && element.isConnected && element.scrollTop === top && element.scrollLeft === left
      && element.clientWidth === width && element.clientHeight === height
      && form.draft.value === formDraft && form.selected.value?.id === field && !form.composing.value
      && contentProperties.value === properties && !properties?.hasPendingDraft()
      && !modalOpen.value && !actionLocked(actions.goToPage) && !actionLocked(actions.setZoom) && pdf.can('view')
      && paintNavigation === task && validHost() && pdf.getRevision() === before
    void pdf.getPaintedBounds(page.id, { signal: task.signal }).then(box => {
      if (!live()) return
      paintNavigation = undefined
      // Empty pages have no fitted region. Keep the user's scale and just navigate.
      if (!box) { pick(page.id, false, true); return }
      navigateDestination(page, destination, inset, box)
    }, reason => {
      if (live()) error.value = reason instanceof Error ? reason.message : '无法读取目标页内容范围。'
    }).finally(() => { if (paintNavigation === task) paintNavigation = undefined })
    return true
  }
  const view = pdfDestinationView(destination, page, viewportSize.value, padding, paint)
  const paper = activePaper()?.getBoundingClientRect(), viewportBox = element.getBoundingClientRect()
  const oldScale = selected.value ? pageSize.value.width / (selected.value.rotation % 180 ? selected.value.height : selected.value.width) : 1
  const preservedX = paper ? (viewportBox.left + padding - paper.left) / oldScale : 0
  const preservedY = paper ? (viewportBox.top + padding - paper.top) / oldScale : 0
  if (view.zoom !== undefined && !execute(actions.setZoom, { zoom: view.zoom })) return false
  if (props.pdf !== pdf || props.studio !== studio || studio.currentUserId !== userId || revision.value !== before || !commandHost.current()
    || currentId.value !== sourcePage || scrollRequest.value !== sourceRequest || layout.value !== sourceLayout || modalOpen.value
    || pdf.getRevision() !== before || view.zoom !== undefined && zoom.value !== view.zoom) return false
  if (actionLocked(actions.goToPage) || !pick(page.id, false, false)) return false
  scrollRequest.value++
  const request = scrollRequest.value, expectedZoom = zoom.value, expectedLayout = layout.value
  void nextTick(() => {
    if (props.pdf !== pdf || props.studio !== studio || studio.isDisposed || studio.currentUserId !== userId
      || revision.value !== before || scrollRequest.value !== request || currentId.value !== page.id
      || zoom.value !== expectedZoom || layout.value !== expectedLayout || viewport.value !== element
      || !element.isConnected || modalOpen.value || !commandHost.current() || pdf.getRevision() !== before) return
    const target = activePaper()?.getBoundingClientRect()
    if (!target) return
    const bounds = element.getBoundingClientRect(), scale = target.width / (page.rotation % 180 ? page.height : page.width)
    const surplus = pdfFitSurplus(destination, page.rotation, target, { width: element.clientWidth, height: element.clientHeight }, padding, paint)
    const left = element.scrollLeft + target.left - bounds.left - inset
      + (view.x === null ? preservedX * scale : Math.max(0, Math.min(1, view.x)) * target.width)
    const top = element.scrollTop + target.top - bounds.top - inset
      + (view.y === null ? preservedY * scale : Math.max(0, Math.min(1, view.y)) * target.height)
    setScrollTop(Math.max(0, top - surplus.y), Math.max(0, left - surplus.x))
  })
  return true
}

function linkedPageNumber(id: string): number | undefined {
  const index = pages.value.findIndex(page => page.id === id)
  return index < 0 ? undefined : index + 1
}

function linkFollowDisabled(target: PdfLinkTarget): boolean {
  if (!canView.value || actionLocked(PDF_COMMANDS.followLink)) return true
  if (target.kind !== 'page') return false
  const dest = target.destination
  return actionLocked(actions.goToPage) || !!dest && isPaintDestination(dest) && actionLocked(PDF_COMMANDS.paintedBounds) || !!dest && (dest.kind !== 'xyz' || dest.zoom !== null) && actionLocked(actions.setZoom)
}

function followLink(linkId: string, event: MouseEvent, pageId = currentId.value): void {
  const owner = canvasInteractionOwner.value, pdf = props.pdf, before = revision.value
  const stable = commandHost.capture()
  const current = () => owner === canvasInteractionOwner.value && commandHost.current() && stable() && !modalOpen.value
    && !drawingLink.value && !annotationMode.value && !fillMode.value && !formDesignActive.value && !redactionDrawing.value && !objectMode.value
    && pdf.getRevision() === before && revision.value === before && !actionLocked(PDF_COMMANDS.followLink) && pdf.can('view')
  try {
    if (!event.isTrusted || !pageId || !current()) return
    const target = pdf.followLink(pageId, linkId)
    if (!target || !current() || linkFollowDisabled(target)) return
    if (target.kind === 'page') { if (execute(actions.goToPage, { pageId: target.pageId, destination: target.destination })) focus(); return }
    const url = new URL(target.url)
    if (['https:', 'http:', 'mailto:', 'tel:'].includes(url.protocol)) root.value?.ownerDocument.defaultView?.open(url.href, '_blank', 'noopener,noreferrer')
  } catch (reason) { report(reason) }
}

function revealPageRectangles(rectangles: readonly PdfRectangle[]): void {
  const element = viewport.value, paper = activePaper()
  if (!element || !paper) return
  const viewportBox = element.getBoundingClientRect()
  const delta = pdfRangeScrollDelta(paper.getBoundingClientRect(), {
    left: viewportBox.left + element.clientLeft, top: viewportBox.top + element.clientTop,
    width: element.clientWidth, height: element.clientHeight,
  }, rectangles)
  if (delta.left || delta.top) setScrollTop(element.scrollTop + delta.top, element.scrollLeft + delta.left)
}

watch([findRectangles, findSelectionRequest], ([rectangles]) => {
  if (rectangles?.length) revealPageRectangles(rectangles)
}, { flush: 'post' })

function scrollBoundsIntoView([x, y, right, bottom]: readonly [number, number, number, number]): void {
  revealPageRectangles([{ x, y, width: right - x, height: bottom - y }])
}

// A revision elsewhere recreates field and annotation DTOs; it must not pull a
// reader back to a selection that has not moved.
watch([currentId, () => selectedAnnotation.value?.id, () => selectedAnnotation.value?.bounds.join(',')], () => {
  if (selectedAnnotation.value) scrollBoundsIntoView(selectedAnnotation.value.bounds)
}, { flush: 'post' })
watch([currentId, () => activeField.value?.id, () => activeField.value?.bounds.join(','), fieldFocusRequest], () => {
  if (activeField.value?.pageId === currentId.value) scrollBoundsIntoView(activeField.value.bounds)
}, { flush: 'post' })

function openFind(available: () => boolean = () => true): boolean {
  const owner = canvasInteractionOwner.value, page = currentId.value
  const current = () => owner === canvasInteractionOwner.value && page === currentId.value && !modalOpen.value && canSearch.value && available()
  if (!current() || !prepareCurrentInput() || !current()) return false
  if (fillMode.value && (!form.stop(true) || !current())) return false
  formDesign.stop()
  redactions.stopDrawing()
  content.stop()
  findOpen.value = true
  focusFindQuery()
  return true
}

function focusFindQuery(): void {
  void nextTick(captureWorkbenchActionFocus(() => { if (findOpen.value && canSearch.value) findBar.value?.focus() }))
}

function openReplace(): boolean {
  if (!openFind(() => canEditContent.value && !actionLocked(actions.replace))) return false
  replaceOpen.value = true
  return true
}

function closeFind(): void {
  findOpen.value = false
  void nextTick(captureWorkbenchActionFocus(() => { if (!inlineDraft.value) focus() }))
}

function setZoom(value: unknown): boolean {
  if (value === 'fit-page' || value === 'fit-width') zoom.value = value
  else if (typeof value === 'number' && Number.isFinite(value)) zoom.value = Math.max(10, Math.min(400, value))
  else return false
  return true
}

let wheelPageAt = -Infinity
const wheelPreview = ref(false)
const touchPreview = ref(false)
const statusZoomSession = computed(() => [canvasInteractionOwner.value, currentId.value, revision.value, scrollRequest.value,
  viewport.value, layout.value, canView.value, modalOpen.value, extensions.value?.isUIVisible('footer')])
const { preview: statusZoomPreview, change: changeStatusZoom, deferScroll: deferStatusScroll } =
  usePdfStatusZoom(() => zoom.value, () => statusZoomSession.value)
const touchPages = shallowRef<Array<{ cancelTouchInteraction(): void; touchEditAt(event: PointerEvent): boolean }>>([])
interface PdfWheelGesture {
  element: HTMLElement
  window: Window
  published: PdfZoom
  percent: number
  clientX: number
  clientY: number
  frame?: number
  timer?: number
}
interface PdfWheelAnchor {
  element: HTMLElement
  percent: number
  pageId: string
  index: number
  clientX: number
  clientY: number
  x: number
  y: number
}
let wheelGesture: PdfWheelGesture | undefined
let wheelAnchor: PdfWheelAnchor | undefined

function restoreWheelAnchor(next: typeof pageLayout.value): boolean {
  const anchor = wheelAnchor
  wheelAnchor = undefined
  const element = viewport.value
  if (!anchor || element !== anchor.element || zoom.value !== anchor.percent) return false
  const frame = next.frames[continuous.value ? anchor.index : 0]
  const host = element.querySelector(continuous.value ? '.pdf-page-strip' : '.pdf-page-layout')
  if (frame?.id !== anchor.pageId || !host) return false
  const bounds = host.getBoundingClientRect()
  if (bounds.width <= 0 || bounds.height <= 0) return false
  // Frame positions are available even if the zoom moves the page outside the
  // currently mounted window. The same scroll update remounts the anchored page.
  const left = bounds.left + (bounds.width - frame.width) / 2 + anchor.x * frame.width
  const top = bounds.top + frame.top + anchor.y * frame.height
  setScrollTop(element.scrollTop + top - anchor.clientY, element.scrollLeft + left - anchor.clientX)
  return true
}

function publishWheelZoom(gesture: PdfWheelGesture, preview: boolean): boolean {
  const { element, percent, clientX, clientY } = gesture
  if (viewport.value !== element || element.ownerDocument.defaultView !== gesture.window
    || element.ownerDocument.visibilityState === 'hidden' || !commandHost.current() || modalOpen.value
    || zoom.value !== gesture.published || actionLocked(actions.setZoom)) return false
  if (percent === gesture.published) return true
  const candidates = element.querySelectorAll<HTMLElement>('[data-pdf-page-id] .pdf-page-canvas')
  const paper = Array.from(candidates).find(node => {
    const rect = node.getBoundingClientRect()
    return clientX >= rect.left && clientX <= rect.right && clientY >= rect.top && clientY <= rect.bottom
  }) ?? activePaper()
  const bounds = paper?.getBoundingClientRect()
  const id = paper?.closest<HTMLElement>('[data-pdf-page-id]')?.dataset.pdfPageId
  const frame = mountedPages.value.find(page => page.id === id)
  const anchor = frame && bounds && bounds.width > 0 && bounds.height > 0 ? {
    element, percent, pageId: frame.id, index: frame.index, clientX, clientY,
    x: (clientX - bounds.left) / bounds.width, y: (clientY - bounds.top) / bounds.height,
  } : undefined
  wheelAnchor = anchor
  wheelPreview.value = preview
  if (!execute(actions.setZoom, { zoom: percent }) || zoom.value !== percent) {
    if (wheelAnchor === anchor) wheelAnchor = undefined
    return false
  }
  gesture.published = percent
  return true
}

function finishWheel(flush = false): void {
  const gesture = wheelGesture
  wheelGesture = undefined
  if (gesture?.frame !== undefined) gesture.window.cancelAnimationFrame(gesture.frame)
  if (gesture?.timer !== undefined) gesture.window.clearTimeout(gesture.timer)
  if (flush) { if (gesture) publishWheelZoom(gesture, false) }
  else wheelAnchor = undefined
  if (!wheelGesture) wheelPreview.value = false
}
watch([canvasInteractionOwner, currentId, layout, modalOpen, revision, canView, viewport], () => {
  finishWheel()
  wheelPageAt = -Infinity
}, { flush: 'sync' })
watch(viewport, (element, _, onCleanup) => {
  const document = element?.ownerDocument, window = document?.defaultView
  if (!document || !window) return
  const flush = () => finishWheel(true)
  const cancel = () => finishWheel()
  const visibility = () => { if (document.visibilityState === 'hidden') cancel() }
  document.addEventListener('pointerdown', flush, true)
  document.addEventListener('visibilitychange', visibility)
  window.addEventListener('blur', flush)
  window.addEventListener('pagehide', cancel)
  onCleanup(() => {
    document.removeEventListener('pointerdown', flush, true)
    document.removeEventListener('visibilitychange', visibility)
    window.removeEventListener('blur', flush)
    window.removeEventListener('pagehide', cancel)
  })
})
onBeforeUnmount(() => finishWheel())

watch([viewport, canvasInteractionOwner], ([element], _, cleanup) => {
  if (!element?.ownerDocument.defaultView || !props.studio.pdfMobileNavigation) return
  const reader = !props.studio.pdfEditorEnabled
  const navigation = bindPdfTouchNavigation(element, {
    reader,
    enabled: () => element === viewport.value && commandHost.current() && canView.value && !modalOpen.value
      && !thumbnailZoomPreview.value && !props.studio.isDisposed,
    editing: (target, event) => {
      if (!target.closest('.pdf-page-canvas')) return false
      return !!formatPainter.value || touchPages.value.some(page => page.touchEditAt(event))
    },
    cancelEdit: () => {
      resetHand()
      for (const page of touchPages.value) page.cancelTouchInteraction()
    },
    zoom: () => typeof zoom.value === 'number' ? zoom.value : pageSize.value.percentage,
    preview: active => { touchPreview.value = active },
    commit: (id, x, y, end) => {
      const frame = mountedPages.value.find(page => page.id === id)
      if (!frame || actionLocked(actions.setZoom)) return
      const anchor = { element, percent: end.percent, pageId: id, index: frame.index, clientX: end.x, clientY: end.y, x, y }
      wheelAnchor = anchor
      if (zoom.value === end.percent) { restoreWheelAnchor(pageLayout.value); return }
      if (!execute(actions.setZoom, { zoom: end.percent }) || zoom.value !== end.percent) {
        if (wheelAnchor === anchor) wheelAnchor = undefined
      }
    },
  })
  const invalidate = watch([modalOpen, revision, layout, canView, scrollRequest, viewportSize], () => navigation.cancel(), { flush: 'sync' })
  const interrupt = watch([zoom, currentId], () => { if (touchPreview.value) navigation.cancel() }, { flush: 'sync' })
  cleanup(() => { invalidate(); interrupt(); navigation.dispose() })
})

function onViewportWheel(event: WheelEvent): void {
  if (touchPreview.value) { event.preventDefault(); return }
  const element = viewport.value
  if (!element || event.defaultPrevented || modalOpen.value || !canView.value || !commandHost.current()) return
  if (!event.ctrlKey && !event.metaKey) {
    if (continuous.value) return
    const from = selectedIndex.value, index = pdfWheelPage(from, pages.value.length, event.deltaX, event.deltaY,
      element.scrollTop, element.clientHeight, element.scrollHeight)
    if (index === undefined) return
    const now = Date.now(), elapsed = now - wheelPageAt
    if (elapsed < 180) { wheelPageAt = now; return }
    const page = pages.value[index]!, owner = canvasInteractionOwner.value
    wheelPageAt = now
    if (!execute(actions.goToPage, { pageId: page.id })) return
    wheelPageAt = now
    const acceptedRevision = revision.value, acceptedScroll = scrollRequest.value
    if (index < from) void nextTick(() => {
      if (owner === canvasInteractionOwner.value && viewport.value === element && !continuous.value && currentId.value === page.id
        && scrollRequest.value === acceptedScroll && revision.value === acceptedRevision && commandHost.current()
        && !modalOpen.value && props.pdf.getRevision() === acceptedRevision)
        setScrollTop(element.scrollHeight)
    })
    return
  }
  event.preventDefault(); event.stopPropagation()
  if (actionLocked(actions.setZoom)) return
  const window = element.ownerDocument.defaultView
  if (!window) return
  if (wheelGesture && (wheelGesture.published !== zoom.value || wheelGesture.element !== element)) finishWheel()
  const current = wheelGesture?.percent ?? (typeof zoom.value === 'number' ? zoom.value : pageSize.value.percentage)
  const percent = pdfWheelPercent(current, event)
  if (!wheelGesture && percent === current) return
  const gesture: PdfWheelGesture = wheelGesture ?? { element, window, published: zoom.value, percent, clientX: event.clientX, clientY: event.clientY }
  wheelGesture = gesture
  gesture.percent = percent
  gesture.clientX = event.clientX
  gesture.clientY = event.clientY
  if (gesture.timer !== undefined) window.clearTimeout(gesture.timer)
  gesture.timer = window.setTimeout(() => { if (wheelGesture === gesture) finishWheel(true) }, 180)
  if (gesture.frame !== undefined) return
  gesture.frame = window.requestAnimationFrame(() => {
    gesture.frame = undefined
    if (wheelGesture === gesture && !publishWheelZoom(gesture, true) && wheelGesture === gesture) finishWheel()
  })
}

function stepZoom(step: number): boolean { return execute(actions.setZoom, { zoom: Math.max(PDF_MIN_VIEW_PERCENT, pageSize.value.percentage + step) }) }

function removeInspectedObject(): void {
  const object = selectedObject.value
  if (!object || !contentProperties.value || groupSelected.value) return
  execute(actions.removeObject, { pageId: currentId.value }, {
    kind: 'remove-inspected-object', generation: contentPropertyGeneration.value, revision: revision.value, objectId: object.id,
  })
}

function prepareCurrentInput(removal?: Extract<PdfHostInput, { kind: 'remove-inspected-object' }>): boolean {
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
  const pageId = currentId.value, host = root.value
  const organizer = organizerOpen.value, otherModal = otherModalOpen.value
  const current = () => props.pdf === pdf && props.studio === studio && !studio.isDisposed && studio.currentUserId === user
    && currentId.value === pageId && root.value === host && !!host?.isConnected && canView.value
    && organizerOpen.value === organizer && otherModalOpen.value === otherModal
  return current() && inlineText.commit() && current() && (!fillMode.value || form.commit()) && current()
    && (removal ? !!contentProperties.value && removal.generation === contentPropertyGeneration.value
      && removal.revision === revision.value && removal.objectId === selectedObject.value?.id && !groupSelected.value
      : contentProperties.value?.commitDraft() ?? true) && current()
}

function cancelFormSubmission(): void {
  formSubmitTask?.abort()
  formSubmitTask = undefined
  formSubmitting.value = formSubmitted.value = false
}

watch([() => props.pdf, () => props.studio, () => props.studio.currentUserId, canFillForms], cancelFormSubmission)
onBeforeUnmount(cancelFormSubmission)

function formActionTitle(action: PdfFormAction): string {
  if (action.diagnostic) return pdfFormSubmissionMessage(action.diagnostic)
  const label = action.target ? `向 ${new URL(action.target).host} ${action.format === 'pdf' ? '提交完整 PDF' : '提交表单'}` : action.label
  const message = action.resetAfterSubmission ? `${label}，成功后恢复指定字段默认值` : label
  const destination = action.navigation ? { first: '首页', previous: '上一页', next: '下一页', last: '末页' }[action.navigation]
    : action.navigationPageId ? '指定页' : undefined
  return destination ? `${message}，成功后转到${destination}` : message
}

function followFormAction(action: PdfFormAction, origin: string, pdf: typeof props.pdf, user: typeof props.studio.currentUserId) {
  const target = action.navigationPageId
  if (!target || target === origin || origin !== currentId.value || props.pdf !== pdf || props.studio.currentUserId !== user
    || !canView.value || !canFillForms.value || modalOpen.value || actionLocked(actions.goToPage)) return
  const current = formActions.value.find(candidate => candidate.id === action.id)
  if (current?.pageId === action.pageId && current.navigationPageId === target && !current.diagnostic) {
    execute(actions.goToPage, { pageId: target })
  }
}

function canResetAction(id: string): boolean {
  try { return props.pdf.canResetFormByAction(id) } catch { return false }
}

function formActionDisabled(action: PdfFormAction): boolean {
  if (action.actionType === 'ResetForm') return !!action.diagnostic || !canFillForms.value || !canResetAction(action.id)
    || formSubmitting.value || fieldComposing.value || actionLocked(actions.resetFields)
  return !!action.diagnostic || !canFillForms.value || formSubmitting.value || fieldComposing.value || actionLocked(actions.submitForm)
    || action.format === 'pdf' && (!canExport.value || actionLocked(PDF_COMMANDS.export))
}

function formActionGeometry(action: PdfFormAction) {
  const [left, top, right, bottom] = action.bounds
  return { left: `${100 * left}%`, top: `${100 * top}%`, width: `${100 * (right - left)}%`, height: `${100 * (bottom - top)}%` }
}

function activateFormWidget(action: PdfFormAction, event: MouseEvent) {
  const pageId = action.pageId
  if (pageId !== currentId.value || !fillMode.value || formActionDisabled(action)) return
  if (action.actionType === 'ResetForm') return execute(actions.resetFields, { pageId, value: action.id })
  if (!action.requiresCoordinates) return execute(actions.submitForm, { pageId, value: action.id })
  if (!event.detail || !(event.currentTarget instanceof HTMLElement)) {
    error.value = pdfFormSubmissionMessage('missingCoordinates')
    return
  }
  const box = event.currentTarget.getBoundingClientRect()
  const x = event.clientX - box.left, y = event.clientY - box.top
  if (x < 0 || x >= box.width || y < 0 || y >= box.height) return
  return execute(actions.submitForm, { pageId, value: action.id, widgetPoint: [Math.floor(x), Math.floor(y)] })
}

function submitForm(actionId: string, pageId?: string, widgetPoint?: readonly [number, number]): boolean {
  const permitted = () => {
    const action = submitActions.value.find(entry => entry.id === actionId)
    return !!action && (pageId === undefined || action.pageId === pageId) && !formActionDisabled(action)
  }
  if (!prepareTool(actions.submitForm, permitted)) return false
  const action = submitActions.value.find(entry => entry.id === actionId)
  if (!action) return false
  const origin = currentId.value, pdf = props.pdf, user = props.studio.currentUserId
  const owner = new AbortController()
  formSubmitTask = owner
  formSubmitting.value = true
  formSubmitted.value = false
  error.value = ''
  void props.pdf.submitFormAsync(actionId, { signal: owner.signal, widgetPoint }).then(result => {
    if (formSubmitTask !== owner || !result || owner.signal.aborted) return
    if (result.status !== undefined && !(result.status >= 200 && result.status < 300)) {
      error.value = `表单提交失败（HTTP ${result.status}）`
      return
    }
    formSubmitted.value = true
    followFormAction(action, origin, pdf, user)
  }).catch(reason => { if (formSubmitTask === owner) report(reason) }).finally(() => {
    if (formSubmitTask === owner) { formSubmitTask = undefined; formSubmitting.value = false }
  })
  return true
}

function requestObjectEditor(id: string, point?: { x: number; y: number }): boolean {
  const object = contentObjects.value.find(candidate => pdfObjectInteractive(candidate) && candidate.id === id)
  if (!object) return false
  return execute(object.chart ? actions.editChart : actions.editTextBox, {
    pageId: currentId.value, value: id, ...(point ? { at: [point.x, point.y] } : {}),
  })
}

function openInlineText(id: string, at?: readonly [number, number]): boolean {
  const owner = canvasInteractionOwner.value, page = currentId.value, selection = selectedObject.value?.id
  const permitted = () => owner === canvasInteractionOwner.value && currentId.value === page && !modalOpen.value
    && !actionLocked(actions.editTextBox) && canEditContent.value
  const target = () => contentObjects.value.find(candidate => pdfObjectInteractive(candidate) && candidate.id === id && (candidate.kind === PdfObjectKind.TEXT || candidate.body))
  if (!permitted() || !target() || !prepareCurrentInput() || !permitted() || selectedObject.value?.id !== selection) return false
  const object = target()
  if (!object || !content.select(id, false) || !permitted() || selectedObject.value?.id !== id) return false
  if (object.wordArt) { contentPanelOpen.value = true; return true }
  contentPanelOpen.value = false
  void inlineText.start(object, at ? { x: at[0], y: at[1] } : undefined, content.selectedCell.value)
  return true
}

function openChart(objectId?: string, pageId = currentId.value): boolean {
  const owner = canvasInteractionOwner.value, selectedId = selectedObject.value?.id
  const permitted = () => owner === canvasInteractionOwner.value && !modalOpen.value && pageId === currentId.value
    && !!selected.value && canEditContent.value && selectedObject.value?.id === selectedId
    && (!objectId || contentObjects.value.some(object => object.id === objectId && pdfObjectInteractive(object) && object.chart))
    && !actionLocked(objectId ? actions.editChart : actions.insertChart)
  if (!permitted() || !prepareCurrentInput() || !permitted()) return false
  const chart = objectId && contentObjects.value.find(object => object.id === objectId)?.chart
  if (objectId && !chart) return false
  chartError.value = ''
  modalRestoreFocus.delete('chart')
  chartRequest.value = { pdf: props.pdf, studio: props.studio, revision: revision.value, userId: props.studio.currentUserId, pageId: currentId.value,
    objectId, chart: chart || undefined }
  return true
}

function applyChart(data: PdfChartData): void {
  const owner = chartRequest.value
  if (!owner || props.pdf !== owner.pdf || props.studio !== owner.studio || owner.studio.isDisposed || revision.value !== owner.revision || currentId.value !== owner.pageId
    || props.studio.currentUserId !== owner.userId || !canEditContent.value
    || actionLocked(owner.objectId ? actions.editChart : actions.insertChart)) {
    chartError.value = 'PDF 页面、对象或权限已变化。'
    return
  }
  try {
    const page = owner.pdf.getPageById(owner.pageId)
    if (!page) return
    const id = owner.objectId
    if (id) {
      const chart = page.getCharts().find(item => item.getId() === id)
      if (!chart) throw new Error('PDF 图表已不存在。')
      chart.setData(data)
    }
    const target = id ?? page.insertChart(data).getId()
    if (chartRequest.value !== owner || props.pdf !== owner.pdf || props.studio !== owner.studio
      || owner.studio.isDisposed || owner.studio.currentUserId !== owner.userId || currentId.value !== owner.pageId || !canEditContent.value) return
    closeAuxiliaryModal('chart')
    formatPainter.value = undefined
    content.select(target, false)
  } catch (reason) { chartError.value = reason instanceof Error ? reason.message : '无法编辑 PDF 图表。' }
}

function transformCanvasObject(id: string, bounds: Parameters<typeof content.transform>[1], sourceRevision: number,
  angle: number, sourceOwner: unknown, sourcePage: string): boolean {
  const object = selectedObject.value
  const current = () => sourceOwner === canvasInteractionOwner.value && sourcePage === currentId.value
    && object?.id === id && selectedObject.value?.id === id && canEditContent.value && !modalOpen.value
    && !actionLocked(PDF_COMMANDS.updateContentObject)
  if (sourceRevision !== revision.value || !current() || !prepareCurrentInput() || !current()) return false
  const selected = selectedObject.value!
  if (selected.angle !== object!.angle || selected.bounds.some((value, index) => value !== object!.bounds[index])) return false
  return content.transform(id, bounds, revision.value, angle)
}

// Univer shares single-use and continuous source/target sessions with the Canvas.
// Fixed source: packages/ui/src/services/format-painter/format-painter-session.service.ts.
function startFormatPainter(continuous = false): boolean {
  if (formatPainter.value) {
    formatPainter.value = continuous ? { ...formatPainter.value, continuous: true } : undefined
    focus()
    return true
  }
  if (!canFormatSelection.value) return false
  const source = selectedObject.value, editing = inlineDraft.value
  if (!source) return false
  const selection = editing?.body && editing.object.id === source.id
    ? { body: editing.body, recordId: editing.recordId, ...inlineText.selection.value, insertionStyle: inlineText.insertionStyle.value }
    : { recordId: selectedTextRecordId() }
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
  const page = currentId.value, cellId = selectedTextRecordId()
  if (!prepareCurrentInput() || props.pdf !== pdf || props.studio !== studio || studio.isDisposed || studio.currentUserId !== user
    || currentId.value !== page || selectedObject.value?.id !== source.id || selectedTextRecordId() !== cellId
    || !canFormatSelection.value || modalOpen.value || actionLocked(continuous ? actions.formatPainterContinuous : actions.formatPainter)) return false
  const object = selectedObject.value
  // Capture the accepted inspector values, not the pre-commit object's style.
  // The caret/range may disappear on commit, so retain its position only.
  if (!object) return false
  const format = object.kind === PdfObjectKind.TABLE ? undefined : pdfObjectFormatting(object, { ...selection, body: object.body })
  if (!format && object.kind !== PdfObjectKind.TABLE) return false
  if (object.body?.kind === PdfObjectKind.TABLE && selection.recordId) {
    const index = object.body.cells.findIndex(cell => cell.id === selection.recordId)
    if (index < 0) return false
    content.selectCell({ row: Math.floor(index / object.body.columnCount), column: index % object.body.columnCount })
  }
  const task = object.kind === PdfObjectKind.TABLE ? new AbortController() : undefined
  formatPainter.value = {
    pdf, studio, userId: user, revision: revision.value, sourceId: object.id, sourcePage: currentId.value,
    sourceRecordId: selection.recordId, format, continuous, task,
  }
  if (task) void pdf.getContentLayout(currentId.value, object.id, { signal: task.signal }).then(records => {
    const session = formatPainter.value
    if (!session || session.task !== task || task.signal.aborted || session.pdf !== props.pdf || session.studio !== props.studio
      || studio.isDisposed || studio.currentUserId !== session.userId || revision.value !== session.revision || pdf.getRevision() !== session.revision
      || currentId.value !== session.sourcePage || selectedObject.value?.id !== object.id
      || selectedTextRecordId() !== session.sourceRecordId || !canEditContent.value
      || actionLocked(session.continuous ? actions.formatPainterContinuous : actions.formatPainter)) {
      if (session?.task === task) formatPainter.value = undefined
      return
    }
    formatPainter.value = { ...session, task: undefined, format: pdfObjectFormatting(object, { recordId: session.sourceRecordId, tableLayout: records }) }
  }).catch(reason => {
    if (formatPainter.value?.task === task) {
      const cancelled = task.signal.aborted
      formatPainter.value = undefined
      if (!cancelled) report(reason)
    }
  })
  focus()
  return true
}

function selectCanvasGroup(ids: readonly string[]): boolean {
  if (applyingFormat || formatPainter.value || !canEditContent.value || objectMode.value !== PDF_SELECT_OBJECT_TOOL || !prepareCurrentInput()) return false
  if (!content.selectGroup(ids)) return false
  selectedLinkId.value = undefined
  return true
}

function selectCanvasObject(id: string, openPanel: boolean, cell?: PdfTableCellPosition): boolean {
  if (applyingFormat) return false
  if ((inlineDraft.value || inlineText.busy.value || selectedObject.value?.id !== id || cell && (content.selectedCell.value?.row !== cell.row
    || content.selectedCell.value?.column !== cell.column)) && !prepareCurrentInput()) return false
  const session = formatPainter.value
  if (session?.task) return false
  const target = session && contentObjects.value.find(object => object.id === id && pdfObjectInteractive(object))
  const targetCell = target?.body?.kind === PdfObjectKind.TABLE && cell ? pdfTableRangeAtCell(target.body, cell) : undefined
  const recordId = target?.body?.kind === PdfObjectKind.TABLE ? target.body.cells[targetCell ? targetCell.top * target.body.columnCount + targetCell.left : 0]?.id : undefined
  if (session?.format && target && (session.sourceId !== id || session.sourcePage !== currentId.value || session.sourceRecordId !== recordId)
    && session.pdf === props.pdf && session.studio === props.studio && session.userId === props.studio.currentUserId && session.revision === revision.value
    && canEditContent.value && !actionLocked(session.continuous ? actions.formatPainterContinuous : actions.formatPainter)) {
    const patch = pdfFormattingPatch(session.format, target, recordId)
    if (patch) {
      applyingFormat = true
      try {
        if (content.patch(id, patch, session.revision) && formatPainter.value === session) {
          formatPainter.value = session.continuous ? { ...session, revision: revision.value } : undefined
        }
      } finally { applyingFormat = false }
    }
  }
  const accepted = content.select(id, openPanel, cell)
  if (accepted) selectedLinkId.value = undefined
  return accepted
}

function clearFormatting(): boolean {
  if (applyingFormat || !canFormatSelection.value) return false
  applyingFormat = true
  try { return clearSelectedFormatting() }
  finally { applyingFormat = false }
}

function clearSelectedFormatting(): boolean {
  const editing = inlineDraft.value
  if (editing?.body && editing.object.id === selectedObject.value?.id) {
    if (editing.body.kind === PdfObjectKind.TABLE) {
      formatPainter.value = undefined
      return inlineText.clearCellFormatting()
    }
    const defaults = pdfClearFormattingPatch(editing.object)
    if (!defaults) return false
    formatPainter.value = undefined
    return inlineText.formatText({ fontFamily: defaults.fontName, fontSize: defaults.fontSize,
      bold: defaults.bold, italic: defaults.italic, fill: defaults.textColor, underline: false, strikeout: false,
      baseline: 'normal', textBackgroundColor: null })
  }
  const owner = canvasInteractionOwner.value, page = currentId.value, id = selectedObject.value?.id, record = selectedTextRecordId()
  if (!prepareCurrentInput() || canvasInteractionOwner.value !== owner || page !== currentId.value || selectedObject.value?.id !== id
    || selectedTextRecordId() !== record || !canFormatSelection.value || modalOpen.value || actionLocked(actions.clearFormatting)) return false
  const object = selectedObject.value
  const patch = object && pdfClearFormattingPatch(object, selectedTextRecordId())
  if (!object || !patch) return false
  formatPainter.value = undefined
  return content.patch(object.id, patch, revision.value, true)
}

// Fixed pdfs-ui 1.6.3 Ry remembers each palette preset independently for its page.
let paletteListPreset: PdfListPreset = 'unorderedDisc'
let paletteTableSize = { rows: 3, columns: 4 }
watch([canvasInteractionOwner, currentId], () => {
  paletteListPreset = 'unorderedDisc'; paletteTableSize = { rows: 3, columns: 4 }
  textWritingMode.value = 'horizontal-tb'
}, { flush: 'sync' })

function startStructuredTool(body: PdfStructuredContent): boolean {
  formatPainter.value = undefined
  if (objectMode.value === body.kind) content.stop()
  if (body.kind === PdfObjectKind.TABLE && body.theme?.styleId && !body.theme.snapshot) {
    const theme = props.studio.workbenchTheme.currentTheme.value
    if (theme) {
      const colors = workbenchThemeColorTokens(theme)
      const snapshot = buildDefaultPdfTableThemes(resolvePdfTableThemePalette(path => colors[path]))[body.theme.styleId]
      if (snapshot) body = { ...body, theme: { ...body.theme, snapshot } }
    }
  }
  stagedStructuredContent.value = body
  if (!content.activate(body.kind)) return false
  if (body.kind === PdfObjectKind.LIST) paletteListPreset = body.preset
  if (body.kind === PdfObjectKind.TABLE) paletteTableSize = { rows: body.rowCount, columns: body.columnCount }
  return true
}

function createContentObject(input: PdfContentObjectInput, sourceRevision: number, startTyping = true): boolean {
  const body = stagedStructuredContent.value
  if (pdfStructuredKind(input.kind) && body?.kind !== input.kind) return false
  const placementAction = placementActions.find(([kind]) => kind === input.kind)?.[1]
  if (placementAction && (!canEditContent.value || actionLocked(placementAction))) return false
  const data = input.kind === PdfObjectKind.TEXT && textWritingMode.value === 'vertical-rl' ? { ...input, direction: 'vertical' as const } : input
  const id = content.create(pdfStructuredKind(input.kind) ? { ...input, body } : data, sourceRevision)
  if (startTyping && id && placementAction) requestObjectEditor(id)
  return !!id
}

function captureOutputHost() {
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId, remote = remotePdf.value, session = remote?.session
  const current = () => props.pdf === pdf && props.studio === studio && studio.currentUserId === user && !studio.isDisposed
    && remotePdf.value === remote && remotePdf.value?.session === session && commandHost.current()
  return { pdf, studio, session, current }
}

function saveCurrent(): boolean {
  const { pdf, session, current } = captureOutputHost()
  const allowed = () => current() && !actionLocked(actions.save)
    && (session ? !pendingSaves.value.has(session) && pdf.can('view') : pdf.can('save'))
  if (!allowed() || !prepareCurrentInput() || !allowed()) return false
  if (!session) { emit('save'); return true }
  pendingSaves.value = new Set([...pendingSaves.value, session])
  void (async () => {
    try {
      await session.flush()
      if (current() && !session.state.durable) report(session.state.error ?? new Error('本地保存尚未完成。'))
    } catch (reason) { if (current()) report(reason) }
    finally { const remaining = new Set(pendingSaves.value); remaining.delete(session); pendingSaves.value = remaining }
  })()
  return true
}

function downloadSignedCopy(file: File, request: NonNullable<typeof certificateRequest.value>): void {
  if (certificateRequest.value !== request || props.studio.currentUserId !== request.userId
    || props.pdf !== request.pdf || !request.pdf.canSignCopy() || request.pdf.getRevision() !== request.revision) return
  officeConversionFor(request.studio).downloadFile(file, file.name.replace(/\.pdf$/i, ''), 'pdf')
}

function downloadCopy(): boolean {
  const { pdf, studio, session, current } = captureOutputHost()
  const allowed = () => current() && pdf.can('export') && !actionLocked(actions.saveCopy)
  if (copyingFromServer.value || !allowed() || !prepareCurrentInput() || !allowed() || copyingFromServer.value) return false
  if (!session) { emit('saveCopy'); return true }
  pendingCopies.value = new Set([...pendingCopies.value, session])
  void pdfServerUnitsFor(studio).export(pdf.getId(), { asCopy: true }).then(file => {
    if (allowed()) officeConversionFor(studio).downloadFile(file, file.name.replace(/\.pdf$/i, ''), 'pdf')
  }).catch(reason => { if (current()) report(reason) }).finally(() => {
    const remaining = new Set(pendingCopies.value)
    remaining.delete(session)
    pendingCopies.value = remaining
  })
  return true
}
function save(): void { execute(actions.save) }
function saveCopy(): void { execute(actions.saveCopy) }

function commitPageEdit(action: PdfWorkbenchAction, change: PdfPageChange, after?: string): boolean {
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
  try {
    const page = currentId.value, before = pages.value
    const permitted = () => props.pdf === pdf && props.studio === studio && studio.currentUserId === user && !studio.isDisposed
      && currentId.value === page && !otherModalOpen.value && canOrganizePages.value && pdf.can('assemble') && !actionLocked(action)
    if (!permitted() || !prepareCurrentInput() || !permitted()) return false
    // A valid content commit can replace a page without changing the page order.
    // Never apply a previously planned insertion or move against a different order.
    if (pages.value !== before && (pages.value.length !== before.length || before.some((entry, i) => pages.value[i]?.id !== entry.id))) return false
    error.value = ''
    const baseRevision = revision.value, request = scrollRequest.value, organizer = organizerOpen.value
    const changed = pdf.changePages(change)
    // The edit is committed independently. A listener can veto following it or
    // navigate elsewhere; neither should undo the edit or steal the new reading position.
    if (changed && after && props.pdf === pdf && props.studio === studio && studio.currentUserId === user && !studio.isDisposed
      && revision.value === baseRevision + 1 && currentId.value === page && scrollRequest.value === request
      && organizerOpen.value === organizer && !otherModalOpen.value && !actionLocked(actions.goToPage)) {
      execute(actions.goToPage, { pageId: after }, { kind: 'follow-page-edit' })
    }
    return changed
  } catch (reason) { report(reason) }
  return false
}

function editPage(action: PdfWorkbenchAction, id = currentId.value, selectedIds?: readonly string[]): boolean {
  if (!canOrganizePages.value || !props.pdf.can('assemble') || actionLocked(action)) return false
  if (selectedIds) {
    const present = new Set(pages.value.map(page => page.id))
    if (!selectedIds.length || selectedIds.some(pageId => !present.has(pageId))) return false
    if (action === actions.rotateLeft || action === actions.rotateRight) {
      return commitPageEdit(action, { type: 'rotate-many', pageIds: selectedIds, degrees: action === actions.rotateLeft ? -90 : 90 })
    }
    if (action === actions.remove) return selectedIds.length < pages.value.length && commitPageEdit(action, { type: 'delete-many', pageIds: selectedIds })
    if (action === actions.moveEarlier || action === actions.moveLater) {
      const order = stepPdfPageSelection(pages.value, selectedIds, action === actions.moveEarlier ? -1 : 1)
      return !!order && commitPageEdit(action, { type: 'reorder', pageIds: order })
    }
    if (action === actions.reorderPages) return selectedIds.length === pages.value.length
      && selectedIds.some((pageId, i) => pages.value[i]?.id !== pageId) && commitPageEdit(action, { type: 'reorder', pageIds: selectedIds })
    return false
  }
  const index = pages.value.findIndex(page => page.id === id)
  if (index < 0) return false
  if (action === actions.insertBefore || action === actions.insertAfter) {
    if (pages.value.length >= 4000) return false
    let newId = `blank-${++nextBlankId}`
    while (pages.value.some(page => page.id === newId)) newId = `blank-${++nextBlankId}`
    return commitPageEdit(action, { type: 'insert', index: index + (action === actions.insertAfter ? 1 : 0), id: newId, inheritFromPageId: id }, newId)
  } else if (action === actions.rotateLeft || action === actions.rotateRight) {
    return commitPageEdit(action, { type: 'rotate', pageId: id, degrees: action === actions.rotateLeft ? -90 : 90 }, id)
  } else if (action === actions.moveEarlier || action === actions.moveLater) {
    const target = index + (action === actions.moveEarlier ? -1 : 1)
    return target >= 0 && target < pages.value.length && execute(actions.movePage, { pageId: id, index: target })
  } else if (action === actions.remove && pages.value.length > 1) {
    return commitPageEdit(action, { type: 'delete', pageId: id })
  }
  return false
}

let organizerRestoreFocus: (() => void) | undefined
function closePageOrganizer(): boolean {
  if (!organizerOpen.value) return false
  organizerOpen.value = false
  organizerRestoreFocus = captureWorkbenchFocus()
  return true
}
function captureWorkbenchFocus(): () => void { return captureWorkbenchActionFocus(focus) }
function captureWorkbenchActionFocus(restore: () => void): () => void {
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId, pageId = currentId.value, before = revision.value
  const element = root.value, active = element?.ownerDocument.activeElement, request = scrollRequest.value
  const panels = [annotationPanelOpen.value, contentPanelOpen.value, formProperties.value, redactionPanelOpen.value, findOpen.value]
  return () => {
    if (!element?.isConnected || root.value !== element || element.ownerDocument.visibilityState === 'hidden') return
    const document = element.ownerDocument, focused = document.activeElement
    if (focused && focused !== active && focused !== document?.body && focused !== viewport.value && focused !== root.value) return
    if (props.pdf === pdf && props.studio === studio && studio.currentUserId === user && !studio.isDisposed
      && currentId.value === pageId && revision.value === before && pdf.can('view') && pdf.getRevision() === before && scrollRequest.value === request
      && [annotationPanelOpen.value, contentPanelOpen.value, formProperties.value, redactionPanelOpen.value, findOpen.value].every((value, index) => value === panels[index])
      && !modalOpen.value && commandHost.current()) restore()
  }
}
function pageOrganizerClosed(): void {
  const restore = organizerRestoreFocus
  organizerRestoreFocus = undefined
  restore?.()
}

function closeAuxiliaryModal(kind: AuxiliaryModal): void {
  if (kind === 'importRecording') {
    if (!sourceDraft.value) return
    sourceDraft.value = undefined
  } else if (kind === 'recording') {
    if (!recordingDraft.value) return
    recordingDraft.value = undefined
  } else if (kind === 'chart') {
    if (!chartRequest.value) return
    chartRequest.value = undefined
  } else if (kind === 'certificate') {
    if (!signatureReportOpen.value) return
    signatureReportOpen.value = false
  } else {
    if (!versionsOpen.value) return
    versionsOpen.value = false
  }
  modalRestoreFocus.set(kind, captureWorkbenchFocus())
}

function auxiliaryModalClosed(kind: AuxiliaryModal): void {
  if (kind === 'importRecording' ? sourceDraft.value : kind === 'recording' ? recordingDraft.value : kind === 'chart' ? chartRequest.value : kind === 'certificate' ? signatureReportOpen.value : versionsOpen.value) return
  const restore = modalRestoreFocus.get(kind)
  modalRestoreFocus.delete(kind)
  restore?.()
}

function prepareTool(action: PdfWorkbenchAction, available: () => boolean): boolean {
  const owner = canvasInteractionOwner.value, reading = currentId.value
  const current = () => owner === canvasInteractionOwner.value && reading === currentId.value && !modalOpen.value
    && commandHost.current() && !actionLocked(action) && available()
  return current() && prepareCurrentInput() && current()
}

function openPageTool(action: PdfWorkbenchAction, pageId: string, available: () => boolean, open: () => boolean): boolean {
  if (!prepareTool(action, () => available() && pages.value.some(page => page.id === pageId)) || !open()) return false
  if (drawingLink.value) cancelLink(false)
  content.stop()
  annotation.stop()
  return true
}

function preparePageOutput(action: PdfWorkbenchAction, pageIds: readonly string[] | undefined, available: () => boolean): boolean {
  const owner = canvasInteractionOwner.value, reading = currentId.value, organizer = organizerOpen.value
  const current = () => owner === canvasInteractionOwner.value && reading === currentId.value && organizer === organizerOpen.value
    && !otherModalOpen.value && commandHost.current() && !actionLocked(action) && available()
  if (!current()) return false
  const before = pages.value.map(page => page.id)
  if (pageIds !== undefined) {
    try { pdfSelectedPageIndices(pages.value, pageIds) } catch { return false }
  }
  if (!prepareCurrentInput() || !current() || pages.value.length !== before.length
    || !pages.value.every((page, index) => page.id === before[index])) return false
  if (organizer) closePageOrganizer()
  return !modalOpen.value && owner === canvasInteractionOwner.value && reading === currentId.value && !actionLocked(action) && available()
}

function openPageFiles(action: PdfWorkbenchAction, mode: PdfPageFileMode, id: string, placement?: PdfAppendPlacement, pageIds?: readonly string[]): boolean {
  if (mode === 'append') return openPageTool(action, id, () => nativeAppendEnabled.value, () => pageFiles.open(mode, id, placement))
  if (!preparePageOutput(action, pageIds, () => (mode === 'download' ? nativeDownloadEnabled.value : nativeExportEnabled.value)
    && pages.value.some(page => page.id === id)) || !pageFiles.open(mode, id, placement, pageIds)) return false
  if (drawingLink.value) cancelLink(false)
  content.stop()
  annotation.stop()
  return true
}

function openPageNumbers(selectedPageIds?: readonly string[]): boolean {
  const owner = canvasInteractionOwner.value, page = currentId.value, organizer = organizerOpen.value
  const current = () => owner === canvasInteractionOwner.value && page === currentId.value && organizer === organizerOpen.value
    && !otherModalOpen.value && canEditContent.value && !actionLocked(actions.pageNumbers)
    && (!selectedPageIds || selectedPageIds.length > 0 && selectedPageIds.every(id => pages.value.some(page => page.id === id)))
  if (!current() || !prepareCurrentInput() || !current()) return false
  closePageOrganizer()
  pageNumberRestoreFocus = undefined
  pageNumberError.value = ''
  pageNumberDialog.value = { pages: pages.value, currentPageId: currentId.value, selectedPageIds,
    revision: revision.value, pdf: props.pdf, studio: props.studio, userId: props.studio.currentUserId }
  return true
}

let pageNumberRestoreFocus: (() => void) | undefined
function closePageNumbers(): void {
  const owner = pageNumberDialog.value
  pageNumberRestoreFocus = owner?.pdf === props.pdf && owner.studio === props.studio && owner.userId === props.studio.currentUserId
    ? captureWorkbenchFocus() : undefined
  pageNumberDialog.value = undefined
}
function pageNumbersClosed(): void {
  const restore = pageNumberRestoreFocus
  pageNumberRestoreFocus = undefined
  restore?.()
}

function applyPageNumbers(change: PdfPageNumberChange): void {
  const owner = pageNumberDialog.value
  if (!owner || owner.pdf !== props.pdf || owner.studio !== props.studio || owner.studio.isDisposed || owner.userId !== props.studio.currentUserId || owner.revision !== revision.value
    || !canEditContent.value || actionLocked(actions.pageNumbers)) {
    pageNumberError.value = '页面或权限已变化，请重新打开页码设置。'
    return
  }
  try {
    if (!owner.pdf.changePageNumbers(change)) {
      pageNumberError.value = '未应用页码更改，请检查当前设置或操作权限。'
      return
    }
    if (pageNumberDialog.value === owner && props.pdf === owner.pdf && props.studio === owner.studio && props.studio.currentUserId === owner.userId) closePageNumbers()
  } catch (reason) { pageNumberError.value = reason instanceof Error ? reason.message : '无法设置 PDF 页码。' }
}

function onThumbnailAction(action: string, pageId: string, pageIds?: readonly string[]): void { execute(action, { pageId, pageIds }) }

function onBookmarkAction(command: PdfWorkbenchAction, action: 'add' | 'child' | 'edit' | 'move' | 'delete', value?: string | number): boolean {
  if (value !== undefined && typeof value !== 'string') return false
  const selection = selectedBookmark.value
  const target = value ?? selection ?? outline.value.find(entry => entry.pageId === currentId.value)?.id
  if (!prepareTool(command, () => outlineEditable.value && !outlineBusy.value && selection === selectedBookmark.value
    && (action === 'add' || outline.value.some(entry => entry.id === target)))) return false
  if (action === 'delete') return outlineEdit.remove(target)
  if (!outlineEdit.open(action === 'child' ? 'add' : action, action === 'child', target)) return false
  sidebar.value = 'outline'
  if (drawingLink.value) cancelLink(false)
  formDesign.stop(); content.stop(); annotation.stop()
  return true
}

function selectBookmark(id: string): boolean {
  if (extensions.value?.isUIVisible('left-sidebar') === false) return false
  const resolve = () => props.pdf.getOutline(currentId.value).find(item => item.id === id)
  const entry = resolve()
  if (!entry || entry.pageId === null && !outlineEditable.value) return false
  const owner = canvasInteractionOwner.value
  if (!prepareCurrentInput() || canvasInteractionOwner.value !== owner || !canView.value) return false
  const current = resolve(), before = revision.value
  if (!current || current.pageId !== entry.pageId || JSON.stringify(current.destination) !== JSON.stringify(entry.destination)) return false
  if (entry.pageId !== null && !execute(actions.goToPage, { pageId: entry.pageId, destination: entry.destination })) return false
  if (!canvasInteractionCurrent(owner, before, currentId.value) || entry.pageId !== null && currentId.value !== entry.pageId
    || extensions.value?.isUIVisible('left-sidebar') === false || !outline.value.some(item => item.id === id)) return false
  outlineEdit.select(entry.id)
  return true
}

function onMove(pageId: string, index: number): void { execute(actions.movePage, { pageId, index }) }

function setReadingTool(tool: 'select' | 'hand'): boolean {
  if (!canView.value || linkDialog.value) return false
  if (fillMode.value && !form.stop(true)) return false
  formDesign.stop()
  redactions.stopDrawing()
  if (drawingLink.value) cancelLink(false)
  annotation.stop()
  formatPainter.value = undefined
  content.stop()
  readingTool.value = tool
  focus()
  return true
}

let placementPoint: { x: number; y: number } | undefined
const palettePoint = shallowRef<{ x: number; y: number }>()
const placementActions = [
  ['text', actions.insertTextBox], ['paragraph', actions.insertParagraph],
  ['list', actions.insertContentList], ['table', actions.insertTable],
] as const
watch(root, (host, _, cleanup) => {
  if (!host) return
  cleanup(bindPdfRibbonPlacementDrag(host, {
    owner: ribbonEditorOwner, paper: activePaper,
    target(action) {
      const kind = placementActions.find(([, id]) => id === action)?.[0]
      if (!kind) return
      const owner = canvasInteractionOwner.value, pageId = currentId.value
      // A page change invalidates placement but still permits clearing the old editor's tool.
      const owns = () => owner === canvasInteractionOwner.value
      return { owns, current: () => owns() && pageId === currentId.value && commandHost.current() && !modalOpen.value && canEditContent.value && !actionLocked(action),
        active: () => kind === objectMode.value,
        begin: () => execute(action, { pageId, ...(kind === PdfObjectKind.TEXT ? { value: textWritingMode.value } :
          kind === PdfObjectKind.TABLE ? paletteTableSize : kind === PdfObjectKind.LIST ? { value: paletteListPreset } : {}) }) }
    },
    revision: () => revision.value,
    hover: point => { palettePoint.value = point }, cancel: content.stop,
    place: placePendingAt,
  }))
})
function placePendingAt(point: { x: number; y: number }, sourceRevision: number): boolean {
  const page = selected.value
  const spec = placementSpec.value
  if (!page || !spec) return false
  const turned = page.rotation % 180 !== 0
  const bounds = pdfPlacementBounds(spec, point, turned ? page.height : page.width, turned ? page.width : page.height,
    undefined, page.rotation)
  if (!bounds) return false
  return createContentObject({ kind: spec.kind, bounds }, sourceRevision)
}
function onPlacementHover(page: string, point?: { x: number; y: number }): void {
  if (page === currentId.value && placementSpec.value) placementPoint = point
}
watch([canvasInteractionOwner, currentId, revision, objectMode, zoom], () => { placementPoint = undefined }, { flush: 'sync' })
function visiblePageCenter(): PdfPoint | undefined {
  const view = viewport.value
  const paper = activePaper()
  if (view && paper) return pdfStampCenter(paper.getBoundingClientRect(), view.getBoundingClientRect())
}

// Toolbar, shortcuts, and explicit facade commands must all validate the page and
// permissions before committing an editor or cancelling another canvas tool.
function runAnnotationTool(kind: PdfAnnotationKind, command: PdfWorkbenchAction, params: Readonly<PdfWorkbenchActionParams>): boolean {
  const page = currentId.value
  const permitted = () => !!page && page === currentId.value && (!params.pageId || params.pageId === page)
    && !modalOpen.value && canEditAnnotations.value && !actionLocked(command) && (!isPdfMarker(kind) || canCopy.value)
  if (!permitted() || (kind === PdfAnnotationType.STAMP && params.stampName !== undefined && params.stampName !== PDF_CUSTOM_TEXT_STAMP && params.stampName !== PDF_CUSTOM_IMAGE_STAMP
    && !PDF_BUILTIN_STAMPS.some(stamp => stamp.name === params.stampName))) return false
  if (kind === PdfAnnotationType.STAMP && !visiblePageCenter()) return false
  if (!prepareCurrentInput() || !permitted()) return false
  const center = kind === PdfAnnotationType.STAMP ? visiblePageCenter() : undefined
  if (kind === PdfAnnotationType.STAMP && !center) return false
  formDesign.stop()
  redactions.stopDrawing()
  if (drawingLink.value) cancelLink(false)
  content.stop()
  formatPainter.value = undefined
  if (center) {
    readingTool.value = 'select'
    return annotation.placeStamp(center, params.stampName)
  }
  return annotation.activate(kind)
}

function applyCanvasAnnotation(id: string, bounds: PdfAnnotationBounds, angle: number, sourceRevision: number, pageId: string): boolean {
  if (props.pdf.getRevision() !== sourceRevision || currentId.value !== pageId || selectedAnnotation.value?.id !== id) return false
  return execute(actions.annotationTransform, { pageId, objectId: id, annotationPlacement: { bounds, angle } })
}

function requestStampMove(id: string, bounds: PdfAnnotationBounds, fromRevision: number): boolean {
  if (props.pdf.getRevision() !== fromRevision) return false
  const stamp = selectedAnnotation.value
  if (!stamp || stamp.id !== id || stamp.kind !== PdfAnnotationType.STAMP) return false
  // The public command positions the visible envelope. Pointer gestures use the editing frame.
  const basis = stamp.frame?.bounds ?? stamp.bounds
  return execute(actions.moveStamp, { pageId: currentId.value, value: id,
    at: [stamp.bounds[0] + (bounds[0] - basis[0]), stamp.bounds[1] + (bounds[1] - basis[1])] })
}

function selectCanvasAnnotation(id: string, openPanel: boolean): boolean {
  return execute(actions.selectAnnotation, { value: id, pageId: currentId.value, openPanel })
}

function annotationPanelAction(action: PdfWorkbenchAction, pageId: string, id: string): boolean {
  const owner = canvasInteractionOwner.value
  const available = () => {
    if (fillMode.value || modalOpen.value || owner !== canvasInteractionOwner.value || !canView.value || actionLocked(action)) return false
    if (pageId !== currentId.value && actionLocked(actions.goToPage)) return false
    const item = props.pdf.getAnnotations(pageId).find(entry => entry.id === id)
    return !!item && item.visible !== false && !item.locked && !item.readOnly && (action === actions.selectAnnotation || canEditAnnotations.value)
      && (action !== actions.replyAnnotation || item.kind === PdfAnnotationType.TEXT)
      && (action !== actions.resolveAnnotation || !item.parentId && annotation.canResolve.value)
  }
  if (!available() || !prepareCurrentInput() || !available()) return false
  const epoch = ++annotationSelectionEpoch, sourceRevision = props.pdf.getRevision()
  if (pageId !== currentId.value && !execute(actions.goToPage, { pageId })) return false
  const current = () => epoch === annotationSelectionEpoch && pageId === currentId.value && commandHost.current() && available()
    && sourceRevision === revision.value && props.pdf.getRevision() === sourceRevision
  if (!current()) return false
  const item = annotations.value.find(entry => entry.id === id)
  if (!item) return false
  if (action === actions.removeAnnotation) return annotation.remove(item)
  if (action === actions.editAnnotation) return annotation.edit(item)
  annotation.select(id, false)
  if (!current() || selectedAnnotation.value?.id !== id) return false
  if (action === actions.selectAnnotation && unreadMentions.value.has(pdfMentionKey(pageId, id))) {
    props.studio.executeCommandSync('office.operation.read-pdf-mention', { unitId: unitId.value, pageId, annotationId: id })
  }
  if (action === actions.replyAnnotation) return annotation.reply(item)
  if (action === actions.resolveAnnotation) return annotation.resolve(item)
  // Only scrolling needs the newly mounted paper. Do not defer mutation or dialog admission.
  void nextTick(() => { if (current() && selectedAnnotation.value?.id === id) scrollBoundsIntoView(item.bounds) })
  return true
}

function panelAnnotationCommand(action: string, item: PdfPanelAnnotation): void {
  execute(action, { pageId: item.pageId, value: item.id })
}

function linkCommand(action: PdfWorkbenchAction, pageId: string, id: string): boolean {
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
  const permitted = () => props.pdf === pdf && props.studio === studio && studio.currentUserId === user && !studio.isDisposed
    && canEditContent.value && !modalOpen.value && !actionLocked(action)
  if (!permitted() || !pdf.getLinks(pageId).some(link => link.id === id)) return false
  if (pageId !== currentId.value && !execute(actions.goToPage, { pageId })) return false
  if (!permitted() || currentId.value !== pageId || !prepareCurrentInput() || !permitted() || currentId.value !== pageId) return false
  const link = pdf.getLinks(pageId).find(link => link.id === id)
  return !!link && (action === actions.editLink ? editLink(link) : removeLink(link))
}

function placePageRegion(region: PdfRectangle): void {
  if (redactionDrawing.value) redactions.place(region)
  else if (designDrawing.value) formDesign.place(region)
  else placeLink(region)
}

function markWholePages(pageIds: readonly string[]): boolean {
  return redactions.add(pageIds.map(pageId => ({ pageId, regions: [{ x: 0, y: 0, width: 1, height: 1 }] })))
}

function openRedactionRange(): boolean {
  if (!redactEnabled.value || redactionBusy.value || modalOpen.value) return false
  redactions.stopDrawing()
  redactionRangeFocus = undefined
  redactionRangeOwner = { pdf: props.pdf, user: props.studio.currentUserId, revision: revision.value }
  redactionRangeOpen.value = true
  return true
}

function closeRedactionDialog(): void {
  if (redactionRangeOpen.value) {
    redactionRangeFocus = captureWorkbenchFocus()
    redactionRangeOpen.value = false
    redactionRangeOwner = undefined
  } else redactions.closeApply()
}

function redactionDialogClosed(): void {
  const restore = redactionRangeFocus
  redactionRangeFocus = undefined
  if (restore) restore()
  else redactions.closed()
}

function selectRedactionMark(mark: PdfRedactionMark): boolean {
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId, before = revision.value
  const available = () => props.pdf === pdf && props.studio === studio && !studio.isDisposed && studio.currentUserId === user
    && revision.value === before && pdf.getRevision() === before && !redactionBusy.value && redactEnabled.value
    && !modalOpen.value && commandHost.current() && !actionLocked(actions.selectRedactionMark) && redactionMarks.value.includes(mark)
  if (!available()) return false
  // Crossing pages commits pending input inside the cancellable navigation command.
  if (currentId.value !== mark.pageId ? !execute(actions.goToPage, { pageId: mark.pageId }) : !prepareCurrentInput()) return false
  if (currentId.value !== mark.pageId || !available() || !redactions.select(mark)) return false
  const request = scrollRequest.value
  const restoreFocus = captureWorkbenchFocus()
  const { x, y, width, height } = mark.region
  void redactionReveal.reveal(() => props.pdf === pdf && props.studio === studio && !studio.isDisposed && studio.currentUserId === user
    && revision.value === before && pdf.can('view') && pdf.getRevision() === before && scrollRequest.value === request
    && selectedRedactionMark.value === mark && currentId.value === mark.pageId && redactEnabled.value
    && !modalOpen.value && commandHost.current(), () => {
    restoreFocus()
    scrollBoundsIntoView([x, y, x + width, y + height])
  })
  return true
}

function pickFormWidget(id: string): boolean {
  return formDesignActive.value ? formDesign.pick(id) : form.pickOnCanvas(id)
}

function leaveFormWidget(): void {
  if (formDesignActive.value) formDesign.pick('')
  else form.releaseField()
}

function objectMenu(id: string, action: string): void {
  const owner = canvasInteractionOwner.value, page = currentId.value, previous = content.selectionKey.value
  const entry = () => {
    const object = contentObjects.value.find(candidate => pdfObjectInteractive(candidate) && candidate.id === id)
    if (!object || owner !== canvasInteractionOwner.value || page !== currentId.value) return
    return visibleObjectMenu(object).flatMap(item => item.disabled ? [] : item.children ?? [item])
      .find(item => item.id === action && !item.disabled)
  }
  if (!entry() || !prepareCurrentInput() || content.selectionKey.value !== previous || !entry()) return
  const group = groupSelected.value && content.selection.value.some(item => item.id === id)
  if (!group && !content.select(id, false)) return
  const item = entry()
  if (item?.commandId && (group ? previous === content.selectionKey.value : selectedObject.value?.id === id)) execute(item.commandId, item.params)
}

function copyText(event?: ClipboardEvent): boolean {
  if ((event && !event.isTrusted) || actionLocked(actions.copyText)) return false
  const copied = text.copy(root.value?.ownerDocument.defaultView, event)
  if (copied) clipboard.clear()
  return copied
}

function onNativeCopy(event: ClipboardEvent): void {
  if (!event.isTrusted || event.defaultPrevented || event.target !== viewport.value || !event.clipboardData
    || !clipboardVisible() || !canCopySelection() || extensions.value?.shortcuts.isEnabled() === false) return
  if (execute(actions.copy, undefined, { kind: 'copy', event })) event.preventDefault()
}

function onNativeCut(event: ClipboardEvent): void {
  if (!event.isTrusted || event.defaultPrevented || event.target !== viewport.value || !clipboardVisible()
    || !canCutObject() || extensions.value?.shortcuts.isEnabled() === false) return
  if (execute(actions.cut)) event.preventDefault()
}

function onNativePaste(event: ClipboardEvent): void {
  if (!event.isTrusted || event.defaultPrevented || event.target !== viewport.value || !event.clipboardData || !canPasteIntoPage()
    || !clipboardVisible() || extensions.value?.shortcuts.isEnabled() === false) return
  const incoming = pdfClipboardEventContent(event.clipboardData)
  if (!incoming.text && !incoming.html && !incoming.image) return
  if (execute(actions.paste, undefined, { kind: 'paste', content: incoming })) event.preventDefault()
}

function execute(command: string, input?: unknown, gesture?: PdfHostInput): boolean {
  try {
    if (isPdfWorkbenchAction(command)) assertPdfControlData(input)
    const params = { ...(input && typeof input === 'object' ? input : {}), unitId: unitId.value }
    if (command === INVOKE_WORKBENCH_MENU) {
      const owner = extensions.value, pdf = props.pdf, studio = props.studio, user = studio.currentUserId
      if (!owner) return false
      const version = owner.version.value
      const current = () => owner === extensions.value && version === owner.version.value && pdf === props.pdf
        && studio === props.studio && !studio.isDisposed && studio.currentUserId === user && commandHost.current()
      void owner.execute(input, unitId.value).then(result => {
        if (!current() || !result || typeof result !== 'object' || !('result' in result) || result.result !== false
          || !('index' in result) || typeof result.index !== 'number') return
        const detail = 'error' in result && result.error instanceof Error ? `（${result.error.message}）` : ''
        error.value = result.index < 0 ? `未能启动 PDF 命令序列${detail}` : `PDF 命令序列在第 ${result.index + 1} 步停止${detail}`
      }).catch(reason => { if (current()) report(reason) })
    } else if (isPdfWorkbenchAction(command)) {
      const owner = pdfUnitsFor(props.studio)
      const request = owner.workbench.forHost(params, commandHost)
      if (!gesture) return props.studio.executeCommandSync(command, request) === true
      hostInputs.set(request, gesture)
      try { return props.studio.executeCommandSync(command, request) === true }
      finally { hostInputs.delete(request) }
    } else if (command === PDF_COMMANDS.undo || command === PDF_COMMANDS.redo) {
      if (!commandHost.current() || modalOpen.value || actionLocked(command) || !prepareCurrentInput()
        || !commandHost.current() || actionLocked(command)) return false
      return command === PDF_COMMANDS.undo ? props.pdf.canUndo() && props.pdf.undo() : props.pdf.canRedo() && props.pdf.redo()
    } else if (props.pdf.can('view')) {
      void props.studio.executeCommand(command, input === undefined || command.startsWith('pdf.') ? params : input).catch(report)
    }
  } catch (reason) { report(reason) }
  return false
}

function workbenchAction(command: PdfWorkbenchAction, params: Readonly<PdfWorkbenchActionParams>): boolean {
  if (command === actions.redactPageRange && params.pageIds && redactionRangeOpen.value) {
    const owner = redactionRangeOwner
    if (!owner || owner.pdf !== props.pdf || owner.user !== props.studio.currentUserId || owner.revision !== props.pdf.getRevision()
      || !redactEnabled.value || redactionBusy.value || actionLocked(command) || !markWholePages(params.pageIds)) return false
    closeRedactionDialog()
    return true
  }
  if (otherModalOpen.value || organizerOpen.value && !organizerActions.has(command) || actionLocked(command)) return false
  if (params.pageId !== undefined && !pages.value.some(page => page.id === params.pageId)) return false
  if (command === actions.print || command === actions.quickPrint) {
    if (!preparePageOutput(command, params.pageIds, printReady)) return false
    return command === actions.print ? openPrintDialog(params.pageIds) : quickPrint(showAnnotations.value, params.pageIds)
  }
  if (command === actions.copyText || command === actions.copy || command === actions.cut || command === actions.paste) {
    const page = currentId.value, selection = content.selectionKey.value
    const available = () => clipboardVisible() && !!page && page === currentId.value
      && (params.pageId === undefined || params.pageId === page) && selection === content.selectionKey.value
      && (command === actions.cut ? canCutObject() : command === actions.paste ? canPasteIntoPage()
        : command === actions.copy ? canCopySelection() : !actionLocked(actions.copyText))
    if (!available()) return false
    const gesture = hostInputs.get(params)
    if (command === actions.copyText || command === actions.copy && !content.selection.value.length) return copyText(command === actions.copy && gesture?.kind === 'copy' ? gesture.event : undefined)
    if (command !== actions.copy && (!prepareCurrentInput() || !available())) return false
    if (command === actions.paste) void clipboard.paste(params.at ?? visiblePageCenter() ?? [.5, .5], gesture?.kind === 'paste' ? gesture.content : undefined, params.at !== undefined)
    else void clipboard.copy(command === actions.cut)
    return true // Admitted; browser clipboard I/O is asynchronous.
  }
  if (params.pageId !== undefined && params.pageId !== currentId.value && activeFormattingActions.has(command)) return false
  const formKind = fieldInsertionTools[command]
  if (formKind) {
    const page = currentId.value
    const permitted = () => !!page && currentId.value === page && (params.pageId === undefined || params.pageId === page)
      && formDesignEnabled.value && !designBusy.value && !actionLocked(command)
    return permitted() && prepareCurrentInput() && permitted() && formDesign.begin(formKind)
  }
  if (command === actions.nudgeObject && (!params.direction || objectMode.value !== PDF_SELECT_OBJECT_TOOL || formatPainter.value)) return false
  if (command === actions.removeObject && groupSelected.value) {
    if (hostInputs.get(params)?.kind === 'remove-inspected-object') return false
    const selection = content.selectionKey.value, owner = canvasInteractionOwner.value, page = currentId.value
    const allowed = () => owner === canvasInteractionOwner.value && page === currentId.value && !modalOpen.value && canEditContent.value
      && selection === content.selectionKey.value && (params.pageId === undefined || params.pageId === page)
      && !actionLocked(command) && !actionLocked(PDF_COMMANDS.removeContentObjects)
    return allowed() && prepareCurrentInput() && allowed() && content.remove()
  }
  if (command === actions.nudgeObject && groupSelected.value) {
    const selection = content.selectionKey.value, owner = canvasInteractionOwner.value, page = currentId.value
    const allowed = () => owner === canvasInteractionOwner.value && page === currentId.value && !modalOpen.value && canEditContent.value
      && objectMode.value === PDF_SELECT_OBJECT_TOOL && !formatPainter.value
      && selection === content.selectionKey.value && (params.pageId === undefined || params.pageId === page)
      && !actionLocked(command) && !actionLocked(PDF_COMMANDS.updateContentObjects)
    if (!allowed() || !prepareCurrentInput() || !allowed()) return false
    const step = params.step ?? 1, direction = params.direction
    return content.nudge(direction === 'left' ? -step : direction === 'right' ? step : 0,
      direction === 'up' ? -step : direction === 'down' ? step : 0)
  }
  if (objectSelectionActions.has(command)) {
    const id = selectedObject.value?.id, page = currentId.value
    const owner = canvasInteractionOwner.value
    const current = () => !!id && owner === canvasInteractionOwner.value && !modalOpen.value
      && selectedObject.value?.id === id && currentId.value === page
      && (params.pageId === undefined || params.pageId === page) && canEditContent.value && !actionLocked(command)
    // Only the inspector's own synchronous delete may discard its pending
    // draft. All other actions must commit through the normal input guard.
    const origin = command === actions.removeObject ? hostInputs.get(params) : undefined
    const removal = origin?.kind === 'remove-inspected-object' ? origin : undefined
    if (!current() || !prepareCurrentInput(removal) || !current()) return false
    switch (command) {
      case actions.nudgeObject: {
        if (objectMode.value !== PDF_SELECT_OBJECT_TOOL || formatPainter.value) return false
        const step = params.step ?? 1, direction = params.direction
        return content.nudge(direction === 'left' ? -step : direction === 'right' ? step : 0,
          direction === 'up' ? -step : direction === 'down' ? step : 0)
      }
      case actions.objectFront: return content.layer('front')
      case actions.objectBack: return content.layer('back')
      case actions.objectForward: return content.layer('forward')
      case actions.objectBackward: return content.layer('backward')
      case actions.removeObject: return content.remove()
      case actions.rotateImageLeft:
      case actions.rotateImageRight:
      case actions.flipImageHorizontal:
      case actions.flipImageVertical: {
        const object = selectedObject.value
        if (!object || imageBusy.value) return false
        const transform = command === actions.rotateImageLeft ? 'rotate-left' : command === actions.rotateImageRight ? 'rotate-right'
          : command === actions.flipImageHorizontal ? 'flip-horizontal' : 'flip-vertical'
        const patch = pdfImageTransformPatch(object, transform)
        return !!patch && content.patch(object.id, patch, revision.value, true)
      }
    }
  }
  const annotationKind = annotationTools[command]
  if (annotationKind) return runAnnotationTool(annotationKind, command, params)
  switch (command) {
    case actions.insertChart: return openChart(undefined, params.pageId)
    case actions.editChart: {
      const id = params.value ?? selectedObject.value?.id
      return typeof id === 'string' && !!id && openChart(id, params.pageId)
    }
    case actions.editTextBox: {
      if (params.pageId !== undefined && params.pageId !== currentId.value) return false
      const id = params.value ?? selectedObject.value?.id
      return typeof id === 'string' && !!id && openInlineText(id, params.at)
    }
    case actions.pickFormField: return typeof params.value === 'string' && !!params.value
      && (params.pageId === undefined || params.pageId === currentId.value) && pickFormWidget(params.value)
    case actions.selectFormField: return typeof params.value === 'string' && form.select(params.value, params.pageId)
    case actions.previousField: return (!params.pageId || params.pageId === currentId.value) && form.navigate(-1)
    case actions.nextField: return (!params.pageId || params.pageId === currentId.value) && form.navigate(1)
    case actions.clearFields: return form.reset(true)
    case actions.resetFields: {
      if (params.value === undefined) return form.reset(false)
      const action = formActions.value.find(item => item.id === params.value && item.actionType === 'ResetForm')
      if (!action || action.pageId !== currentId.value || params.pageId !== undefined && params.pageId !== action.pageId
        || formActionDisabled(action) || !fillMode.value || !form.commit()) return false
      const pdf = props.pdf, user = props.studio.currentUserId
      const changed = form.reset(false, action.id)
      if (changed) followFormAction(action, action.pageId, pdf, user)
      return changed
    }
    case actions.save: return saveCurrent()
    case actions.saveCopy: return downloadCopy()
    case actions.moveLink: {
      const { at, pageId, value } = params
      if (!pageId || !at || typeof value !== 'string') return false
      const owner = canvasInteractionOwner.value, before = revision.value
      const current = () => linkMovable.value && selectedCanvasLink.value?.id === value && !selectedObject.value
        && canvasInteractionCurrent(owner, before, pageId)
      return current() && prepareCurrentInput() && current() && props.pdf.moveLink(pageId, value, at[0], at[1])
    }
    case actions.editLink:
    case actions.removeLink: return typeof params.value === 'string' && linkCommand(command, params.pageId ?? currentId.value, params.value)
    case actions.fullscreen: return toggleFullscreen()
    case actions.visualSignature:
    case actions.recognizeText:
    case actions.protect:
    case actions.removeProtection:
    case actions.sanitizePdf: {
      const page = currentId.value
      if (params.pageId !== undefined && params.pageId !== page) return false
      if (command === actions.sanitizePdf) return prepareTool(command, () => sanitizeEnabled.value) && openSanitize()
      const available = () => command === actions.visualSignature ? signatureEnabled.value && !!visiblePageCenter()
        : command === actions.recognizeText ? ocrEnabled.value : command === actions.protect ? canProtect.value : canRemoveProtection.value
      const accepted = openPageTool(command, page, available, () => {
        if (command === actions.visualSignature) {
          const center = visiblePageCenter()
          return !!center && signature.open(center)
        }
        return command === actions.recognizeText ? ocr.open() : protection.open(command === actions.protect ? 'protect' : 'remove')
      })
      if (!accepted) return false
      formDesign.stop()
      redactions.stopDrawing()
      if (command === actions.visualSignature) { annotation.clearSelection(); annotationPanelOpen.value = false }
      return true
    }
    case actions.startRecording: {
      if (!prepareTool(command, () => canCopy.value && !recording.value && !actionLocked(PDF_COMMANDS.stopRecording))) return false
      const owner = canvasInteractionOwner.value
      const started = owner.pdf.startRecording()
      if (owner !== canvasInteractionOwner.value) {
        if (started) owner.pdf.cancelRecording()
        return false
      }
      if (started && owner.pdf.isRecording()) {
        recordingOwner = owner.pdf
        recordedSteps.value = []
        return true
      }
      return false
    }
    case actions.stopRecording: {
      if (!prepareTool(command, () => canCopy.value && recording.value)) return false
      const owner = canvasInteractionOwner.value
      const steps = owner.pdf.stopRecording()
      if (owner !== canvasInteractionOwner.value || !canCopy.value) return false
      recordingOwner = undefined
      recordedSteps.value = steps
      if (!steps.length) error.value = '未录制到可回放的编辑。'
      return true
    }
    case actions.cancelRecording:
      if (!recording.value || !props.pdf.cancelRecording()) return false
      recordingOwner = undefined
      return true
    case actions.editRecording:
      if (!prepareTool(command, () => props.studio.pdfCommandRecording && canCopy.value && !recording.value && !!recordedSteps.value.length)) return false
      modalRestoreFocus.delete('recording')
      recordingError.value = ''
      recordingDraft.value = recordedSteps.value
      return true
    case actions.importRecording: {
      if (!prepareTool(command, () => props.studio.pdfCommandRecording && !recording.value && !replayTask.value && !actionLocked(PDF_COMMANDS.runSequence))) return false
      const owner = canvasInteractionOwner.value, sources = owner.pdf.getRecordingSources()
      if (owner !== canvasInteractionOwner.value || !commandHost.current()) return false
      modalRestoreFocus.delete('importRecording')
      sourceDraft.value = { sources, revision: owner.pdf.getRevision() }
      return true
    }
    case actions.replayRecording: {
      if (!prepareTool(command, () => canCopy.value && !recording.value && !!recordedSteps.value.length)) return false
      const owner = canvasInteractionOwner.value
      const result = owner.pdf.runSequence(recordedSteps.value)
      if (owner !== canvasInteractionOwner.value) return false
      if (!result.result) error.value = result.index < 0 ? '无法开始回放。' : `回放在第 ${result.index + 1} 步停止。`
      return result.result
    }
    case actions.inspectSignatures:
      if (!prepareTool(command, () => (!!sourceInformation.value || signingAvailable.value) && canView.value)) return false
      modalRestoreFocus.delete('certificate'); signatureReportOpen.value = true; return true
    case actions.versionHistory: {
      const session = remotePdf.value?.session
      if (!prepareTool(command, () => !!session && session === remotePdf.value?.session && canView.value)) return false
      modalRestoreFocus.delete('history'); versionsOpen.value = true; return true
    }
    case actions.information: return prepareTool(command, () => canView.value) && openInformation()
    case actions.setPageLayout:
      if (params.layout !== 'single' && params.layout !== 'continuous') return false
      if (layout.value === params.layout) return true
      if (!prepareCurrentInput() || actionLocked(command)) return false
      layout.value = params.layout
      return true
    case actions.replacePage:
    case actions.replaceDocument:
      return (params.pageId === undefined || params.pageId === currentId.value) && !findBar.value?.isComposing()
        && canSearch.value && replace(command === actions.replacePage ? 'page' : 'document')
    case actions.replaceSelection: {
      const selected = text.selectedText()
      if ((params.pageId !== undefined && params.pageId !== currentId.value) || !selected
        || !openFind(() => canEditContent.value && !actionLocked(command) && text.selectedText() === selected)) return false
      findQuery.value = selected
      findMatchCase.value = true
      findWholeWord.value = false
      replaceOpen.value = true
      return true
    }
    case actions.find: return openFind(() => !actionLocked(command))
    case actions.replace: return openReplace()
    case actions.findPrevious:
    case actions.findNext:
      return canSearch.value && !findBar.value?.isComposing() && stepFind(command === actions.findNext ? 1 : -1)
    case actions.closeFind:
      if (!findOpen.value || findBar.value?.isComposing()) return false
      closeFind(); return true
    case actions.toggleReplace:
      if (!findOpen.value || !canEditContent.value || findBar.value?.isComposing()) return false
      replaceOpen.value = !replaceOpen.value
      focusFindQuery()
      return true
    case actions.cancelReplacement:
      if (!replacing.value) return false
      cancelReplacement(); return true
    case actions.setZoom: return setZoom(params.zoom ?? params.value)
    case actions.moveStamp: {
      const stamp = selectedAnnotation.value, at = params.at
      if (!stampMovable.value || !at || stamp?.kind !== PdfAnnotationType.STAMP || params.value !== undefined && params.value !== stamp.id
        || params.pageId !== undefined && params.pageId !== currentId.value) return false
      const { width, height } = pageSize.value
      const target = projectAnnotationGesture(stamp, undefined, { x: stamp.bounds[0], y: stamp.bounds[1] }, { x: at[0], y: at[1] }, width, height)
      return annotation.moveStamp(stamp.id, target.bounds, revision.value)
    }
    case actions.annotationTransform: {
      const { pageId, objectId, value, annotationPlacement: frame } = params
      if (!pageId || !objectId || !frame && (typeof value !== 'string'
        || !['rotate-left', 'rotate-right', 'flip-horizontal', 'flip-vertical'].includes(value))) return false
      const canPlace = () => !frame || stampMovable.value && currentId.value === pageId && selectedAnnotation.value?.id === objectId
      if (!prepareTool(command, () => canEditAnnotations.value && !fillMode.value && canPlace() && pages.value.some(page => page.id === pageId)
        && props.pdf.getAnnotations(pageId).some(item => item.id === objectId && !item.readOnly && !item.locked && item.visible !== false
          && !item.parentId && (item.noteTransformable !== false || !!frame && !frame.angle) && item.stampTransformable !== false))) return false
      const page = props.pdf.getPageById(pageId)
      const handle = page?.getAnnotationElements().find(item => item.getId() === objectId)
      if (!page || !handle || !canPlace()) return false
      const placement = handle.getTransform()
      if (frame) {
        const { width, height, rotation } = page.getGeometry()
        const [w, h] = rotation % 180 === 0 ? [width, height] : [height, width]
        const [l, t, r, b] = frame.bounds
        handle.setTransform({ ...placement, left: l * w, top: t * h, width: (r - l) * w, height: (b - t) * h, rotation: frame.angle })
        return true
      }
      handle.setTransform({ ...placement,
        rotation: placement.rotation + (value === 'rotate-left' ? -90 : value === 'rotate-right' ? 90 : 0),
        flipX: value === 'flip-horizontal' ? !placement.flipX : placement.flipX,
        flipY: value === 'flip-vertical' ? !placement.flipY : placement.flipY })
      return true
    }
    case actions.annotationOrder: {
      const { pageId, objectId, value } = params
      if (!pageId || !objectId || typeof value !== 'string' || !['front', 'forward', 'back', 'backward'].includes(value)) return false
      if (!prepareTool(command, () => canEditAnnotations.value && !fillMode.value && pages.value.some(page => page.id === pageId)
        && props.pdf.getAnnotations(pageId).some(item => item.id === objectId && !item.readOnly && !item.locked))) return false
      const entries = props.pdf.getElementOrder(pageId), from = entries.findIndex(item => item.layer === 'annotation' && item.id === objectId)
      if (from < 0) return false
      const to = value === 'front' ? entries.length - 1 : value === 'back' ? 0 : from + (value === 'forward' ? 1 : -1)
      return props.pdf.moveElement(pageId, 'annotation', objectId, to)
    }
    case actions.annotationState: {
      const { pageId, objectId, value } = params
      if (!pageId || !objectId || (value !== 'hide' && value !== 'show' && value !== 'lock' && value !== 'unlock')) return false
      if (!prepareTool(command, () => canEditAnnotations.value && !fillMode.value && pages.value.some(page => page.id === pageId)
        && props.pdf.getAnnotations(pageId).some(item => item.id === objectId && !item.readOnly))) return false
      return props.pdf.updateAnnotation(pageId, objectId, value === 'show' || value === 'hide'
        ? { visible: value === 'show' } : { locked: value === 'lock' })
    }
    case actions.annotationPanel: {
      if (fillMode.value || !canView.value || params.value !== undefined && params.value !== 'open' && params.value !== 'close') return false
      const open = params.value === undefined ? !annotationPanelOpen.value : params.value === 'open'
      if (open === annotationPanelOpen.value) return true
      if (!prepareCurrentInput()) return false
      if (open) { content.stop(); redactionPanelOpen.value = false; contentPanelOpen.value = false }
      annotationPanelOpen.value = open
      if (!open) void nextTick(captureWorkbenchFocus())
      return true
    }
    case actions.cropImage: {
      const target = selectedObject.value
      if (!target?.image || params.value !== undefined && params.value !== target.id || params.objectId !== undefined && params.objectId !== target.id
        || !prepareTool(command, () => cropAvailable.value && !!selected.value && !annotationPanelOpen.value && !fillMode.value
          && selectedObject.value?.id === target.id && selectedObject.value?.image?.assetId === target.image?.assetId
          && (params.pageId === undefined || params.pageId === currentId.value))) return false
      const object = selectedObject.value
      if (!object?.image || !selected.value) return false
      contentPanelOpen.value = true
      imageCrop.value = createImageCrop(selected.value, object, object.image.crop, object.image.assetId)
      return true
    }
    case actions.objectState: {
      const { objectId, value, pageId } = params
      if (!objectId || pageId !== currentId.value || (value !== 'show' && value !== 'hide' && value !== 'lock' && value !== 'unlock')) return false
      const available = () => canEditContent.value && !fillMode.value && !annotationPanelOpen.value && !imageCrop.value
        && currentId.value === pageId && contentObjects.value.some(item => item.id === objectId)
      if (!prepareTool(command, available)) return false
      const patch = value === 'show' || value === 'hide' ? { visible: value === 'show' } : { locked: value === 'lock' }
      return props.pdf.updateContentObject(pageId, objectId, patch)
    }
    case actions.objectProperties: {
      if (!prepareTool(command, () => canView.value && !!selected.value && !fillMode.value
        && (params.pageId === undefined || params.pageId === currentId.value))) return false
      imageCrop.value = undefined
      const open = params.value === 'open' || !contentPanelOpen.value
      if (open) { annotationPanelOpen.value = false; redactionPanelOpen.value = false }
      contentPanelOpen.value = open
      if (!contentPanelOpen.value) void nextTick(captureWorkbenchFocus())
      return true
    }
    case actions.inkColor:
      return typeof params.value === 'string' && prepareTool(command, () => canEditAnnotations.value && annotationMode.value === PdfAnnotationType.INK
        && (params.pageId === undefined || params.pageId === currentId.value)) && annotation.setInkColor(params.value)
    case actions.clearInk:
      return prepareTool(command, () => clearInkAvailable.value && (params.pageId === undefined || params.pageId === currentId.value))
        && props.pdf.clearInk(currentId.value)
    case actions.formProperties:
      if (!fillMode.value || !prepareCurrentInput()) return false
      formProperties.value = !formProperties.value
      if (!formProperties.value) void nextTick(captureWorkbenchFocus())
      return true
    case actions.redactSelectedText:
      if (params.pageId !== undefined && params.pageId !== currentId.value || !redactions.add([{ pageId: currentId.value,
        regions: textRectangles.value, textSelection: true }])) return false
      text.clear(); return true
    case actions.redactSearchHit: {
      const match = findOutcome.value?.matches[findIndex.value]
      return !!match && (params.pageId === undefined || params.pageId === match.pageId)
        && redactions.add([{ pageId: match.pageId, regions: match.rectangles, textSelection: true }])
    }
    case actions.redactSearchAll:
      return !!findOutcome.value && !findOutcome.value.truncated && redactions.add(findOutcome.value.matches.map(match => ({
        pageId: match.pageId, regions: match.rectangles, textSelection: true,
      })))
    case actions.redactCurrentPage:
      return (params.pageId === undefined || params.pageId === currentId.value) && markWholePages([currentId.value])
    case actions.redactPageRange: return params.pageIds ? markWholePages(params.pageIds) : openRedactionRange()
    case actions.redactClear:
      if (!redactEnabled.value || redactionBusy.value || !redactionMarks.value.length) return false
      redactions.clear(); return true
    case actions.redactApply: return redactions.openApply()
    case actions.redactList: {
      if (!redactEnabled.value || !prepareCurrentInput()) return false
      const open = !redactionPanelOpen.value
      if (open) { annotationPanelOpen.value = false; contentPanelOpen.value = false }
      redactionPanelOpen.value = open
      if (!redactionPanelOpen.value) void nextTick(captureWorkbenchFocus())
      return true
    }
    case actions.selectRedactionMark: {
      const mark = redactionMarks.value.find(mark => mark.id === params.value)
      return !!mark && (params.pageId === undefined || mark.pageId === params.pageId) && selectRedactionMark(mark)
    }
    case actions.removeRedactionMark:
      if (redactionBusy.value || !redactEnabled.value || !redactionMarks.value.some(mark => mark.id === params.value)) return false
      redactions.remove(params.value as number)
      return true
    case actions.closeOrganizer: return closePageOrganizer()
    case actions.organizePages:
      if (!prepareTool(command, () => canView.value)) return false
      organizerRestoreFocus = undefined
      organizerOpen.value = true
      return true
    case actions.appendPdf: return openPageFiles(command, 'append', params.pageId ?? currentId.value, 'end')
    case actions.appendBefore: return openPageFiles(command, 'append', params.pageId ?? currentId.value, 'before')
    case actions.appendAfter: return openPageFiles(command, 'append', params.pageId ?? currentId.value, 'after')
    case actions.extractPages: return openPageFiles(command, 'extract', params.pageId ?? currentId.value, undefined, params.pageIds)
    case actions.splitPdf: return openPageFiles(command, 'split', params.pageId ?? currentId.value, undefined, params.pageIds)
    case actions.downloadFormats: return openPageFiles(command, 'download', params.pageId ?? currentId.value, undefined, params.pageIds)
    case actions.cropPage:
    case actions.pageSize: {
      const id = params.pageId ?? currentId.value
      return openPageTool(command, id, () => frameEnabled.value, () => pageFrame.open(command === actions.cropPage ? 'crop' : 'resize', id))
    }
    case actions.pageNumbers: return openPageNumbers(params.pageIds)
    case actions.copyPage:
      return params.pageIds === undefined || params.pageIds.length === 1
        ? pageCopy.copy(params.pageIds?.[0] ?? params.pageId ?? currentId.value) : false
    case actions.insertBefore: case actions.insertAfter: case actions.rotateLeft: case actions.rotateRight:
    case actions.moveEarlier: case actions.moveLater: case actions.remove: case actions.reorderPages:
      return editPage(command, params.pageId ?? currentId.value, params.pageIds)
    case actions.movePage:
      return params.pageIds === undefined && params.index !== undefined && params.index >= 0 && params.index < pages.value.length
        && pages.value[params.index]?.id !== (params.pageId ?? currentId.value)
        && commitPageEdit(command, { type: 'move', pageId: params.pageId ?? currentId.value, index: params.index }, params.pageId ?? currentId.value)
    case actions.first: return execute(actions.goToPage, { index: 0 })
    case actions.previous: return execute(actions.goToPage, { index: selectedIndex.value - 1 })
    case actions.next: return execute(actions.goToPage, { index: selectedIndex.value + 1 })
    case actions.last: return execute(actions.goToPage, { index: pages.value.length - 1 })
    case actions.fitPage: return execute(actions.setZoom, { zoom: 'fit-page' })
    case actions.fitWidth: return execute(actions.setZoom, { zoom: 'fit-width' })
    case actions.zoomIn: return stepZoom(10)
    case actions.zoomOut: return stepZoom(-10)
    case actions.goToPage: {
      cancelPaintNavigation()
      if (params.preserveScroll && (!continuous.value || !params.pageId || params.destination !== undefined)) return false
      let accepted = false
      if (params.destination !== undefined) {
        const page = params.pageId !== undefined ? pages.value.find(page => page.id === params.pageId)
          : pages.value[params.index ?? (typeof params.value === 'number' ? params.value - 1 : -1)]
        accepted = !!page && navigateDestination(page, params.destination, hostInputs.get(params)?.kind === 'pan-thumbnail' ? 0 : pageViewport.value.padding)
      } else if (params.pageId !== undefined) accepted = pick(params.pageId, true, !params.preserveScroll)
      else if (params.index !== undefined) accepted = navigate(params.index)
      else accepted = typeof params.value === 'number' && navigate(params.value - 1)
      if (accepted && organizerOpen.value && hostInputs.get(params)?.kind !== 'follow-page-edit') closePageOrganizer()
      return accepted
    }
    case actions.selectBookmark: return typeof params.value === 'string' && selectBookmark(params.value)
    case actions.addBookmark: return onBookmarkAction(command, 'add', params.value)
    case actions.addChildBookmark: return onBookmarkAction(command, 'child', params.value)
    case actions.editBookmark: return onBookmarkAction(command, 'edit', params.value)
    case actions.moveBookmark: return onBookmarkAction(command, 'move', params.value)
    case actions.removeBookmark: return onBookmarkAction(command, 'delete', params.value)
    case actions.navigateTableCell:
      return (params.value === 'forward' || params.value === 'backward') && navigateTableCell(params.value)
    case actions.splitTextRecord:
      return typeof params.selectionStart === 'number' && typeof params.selectionEnd === 'number'
        && inlineText.split(params.selectionStart, params.selectionEnd)
    case actions.navigateTextRecord:
      return (params.value === 'forward' || params.value === 'backward') && inlineText.navigate(params.value, params.selectionStart, params.selectionEnd)
    case actions.deleteTextRecordBoundary:
      return (params.value === 'forward' || params.value === 'backward') && typeof params.selectionStart === 'number'
        && inlineText.deleteBoundary(params.value, params.selectionStart, params.selectionEnd)
    case actions.clearFormatting: return clearFormatting()
    case actions.cancelFormatPainter:
      if (!formatPainter.value) return false
      formatPainter.value = undefined
      return true
    case actions.formatPainter: return startFormatPainter()
    case actions.formatPainterContinuous: return startFormatPainter(true)
    case actions.textFont: return typeof params.value === 'string' && patchSelectedText(command, { fontName: params.value })
    case actions.textSize: return typeof params.value === 'number' && patchSelectedText(command, { fontSize: params.value })
    case actions.textBold: return patchSelectedText(command, { bold: !selectedTextFormatting.value?.bold })
    case actions.textItalic: return patchSelectedText(command, { italic: !selectedTextFormatting.value?.italic })
    case actions.textUnderline: return patchSelectedText(command, { underline: !selectedTextFormatting.value?.underline })
    case actions.textStrikeout: return patchSelectedText(command, { strikeout: !selectedTextFormatting.value?.strikeout })
    case actions.textSubscript:
      return patchSelectedText(command, { baseline: selectedTextFormatting.value?.baseline === 'subscript' ? 'normal' : 'subscript' })
    case actions.textSuperscript:
      return patchSelectedText(command, { baseline: selectedTextFormatting.value?.baseline === 'superscript' ? 'normal' : 'superscript' })
    case actions.textColor:
      return typeof params.value === 'string' && patchSelectedText(command, { textColor: pdfStructuredRgb(params.value) })
    case actions.textBackgroundColor:
      return typeof params.value === 'string' && patchSelectedText(command, { textBackgroundColor: params.value === 'none' ? null : pdfStructuredRgb(params.value) })
    case actions.textOrderList:
    case actions.textBulletList: return patchSelectedTextList(command, params.value)
    case actions.textAlign:
      return (params.value === 'left' || params.value === 'center' || params.value === 'right' || params.value === 'justify')
        && patchSelectedText(command, { alignment: params.value })
    case actions.tableVerticalAlign:
      return (params.value === 'top' || params.value === 'middle' || params.value === 'bottom') && patchSelectedTable(command, { verticalAlign: params.value })
    case actions.tableCellFill:
      return typeof params.value === 'string' && patchSelectedTable(command, { fill: annotationHex(pdfStructuredRgb(params.value)) })
    case actions.tableTheme: {
      const body = inlineDraft.value?.body ?? selectedObject.value?.body
      if (body?.kind !== PdfObjectKind.TABLE || params.objectId !== undefined && params.objectId !== selectedObject.value?.id) return false
      if (params.tableTheme) return patchSelectedTable(command, undefined, params.tableTheme)
      if (typeof params.value !== 'string' || !isPdfTableThemePreset(params.value) && !PDF_TABLE_THEMES.some(theme => theme === params.value)) return false
      const { snapshot: _snapshot, ...theme } = body.theme ?? {}
      return patchSelectedTable(command, undefined, { ...theme, styleId: params.value })
    }
  }
  if (pageInsertionActions.has(command)) {
    const owner = canvasInteractionOwner.value, page = currentId.value, targetId = selectedObject.value?.id
    const permitted = () => owner === canvasInteractionOwner.value && !modalOpen.value && !!page && page === currentId.value
      && (params.pageId === undefined || params.pageId === page) && canEditContent.value && !actionLocked(command)
      && (command !== actions.replaceImage || selectedObject.value?.kind === PdfObjectKind.IMAGE && selectedObject.value.id === targetId)
      && (command !== actions.replaceImage && command !== actions.insertImage || !imageBusy.value && !imageRequest.value)
    if (!permitted()) return false
    if (command === actions.insertTextBox && params.value !== undefined && params.value !== 'horizontal-tb' && params.value !== 'vertical-rl') return false
    if (command === actions.insertTable) pdfTableSize(params.rows ?? 3, params.columns ?? 4)
    if (command === actions.insertContentList && params.value !== undefined && params.value !== 'ordered' && params.value !== 'unordered' && !PDF_LIST_PRESETS.includes(params.value as PdfListPreset)) return false
    if (!prepareCurrentInput() || !permitted()) return false
    switch (command) {
      case actions.insertWordArt: {
        const target = props.pdf.getPageById(page)
        if (!target) return false
        const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
        const art = target.insertWordArt({ text: '艺术字', preset: 'textArchUp' })
        if (props.pdf === pdf && props.studio === studio && studio.currentUserId === user && currentId.value === page && canEditContent.value) {
          formatPainter.value = undefined
          content.select(art.getId(), true)
        }
        return true
      }
      case actions.insertLink:
        redactions.stopDrawing(); formDesign.stop(); content.stop(); annotation.stop()
        formatPainter.value = undefined
        return beginLink()
      case actions.insertDefaultTextBox: {
        const target = props.pdf.getPageById(page)
        if (!target || actionLocked(actions.insertTextBox) || actionLocked(actions.editTextBox)) return false
        const pdf = props.pdf, studio = props.studio, user = studio.currentUserId
        const box = target.insertTextBox({ text: '' })
        if (props.pdf === pdf && props.studio === studio && studio.currentUserId === user && currentId.value === page && canEditContent.value) {
          formatPainter.value = undefined
          if (content.select(box.getId(), false)) requestObjectEditor(box.getId())
        }
        return true
      }
      case actions.insertTextBox: {
        if (objectMode.value !== PdfObjectKind.TEXT && !content.activate(PdfObjectKind.TEXT)) return false
        textWritingMode.value = params.value === 'vertical-rl' ? 'vertical-rl' : 'horizontal-tb'
        return true
      }
      case actions.insertRectangle: return content.activate('rectangle')
      case actions.insertEllipse: return content.activate('ellipse')
      case actions.insertLine: return content.activate('line')
      case actions.insertImage: return content.chooseImage()
      case actions.replaceImage: return content.chooseImage(true)
      case actions.insertDivider: return content.insertDivider()
      case actions.insertParagraph: return startStructuredTool(defaultPdfStructuredContent('paragraph'))
      case actions.insertContentList: {
        const preset = params.value === 'ordered' ? 'orderedDecimalDot' : !params.value || params.value === 'unordered' ? 'unorderedDisc' : params.value as PdfListPreset
        const ordered = preset.startsWith('ordered')
        return startStructuredTool({ kind: 'list', listKind: ordered ? 'ordered' : 'unordered',
          preset, startNumber: 1,
          items: [{ id: 'item-1', text: '', level: 0 }] })
      }
      case actions.insertTable: {
        const rows = params.rows ?? 3, columns = params.columns ?? 4
        return startStructuredTool(newPdfTable(rows, columns, [], { padding: { top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 } }))
      }
    }
  }
  // Changing tools must publish the live editor draft before its owner is reset.
  if (command === actions.fillForms && !fillMode.value && (!canFillForms.value || !form.hasTargets.value)) return false
  if (selectionModeActions.has(command)) {
    const current = () => (params.pageId === undefined || params.pageId === currentId.value) && selectionModeAvailable(command)
    if (!prepareTool(command, current)) return false
    if (command === actions.selectObject) return content.activate(PDF_SELECT_OBJECT_TOOL)
    return setReadingTool(command === actions.hand ? 'hand' : 'select')
  }
  if (inputCommitActions.has(command)) {
    const owner = canvasInteractionOwner.value, pageId = currentId.value
    if (!prepareCurrentInput() || canvasInteractionOwner.value !== owner || currentId.value !== pageId
      || !commandHost.current() || modalOpen.value || actionLocked(command)) return false
  }
  switch (command) {
    case actions.fillForms: {
      const owner = canvasInteractionOwner.value, pageId = currentId.value
      formDesign.stop()
      return owner === canvasInteractionOwner.value && currentId.value === pageId && !modalOpen.value && form.toggle()
    }
    case actions.designForm: return formDesign.toggle()
    case actions.redactRegion: return !modalOpen.value && redactions.toggleDrawing()
    case actions.toggleEditMode:
      if (!(canEdit.value || canAssemble.value) || !setReadingTool('select')) return false
      editingMode.value = !editingMode.value
      tab.value = 'home'
      if (editingMode.value && canEditContent.value) content.activate(PDF_SELECT_OBJECT_TOOL)
      return true
    case actions.selectAllText:
      if (params.pageId !== undefined && params.pageId !== currentId.value || !text.selectAll()) return false
      focus()
      return true
  }
  return performAction(command, params)
}

const organizerActions = new Set<PdfWorkbenchAction>([
  actions.print, actions.extractPages, actions.splitPdf, actions.downloadFormats,
  actions.closeOrganizer, actions.goToPage, actions.setZoom, actions.pageNumbers, actions.insertBefore, actions.insertAfter,
  actions.copyPage,
  actions.rotateLeft, actions.rotateRight, actions.moveEarlier, actions.moveLater, actions.movePage, actions.remove, actions.reorderPages,
])

const fieldInsertionTools: Readonly<Partial<Record<PdfWorkbenchAction, Parameters<typeof formDesign.begin>[0]>>> = {
  [actions.insertFormText]: 'text', [actions.insertCheckbox]: 'checkbox', [actions.insertRadio]: 'radio',
  [actions.insertDropdown]: 'dropdown', [actions.insertList]: 'list',
}

const activeFormattingActions = new Set<PdfWorkbenchAction>([
  actions.clearFormatting, actions.formatPainter, actions.formatPainterContinuous, actions.cancelFormatPainter,
  actions.textFont, actions.textSize, actions.textBold, actions.textItalic, actions.textAlign,
  actions.textUnderline, actions.textStrikeout, actions.textColor, actions.tableTheme, actions.tableVerticalAlign, actions.tableCellFill,
  actions.splitTextRecord, actions.navigateTextRecord, actions.deleteTextRecordBoundary, actions.navigateTableCell,
])

const objectSelectionActions = new Set<PdfWorkbenchAction>([
  actions.nudgeObject, actions.objectFront, actions.objectBack, actions.objectForward, actions.objectBackward, actions.removeObject,
  actions.rotateImageLeft, actions.rotateImageRight, actions.flipImageHorizontal, actions.flipImageVertical,
])

const annotationTools: Readonly<Partial<Record<PdfWorkbenchAction, PdfAnnotationKind>>> = {
  [actions.annotationHighlight]: 'highlight', [actions.annotationUnderline]: 'underline', [actions.annotationStrikeout]: 'strikeout',
  [actions.annotationSquiggly]: 'squiggly', [actions.annotationInk]: 'ink', [actions.annotationText]: 'text', [actions.annotationStamp]: 'stamp',
}

const pageInsertionActions = new Set<PdfWorkbenchAction>([
  actions.insertDefaultTextBox, actions.insertTextBox, actions.insertImage, actions.replaceImage, actions.insertRectangle, actions.insertEllipse,
  actions.insertLine, actions.insertDivider, actions.insertParagraph, actions.insertContentList, actions.insertTable, actions.insertWordArt, actions.insertLink,
])

const selectionModeActions = new Set<PdfWorkbenchAction>([actions.selectText, actions.hand, actions.selectObject])

const inputCommitActions = new Set<PdfWorkbenchAction>([
  actions.toggleEditMode,
  actions.annotationSettings, actions.fillForms, actions.designForm, actions.redactRegion,
])

function performAction(command: PdfWorkbenchAction, params: Readonly<PdfWorkbenchActionParams>): boolean {
  switch (command) {
    case actions.fileTools:
      if (!canView.value) return false
      openAuxiliary('file'); return true
    case actions.formTools:
      if (!formDesignEnabled.value && !formFields.value.length && !formActions.value.length) return false
      openAuxiliary('forms'); return true
    case actions.redactionTools:
      if (!redactEnabled.value) return false
      openAuxiliary('redact'); return true
    case actions.annotationSettings:
      if (fillMode.value || !annotation.settings()) return false
      if (drawingLink.value) cancelLink(false)
      content.stop(); return true
    case actions.toggleAnnotations:
      annotation.stop(); showAnnotations.value = !showAnnotations.value; return true
    case actions.annotationScope:
      if (params.value !== 'current' && params.value !== 'all') return false
      annotationScope.value = params.value; return true
    case actions.selectAnnotation: {
      const id = params.value, page = params.pageId ?? currentId.value
      if (typeof id !== 'string') return false
      if (params.openPanel === undefined) return annotationPanelAction(command, page, id)
      // Pointer selection must settle synchronously before granting capture.
      if (!prepareTool(command, () => currentId.value === page && !fillMode.value && showAnnotations.value
        && annotations.value.some(item => item.id === id))) return false
      annotation.select(id, params.openPanel)
      if (!params.openPanel) focus()
      return currentId.value === page && selectedAnnotation.value?.id === id && !actionLocked(command)
    }
    case actions.editAnnotation:
    case actions.removeAnnotation:
    case actions.replyAnnotation:
    case actions.resolveAnnotation:
      return typeof params.value === 'string' && annotationPanelAction(command, params.pageId ?? currentId.value, params.value)
    case actions.submitForm: return typeof params.value === 'string' && submitForm(params.value, params.pageId, params.widgetPoint)
    case actions.removeFormField: return (params.pageId === undefined || params.pageId === currentId.value) && formDesign.remove()
    case actions.thumbnails: toggleSidebar('thumbnails'); return true
    case actions.outline: toggleSidebar('outline'); return true
    default: return false
  }
}

function selectedTextRecordId(): string | undefined {
  const body = selectedObject.value?.body, cell = content.selectedCell.value
  if (body?.kind !== PdfObjectKind.TABLE || !cell) return undefined
  const range = pdfTableRangeAtCell(body, cell)
  return body.cells[range.top * body.columnCount + range.left]?.id
}

function patchSelectedText(command: PdfWorkbenchAction, patch: Pick<Partial<PdfContentObjectInput>, 'fontName' | 'fontSize' | 'bold' | 'italic' | 'underline' | 'strikeout' | 'baseline' | 'textBackgroundColor' | 'textColor' | 'alignment'>): boolean {
  const object = selectedObject.value
  if (!canEditContent.value || !object || object.kind !== PdfObjectKind.TEXT && !pdfStructuredKind(object.kind)
    || inlineText.busy.value || inlineDraft.value?.composing || actionLocked(PDF_COMMANDS.updateContentObject)) return false
  const style = { ...(patch.fontName !== undefined ? { fontFamily: patch.fontName } : {}),
    ...(patch.fontSize !== undefined ? { fontSize: patch.fontSize } : {}), ...(patch.bold !== undefined ? { bold: patch.bold } : {}),
    ...(patch.italic !== undefined ? { italic: patch.italic } : {}), ...(patch.underline !== undefined ? { underline: patch.underline } : {}),
    ...(patch.strikeout !== undefined ? { strikeout: patch.strikeout } : {}), ...(patch.textColor !== undefined ? { fill: patch.textColor } : {}),
    ...(patch.baseline === undefined ? {} : { baseline: patch.baseline }),
    ...(patch.textBackgroundColor === undefined ? {} : { textBackgroundColor: patch.textBackgroundColor }) }
  const paragraph = patch.alignment !== undefined ? { align: patch.alignment } : undefined
  if (inlineDraft.value?.body && inlineDraft.value.object.id === object.id) {
    return paragraph ? inlineText.formatParagraph(paragraph) : inlineText.formatText(style)
  }
  const pdf = props.pdf, studio = props.studio, user = studio.currentUserId, page = currentId.value, recordId = selectedTextRecordId()
  if (!prepareCurrentInput() || props.pdf !== pdf || props.studio !== studio || studio.currentUserId !== user
    || page !== currentId.value || modalOpen.value || actionLocked(command) || !canEditContent.value
    || selectedObject.value?.id !== object.id || selectedTextRecordId() !== recordId) return false
  const current = selectedObject.value
  return content.patch(current.id, current.body ? { ...(recordId === undefined ? patch : {}),
    body: formatPdfStructuredText(current.body, style, paragraph, recordId) } : patch, revision.value, true)
}

function patchSelectedTextList(command: PdfWorkbenchAction, setting: string | number | undefined): boolean {
  const object = selectedObject.value, owner = canvasInteractionOwner.value, page = currentId.value
  if (!object || object.wordArt || object.kind !== PdfObjectKind.TEXT && !pdfStructuredKind(object.kind)) return false
  const editing = inlineDraft.value, recordId = editing?.object.id === object.id ? editing.recordId : selectedTextRecordId()
  const current = () => selectedObject.value?.id === object.id && owner === canvasInteractionOwner.value && currentId.value === page
    && canEditContent.value && !modalOpen.value && !inlineText.busy.value && !inlineDraft.value?.composing && !actionLocked(command)
  if (!current()) return false
  const kind = command === actions.textOrderList ? 'ordered' : 'unordered'
  const body = editing?.object.id === object.id && editing.body ? editing.body : object.body ?? pdfTextBoxContent(object.text)
  const preset = setting === undefined ? kind === 'ordered' ? 'orderedDecimalDot' : 'unorderedDisc'
    : PDF_LIST_PRESETS.find(preset => preset === setting && preset.startsWith('ordered') === (kind === 'ordered'))
  if (!preset) return false
  const existing = recordId ? pdfTextRecordListStyle(body, recordId) : undefined
  const style: PdfTextListStyle | null = setting === undefined && selectedTextFormatting.value?.listKind === kind ? null
    : { kind, preset, ...(existing?.level === undefined ? {} : { level: existing.level }),
      ...(existing?.kind === kind && existing.startNumber !== undefined ? { startNumber: existing.startNumber } : {}) }
  if (editing?.object.id === object.id && editing.body) return inlineText.formatList(style)
  if (!prepareCurrentInput() || !current() || selectedTextRecordId() !== recordId) return false
  const target = selectedObject.value!
  const targetBody = target.body ?? pdfTextBoxContent(target.text)
  return content.patch(target.id, { body: formatPdfTextList(targetBody, style, recordId) }, revision.value, true)
}

function patchSelectedTable(command: PdfWorkbenchAction, style?: PdfTableCellStyle, theme?: PdfTableTheme): boolean {
  const object = selectedObject.value, owner = canvasInteractionOwner.value, page = currentId.value
  const editing = inlineDraft.value, record = editing?.object.id === object?.id ? editing?.recordId : selectedTextRecordId()
  const current = () => !!object && selectedObject.value?.id === object.id && object.body?.kind === PdfObjectKind.TABLE
    && owner === canvasInteractionOwner.value && currentId.value === page && canEditContent.value && !modalOpen.value
    && !inlineText.busy.value && !inlineDraft.value?.composing && !actionLocked(command)
  if (!current()) return false
  if (editing?.body?.kind === PdfObjectKind.TABLE && editing.object.id === object!.id) return inlineText.formatTable(style, theme)
  if (!prepareCurrentInput() || !current()) return false
  const body = selectedObject.value!.body
  if (body?.kind !== PdfObjectKind.TABLE) return false
  if (style && !record) return false
  const next = style ? formatPdfTableCell(body, record!, style) : { ...body, theme }
  return content.patch(object!.id, { body: next }, revision.value, true)
}

function navigateTableCell(direction: 'forward' | 'backward'): boolean {
  const owner = canvasInteractionOwner.value, page = currentId.value, id = selectedObject.value?.id, record = selectedTextRecordId()
  const current = () => !!id && !!record && canvasInteractionOwner.value === owner && page === currentId.value
    && id === selectedObject.value?.id && record === selectedTextRecordId() && canEditContent.value
    && !modalOpen.value && !actionLocked(actions.navigateTableCell)
  if (!current() || !prepareCurrentInput() || !current()) return false
  const object = selectedObject.value, cell = content.selectedCell.value
  if (object?.body?.kind !== PdfObjectKind.TABLE || !cell) return false
  const next = navigatePdfTableCell(object.body, cell, direction)
  if (next.table !== object.body) {
    if (!content.patch(object.id, { body: next.table })) return false
    // The row was appended. Its command listener may already have moved focus.
    if (!current()) return true
  }
  content.selectCell(next.cell)
  focus()
  return true
}

const commandHost: PdfWorkbenchHost = {
  current: () => !!root.value?.isConnected && canView.value && !props.studio.isDisposed
    && extensions.value?.isUIVisible('global') !== false && extensions.value?.isUIVisible('unit') !== false,
  focused: () => !!root.value?.contains(root.value.ownerDocument.activeElement),
  capture: () => {
    const page = currentId.value, mode = editingMode.value, filling = fillMode.value, modal = modalOpen.value
    const object = selectedObject.value?.id, textSelection = textRectangles.value, link = selectedLinkId.value, tool = objectMode.value
    const bookmark = selectedBookmark.value, panel = sidebar.value
    const viewZoom = zoom.value, viewLayout = layout.value, request = scrollRequest.value
    const organizer = organizerOpen.value, otherModal = otherModalOpen.value
    const annotationId = selectedAnnotation.value?.id, mark = selectedRedactionMark.value, marks = redactionMarks.value
    const panels = [annotationPanelOpen.value, contentPanelOpen.value, formProperties.value, redactionPanelOpen.value]
    const editing = inlineDraft.value, selection = inlineText.selection.value, insertion = inlineText.insertionStyle.value
    const cell = content.selectedCell.value, painter = formatPainter.value
    return () => painter === formatPainter.value && currentId.value === page && editingMode.value === mode && fillMode.value === filling && modalOpen.value === modal
      && selectedLinkId.value === link && objectMode.value === tool
      && selectedObject.value?.id === object && textRectangles.value === textSelection
      && selectedBookmark.value === bookmark && sidebar.value === panel
      && zoom.value === viewZoom && layout.value === viewLayout && scrollRequest.value === request
      && organizerOpen.value === organizer && otherModalOpen.value === otherModal
      && selectedAnnotation.value?.id === annotationId && selectedRedactionMark.value === mark && redactionMarks.value === marks
      && inlineDraft.value === editing && inlineText.selection.value === selection && inlineText.insertionStyle.value === insertion
      && content.selectedCell.value === cell
      && [annotationPanelOpen.value, contentPanelOpen.value, formProperties.value, redactionPanelOpen.value].every((value, index) => value === panels[index])
  },
  run: workbenchAction,
  prepareSequence: () => !modalOpen.value && !actionLocked(PDF_COMMANDS.runSequence) && prepareCurrentInput()
    && !modalOpen.value && !actionLocked(PDF_COMMANDS.runSequence),
  prepareOutput: prepareCurrentInput,
}

watch([() => props.studio, unitId], ([studio, id], _previous, cleanup) => {
  if (studio.isDisposed) return
  const registration = pdfUnitsFor(studio).workbench.bind(id, commandHost)
  cleanup(() => registration.dispose())
}, { immediate: true })
// The shared Univer-style ribbon owns overflow and the classic/grid layout.
function item(id: string, title: string, icon: Component, disabled = false, showLabel = false): RibbonItem {
  return { id, title, icon, disabled: disabled || actionLocked(id), showLabel, type: 'button', commandId: id, params: { unitId: unitId.value } }
}



const pageCopy = usePdfPageCopy({
  context: () => ({ pdf: props.pdf, studio: props.studio, user: props.studio.currentUserId, revision: revision.value,
    pageId: currentId.value, root: root.value, organizer: organizerOpen.value, scrollRequest: scrollRequest.value, zoom: zoom.value, layout: layout.value }),
  captureView: () => commandHost.capture(), current: () => commandHost.current(), prepare: prepareCurrentInput,
  enabled: () => canOrganizePages.value && canCopy.value && props.pdf.can('copy') && props.pdf.can('assemble')
    && pages.value.length < 4000 && !actionLocked(actions.copyPage) && !otherModalOpen.value,
  clearError: () => { error.value = '' }, report,
})
const { busy: pageCopyBusy, warnings: pageCopyWarnings } = pageCopy
const nativeCopyEnabled = computed(() => canOrganizePages.value && canCopy.value && pages.value.length < 4000 && !pageCopyBusy.value
  && !actionLocked(actions.copyPage))

function actionLocked(id: string): boolean {
  if (readingTool.value === 'hand' && viewBlockedInserts.has(id)) return true
  const dependency = id === actions.save && remotePdf.value?.session ? undefined : isPdfWorkbenchAction(id) ? actionDependencies[id] : undefined
  return props.studio.getCommandDisabledReasons(id, unitId.value).length > 0
    || !!dependency && props.studio.getCommandDisabledReasons(dependency, unitId.value).length > 0
}

function placed(control: RibbonItem, row: number, column: number, rowSpan = 1): RibbonItem {
  return { ...control, gridLayout: { ...control.gridLayout, row, column, rowSpan, showLabel: control.showLabel } }
}

function numberItem(id: PdfWorkbenchAction, title: string, value: number | undefined, min: number, max: number, disabled = false, presets: number[] = []): RibbonItem {
  return { id, title, type: 'select', commandId: id, value, options: presets.map(value => ({ value, label: String(value) })),
    disabled: disabled || actionLocked(id), edit: { kind: 'number', min, max }, valueParams: value => ({ unitId: unitId.value, value }) }
}

function colorItem(id: PdfWorkbenchAction, title: string, value: string | undefined, disabled: boolean): RibbonItem {
  return { ...item(id, title, Palette, disabled, true), type: 'menu', swatch: value, popupComponent: PdfRibbonColorPicker,
    popupCommandId: id, popupProps: { label: title, value, owner: ribbonColorOwner.value, getOwner: () => ribbonColorOwner.value } }
}

function textFormatting(): RibbonGroup[] {
  const value = selectedTextFormatting.value
  const fonts = pdfFontFamilyOptions(value?.fontName, pdfFontList.value)
  const disabled = !canEditContent.value || !value || inlineText.busy.value || !!inlineDraft.value?.composing
  const alignments = [['left', '居左'], ['center', '居中'], ['right', '居右'], ['justify', '两端对齐']] as const
  const listItem = (id: PdfWorkbenchAction, title: string, kind: 'ordered' | 'unordered', icon: Component): RibbonItem => ({
    ...item(id, title, icon, disabled), type: 'split', activated: value?.listKind === kind,
    children: PDF_LIST_PRESETS.filter(preset => preset.startsWith('ordered') === (kind === 'ordered')).map(preset => ({
      ...item(`${id}.${preset}`, pdfListPresetTitle(preset), icon, disabled || actionLocked(id)),
      commandId: id, activated: value?.listKind === kind && value.listPreset === preset, params: { unitId: unitId.value, value: preset },
    })),
  })
  const textColor = colorItem(actions.textColor, '文字颜色', value?.textColor, disabled)
  const background = colorItem(actions.textBackgroundColor, '文字背景颜色', value?.textBackgroundColor ?? undefined, disabled)
  return [
    { id: 'pdf-text-font', title: '字体', items: [
      placed({ id: actions.textFont, title: '字体名称', type: 'select', commandId: actions.textFont, order: 7, width: 140, edit: { kind: 'font' },
        gridLayout: { row: 1, column: 3, columnSpan: 4, width: 140, minWidth: 124 },
        value: value?.fontName, options: fonts,
        disabled: disabled || actionLocked(actions.textFont), valueParams: value => ({ unitId: unitId.value, value }) }, 1, 3),
      placed({ ...numberItem(actions.textSize, '字号', value?.fontSize, 1, 288, disabled, [...PDF_FONT_SIZE_PRESETS]),
        order: 6, width: 84, gridLayout: { row: 1, column: 7, columnSpan: 2, width: 84, minWidth: 80 } }, 1, 7),
      placed({ ...item(actions.textBold, '粗体', Bold, disabled), order: 0, activated: value?.bold, gridLayout: { row: 2, column: 1, width: 32, minWidth: 28 } }, 2, 1),
      placed({ ...item(actions.textItalic, '斜体', Italic, disabled), order: 1, activated: value?.italic, gridLayout: { row: 2, column: 2, width: 32, minWidth: 28 } }, 2, 2),
      placed({ ...item(actions.textUnderline, '下划线', Underline, disabled), order: 2, activated: value?.underline, gridLayout: { row: 2, column: 3, width: 32, minWidth: 28 } }, 2, 3),
      placed({ ...item(actions.textStrikeout, '删除线', Strikethrough, disabled), order: 3, activated: value?.strikeout, gridLayout: { row: 2, column: 4, width: 32, minWidth: 28 } }, 2, 4),
      placed({ ...item(actions.textSubscript, '下标', Subscript, disabled), order: 4, activated: value?.baseline === 'subscript', gridLayout: { row: 2, column: 6, width: 32, minWidth: 28 } }, 2, 6),
      placed({ ...item(actions.textSuperscript, '上标', Superscript, disabled), order: 5, activated: value?.baseline === 'superscript', gridLayout: { row: 2, column: 5, width: 32, minWidth: 28 } }, 2, 5),
      placed({ ...textColor, type: 'split', order: 8, params: { unitId: unitId.value, value: value?.textColor ?? '#000000' },
        popupProps: { ...textColor.popupProps, resetValue: '#000000', resetLabel: '自动颜色' }, gridLayout: { row: 2, column: 8, width: 40, minWidth: 38 } }, 2, 8),
      placed({ ...background, type: 'split', order: 9, params: { unitId: unitId.value, value: value?.textBackgroundColor ?? ribbonPrimaryColor.value },
        popupProps: { ...background.popupProps, resetValue: 'none', resetLabel: '无背景颜色' }, gridLayout: { row: 2, column: 7, width: 40, minWidth: 38 } }, 2, 7),
    ] },
    { id: 'pdf-text-paragraph', title: '段落', items: [
      placed({ ...item(actions.textAlign, '水平对齐', AlignCenter, disabled, true), type: 'menu', order: 2,
        children: alignments.map(([alignment, title]) => ({ id: `${actions.textAlign}.${alignment}`, title, type: 'button',
          disabled: disabled || actionLocked(actions.textAlign), activated: value?.alignment === alignment,
          commandId: actions.textAlign, params: { unitId: unitId.value, value: alignment } })) }, 1, 1),
      placed({ ...listItem(actions.textOrderList, '编号', 'ordered', ListOrdered), order: 7 }, 2, 1),
      placed({ ...listItem(actions.textBulletList, '项目符号', 'unordered', List), order: 8 }, 1, 2),
    ] },
  ]
}

function pdfListPresetTitle(preset: PdfListPreset): string {
  const labels: Readonly<Record<PdfListPreset, string>> = {
    unorderedDisc: '实心圆', unorderedCircle: '空心圆', unorderedSquare: '方块', unorderedDiamond: '菱形', unorderedCheck: '勾选', unorderedArrow: '箭头',
    orderedDecimalDot: '1. 2. 3.', orderedDecimalParen: '1) 2) 3)', orderedMultilevel: '1. 1.1. 1.1.1.',
    orderedAlpha: 'a. b. c.', orderedNumberAlpha: '1. a. i.', orderedDecimalZero: '01. 02. 03.',
  }
  return labels[preset]
}

function annotationItem(id: string, title: string, icon: Component, kind: PdfAnnotationKind, disabled: boolean): RibbonItem {
  return { ...item(id, title, icon, disabled, true), activated: annotationMode.value === kind }
}

function stampItem(disabled: boolean): RibbonItem {
  const last = PDF_BUILTIN_STAMPS.find(stamp => stamp.name === lastStamp.value)
  return {
    ...item(actions.annotationStamp, '图章', Stamp, disabled
      || !!props.studio.getCommandDisabledReasons(PDF_COMMANDS.addAnnotation, unitId.value).length, true),
    type: 'split', tooltip: last ? `插入图章 · ${last.label}` : undefined,
    children: [...PDF_STAMP_GROUPS.map(group => ({
      id: `${actions.annotationStamp}.${group.id}`, title: group.title, type: 'menu' as const,
      children: PDF_BUILTIN_STAMPS.filter(stamp => stamp.group === group.id).map(stamp => ({
        id: `${actions.annotationStamp}.${stamp.name}`, title: stamp.label, type: 'button' as const, commandId: actions.annotationStamp,
        swatch: annotationHex(stamp.color), activated: stamp.name === lastStamp.value, params: { unitId: unitId.value, stampName: stamp.name },
      })),
    })), {
      id: `${actions.annotationStamp}.${PDF_CUSTOM_TEXT_STAMP}`, title: '自定义文字图章', type: 'button' as const, commandId: actions.annotationStamp,
      params: { unitId: unitId.value, stampName: PDF_CUSTOM_TEXT_STAMP },
    }, {
      id: `${actions.annotationStamp}.${PDF_CUSTOM_IMAGE_STAMP}`, title: '自定义图片图章', type: 'button' as const, commandId: actions.annotationStamp,
      disabled: !!props.studio.getCommandDisabledReasons(PDF_COMMANDS.addImageStamp, unitId.value).length,
      params: { unitId: unitId.value, stampName: PDF_CUSTOM_IMAGE_STAMP },
    }],
  }
}

// Fixed pdfs-ui 1.6.3 Jm/Lm/px plus shared OSS ribbon schemas. ESM is static
// reference only; dynamic text schema expansions retain explicit audit gaps.
const tabs = computed<RibbonTab[]>(() => {
  const index = selectedIndex.value
  const editing = canEditContent.value && index >= 0
  const organizing = canOrganizePages.value && index >= 0
  const annotating = canEditAnnotations.value && index >= 0
  const formToolsAvailable = formDesignEnabled.value || formFields.value.length > 0 || formActions.value.length > 0
  const beforePage = item(actions.insertBefore, '在前面插入空白页', Plus, !organizing || pages.value.length >= 4000, true)
  const afterPage = item(actions.insertAfter, '在后面插入空白页', Plus, !organizing || pages.value.length >= 4000, true)
  const appendPage = item(actions.appendAfter, '从 PDF 插入页面', FileUp, !nativeAppendEnabled.value, true)
  const pageItems = [beforePage, afterPage, appendPage, item(actions.pageNumbers, '页码', FileText, !editing, true)]
  const textBox: RibbonItem = { ...item(actions.insertTextBox, '插入文本框', Type, !editing, true), type: 'menu', activated: objectMode.value === PdfObjectKind.TEXT, tooltip: '选择文字方向后，单击页面输入或拖动指定文本框大小',
    children: (['horizontal-tb', 'vertical-rl'] as const).map(value => ({
      ...item(actions.insertTextBox, value === 'horizontal-tb' ? '横排文本框' : '竖排文本框', Type, !editing),
      id: 'pdf-text-box-' + value, params: { unitId: unitId.value, value }, activated: objectMode.value === PdfObjectKind.TEXT && value === textWritingMode.value,
    })) }
  const image = { ...item(actions.insertImage, '插入图片', ImagePlus, !editing || imageBusy.value, true), activated: objectMode.value === PdfObjectKind.IMAGE }
  const shapeItems = [
    { ...item(actions.insertRectangle, '矩形', Square, !editing, true), activated: objectMode.value === PdfObjectKind.RECTANGLE },
    { ...item(actions.insertEllipse, '椭圆', Circle, !editing, true), activated: objectMode.value === PdfObjectKind.ELLIPSE },
    { ...item(actions.insertLine, '直线', Minus, !editing, true), activated: objectMode.value === PdfObjectKind.LINE },
  ]
  const fitItems = [
    placed({ ...item(actions.fitPage, '适合页面', FileText, !canView.value, true), activated: zoom.value === 'fit-page' }, 1, 1),
    placed({ ...item(actions.fitWidth, '适合宽度', PanelLeft, !canView.value, true), activated: zoom.value === 'fit-width' }, 2, 1),
  ]
  return [
    { id: 'file', title: '文件', order: 5, hidden: auxiliaryTab.value !== 'file', contextual: true, groups: [
      { id: 'pdf-file-output', title: '保存与打印', items: [
        item(actions.save, '保存 PDF', Save, remotePdf.value?.session ? savingToServer.value || !canView.value : !canSave.value, true),
        item(actions.saveCopy, '下载 PDF 副本', Download, copyingFromServer.value || !nativeExportEnabled.value, true),
        item(actions.downloadFormats, '下载内容', Download, !nativeDownloadEnabled.value, true),
        item(actions.print, '打印 PDF', Printer, !printEnabled.value || printBlocked.value, true),
        item(actions.quickPrint, '快速打印', Printer, !printEnabled.value || printBlocked.value, true),
      ] },
      { id: 'pdf-file-protection', title: '文档保护', items: [
        item(actions.protect, sourceEncrypted.value ? '更改 PDF 保护' : '设置 PDF 保护', LockKeyhole, !canProtect.value, true),
        { ...item(actions.removeProtection, '解除 PDF 保护', ShieldOff, !canRemoveProtection.value, true), hidden: !sourceEncrypted.value },
        { ...item(actions.inspectSignatures, signingAvailable.value ? '数字签名' : '查看数字签名', Signature, !canView.value, true), hidden: !sourceInformation.value && !signingAvailable.value },
      ] },
      { id: 'pdf-file-information', title: '文件属性', items: [
        item(actions.information, '文档信息', Info, !canView.value, true),
        { ...item(actions.versionHistory, '版本历史', Files, !canView.value, true), hidden: !remotePdf.value?.session },
        item(actions.sanitizePdf, '清理 PDF 副本', FileMinus, !sanitizeEnabled.value, true),
      ] },
      ...(props.studio.pdfCommandRecording ? [{ id: 'pdf-recording', title: '命令录制', items: [
        { ...item(actions.startRecording, '开始录制', Circle, !canCopy.value || actionLocked(PDF_COMMANDS.stopRecording), true), hidden: recording.value },
        { ...item(actions.stopRecording, '停止录制', Square, !canCopy.value, true), hidden: !recording.value },
        { ...item(actions.cancelRecording, '取消录制', Undo2, false, true), hidden: !recording.value },
        item(actions.editRecording, '编辑录制步骤', SquarePen, recording.value || !canCopy.value || !recordedSteps.value.length, true),
        item(actions.replayRecording, '回放录制', Redo2, recording.value || !!replayTask.value || !canCopy.value || !recordedSteps.value.length, true),
        item(actions.importRecording, '从其他 PDF 回放', Files, recording.value || !!replayTask.value || actionLocked(PDF_COMMANDS.runSequence), true),
      ] }] : []),
      { id: 'pdf-page-files', title: '页面文件', items: [item(actions.appendPdf, '合并 PDF', Files, !nativeAppendEnabled.value, true),
        item(actions.extractPages, '提取页面', FileOutput, !nativeExportEnabled.value, true), item(actions.splitPdf, '拆分 PDF', Scissors, !nativeExportEnabled.value, true)] },
    ] },
    { id: 'home', title: '开始', order: 1, groups: [
      { id: 'pdf-history', title: '历史', items: [
        placed(item(PDF_COMMANDS.undo, '撤销', direction.value === 'rtl' ? Redo2 : Undo2, !canUndo.value || selectionMode.value === 'hand' || inlineText.busy.value), 1, 1),
        placed(item(PDF_COMMANDS.redo, '重做', direction.value === 'rtl' ? Undo2 : Redo2, !canRedo.value || selectionMode.value === 'hand' || inlineText.busy.value || inlineText.dirty.value), 2, 1),
        placed({ ...item(actions.formatPainter, '格式刷', Brush, !canFormatSelection.value && !formatPainter.value),
          subId: actions.formatPainterContinuous, tooltip: formatPainter.value?.task ? '正在读取表格格式…' : '格式刷（双击连续使用，Esc 退出）', activated: !!formatPainter.value }, 1, 2),
        placed(item(actions.clearFormatting, '清除格式', RemoveFormatting, !canFormatSelection.value), 2, 2),
        placed(item(actions.paste, '粘贴', ClipboardPaste, !canPasteIntoPage(), true), 1, 3, 2),
        placed(item(actions.copy, '复制', Copy, !canCopySelection(), true), 1, 4),
        placed(item(actions.cut, '剪切', Scissors, !canCutObject(), true), 2, 4),
      ] },
      { id: 'pdf-reading', title: '选择模式', items: [
        placed({ id: 'pdf-selection-mode', title: '选择模式', type: 'select', width: 112, disabled: !canView.value || organizerOpen.value,
          value: selectionMode.value,
          options: [
            { value: 'object', label: '选择对象', commandId: actions.selectObject, params: { unitId: unitId.value }, disabled: !selectionModeAvailable(actions.selectObject) },
            { value: 'select', label: '选择文字', commandId: actions.selectText, params: { unitId: unitId.value }, disabled: !selectionModeAvailable(actions.selectText) },
            { value: 'hand', label: '手形工具', commandId: actions.hand, params: { unitId: unitId.value }, disabled: !selectionModeAvailable(actions.hand) },
          ] }, 1, 1, 2),
      ] },
      { id: 'pdf-page-organization', title: '页面', items: [
        placed({ ...item(actions.organizePages, '组织页面', Files, !canView.value, true), activated: organizerOpen.value }, 1, 1, 2),
        placed({ ...afterPage, id: 'pdf-insert-blank-page', title: '插入空白页' }, 1, 2, 2),
      ] },
      { id: 'pdf-print-tools', items: [
        placed({ ...item(actions.quickPrint, '打印', Printer, !printEnabled.value || printBlocked.value, true), id: 'pdf.menu.print' }, 1, 1, 2),
      ] },
      { id: 'pdf-shortcuts', items: [
        placed({ ...item(TOGGLE_SHORTCUT_PANEL, '快捷键', Keyboard), activated: shortcutPanelOpen.value, shortcut: 'Ctrl+\\' }, 1, 1),
        placed({ ...item(OPEN_FEATURE_SEARCH, '搜索功能', Search), shortcut: 'Ctrl+Shift+P' }, 2, 1),
      ] },
      { id: 'pdf-find', title: '查找和替换', items: [
        placed({ ...item(actions.find, '查找', Search, !canSearch.value), activated: findOpen.value }, 1, 1),
        placed({ ...item(actions.replace, '替换', ReplaceAll, !editing || !canSearch.value), activated: replaceOpen.value }, 2, 1),
        placed(item(actions.selectAllText, '选择本页文字', ScanText, !textReady.value), 1, 2),
      ] },
      { id: 'pdf-page-edit', title: '页面调整', hidden: !organizing && !frameEnabled.value, items: [
        placed(item(actions.rotateLeft, '向左旋转', RotateCcw, !organizing), 1, 1),
        placed(item(actions.rotateRight, '向右旋转', RotateCw, !organizing), 2, 1),
        placed(item(actions.cropPage, '裁剪页面', Crop, !frameEnabled.value), 1, 2),
        placed(item(actions.pageSize, '页面尺寸', Maximize2, !frameEnabled.value), 2, 2),
        placed(item(actions.remove, '删除页面', Trash2, !organizing || pages.value.length <= 1), 1, 3),
      ] },
      { id: 'pdf-ocr', hidden: !ocrEnabled.value, items: [item(actions.recognizeText, '识别文字', ScanText, recognizing.value, true)] },
    ] },
    { id: 'insert', title: '插入', order: 2, hidden: !props.studio.pdfEditorEnabled, groups: [
      { id: 'pdf-insert-objects', items: [
        placed(textBox, 1, 1, 2), placed(image, 1, 2, 2),
        placed({ ...item(actions.insertParagraph, '段落', AlignCenter, !editing), activated: objectMode.value === PdfObjectKind.PARAGRAPH }, 1, 3),
        placed(item(actions.insertDivider, '分割线', Minus, !editing), 2, 3),
        placed({ ...item(actions.insertTable, '表格', Table2, !editing), type: 'menu',
          popupComponent: PdfTablePicker, activated: objectMode.value === PdfObjectKind.TABLE }, 1, 4),
        placed({ ...item(actions.insertContentList, '列表', List, !editing), type: 'menu', activated: objectMode.value === PdfObjectKind.LIST,
          children: PDF_LIST_PRESETS.map((value, index) => ({
            ...item(actions.insertContentList, ['项目符号', '空心圆点', '方块', '菱形', '对勾', '箭头',
              '1. 2. 3.', '1) 2) 3)', '1.1. 1.2.', 'A. B. C.', '1. a. 2. b.', '01. 02. 03.'][index]!, List),
            id: value === 'unorderedDisc' ? 'pdf-list-unordered' : value === 'orderedDecimalDot' ? 'pdf-list-ordered' : 'pdf-list-' + value,
            params: { unitId: unitId.value, value },
          })) }, 2, 4),
      ] },
      { id: 'pdf-insert-supplemental', items: [
        { id: 'pdf-insert-shape-menu', title: '形状', icon: Square, type: 'menu', showLabel: true, disabled: shapeItems.every(child => child.disabled), children: shapeItems },
        item(actions.insertWordArt, '艺术字', Type, !editing, true),
        item(actions.insertChart, '图表', Table2, !editing, true),
        { ...item(actions.insertLink, '插入链接', Link2, !editing, true), activated: drawingLink.value },
        { id: 'pdf-insert-page-menu', title: '页面', icon: Plus, type: 'menu', disabled: pageItems.every(child => child.disabled), children: pageItems },
        { ...item(actions.formTools, '表单工具', ListChecks, !formToolsAvailable, true), hidden: !formToolsAvailable },
      ] },
    ] },
    { id: 'comment', title: '批注', order: 3, hidden: !props.studio.pdfEditorEnabled, groups: [
      { id: 'pdf-markers', items: [
        placed(annotationItem(actions.annotationHighlight, '高亮', Highlighter, 'highlight', !annotating || !canCopy.value), 1, 1, 2),
        placed(annotationItem(actions.annotationUnderline, '下划线', Underline, 'underline', !annotating || !canCopy.value), 1, 2),
        placed(annotationItem(actions.annotationStrikeout, '删除线', Strikethrough, 'strikeout', !annotating || !canCopy.value), 2, 2),
      ] },
      { id: 'pdf-draw', items: [placed(annotationItem(actions.annotationInk, '自由画笔', Pencil, 'ink', !annotating), 1, 1, 2),
        placed({ ...item(actions.inkColor, '画笔选项', Palette, !annotating, true), id: 'pdf-ink-options', type: 'menu',
          hidden: annotationMode.value !== PdfAnnotationType.INK, swatch: annotationHex(annotationStyle.value.color), popupComponent: PdfInkOptions,
          popupCommandId: actions.inkColor, popupProps: { unitId: unitId.value, value: annotationHex(annotationStyle.value.color),
            owner: ribbonColorOwner.value, getOwner: () => ribbonColorOwner.value,
            clearDisabled: !clearInkAvailable.value || actionLocked(actions.clearInk), exitDisabled: !selectionModeAvailable(actions.selectObject) } }, 1, 2, 2)] },
      { id: 'pdf-comments', items: [annotationItem(actions.annotationText, '添加便签', StickyNote, 'text', !annotating),
        { ...item(actions.annotationPanel, unreadMentions.value.size ? `批注列表（${unreadMentions.value.size} 条未读提及）` : '批注列表', MessageSquare, !canView.value, true), activated: annotationPanelOpen.value },
        annotationItem(actions.annotationSquiggly, '波浪线', Waves, 'squiggly', !annotating || !canCopy.value),
        item(actions.annotationSettings, '批注样式', Palette, !annotating, true)] },
      { id: 'pdf-stamps', items: [item(actions.visualSignature, '插入签名', Signature, !signatureEnabled.value, true), stampItem(!annotating)] },
      { id: 'pdf-redaction-entry', hidden: !redactEnabled.value, items: [item(actions.redactionTools, '脱敏工具', Eraser, false, true)] },
    ] },
    { id: 'forms', title: '表单', order: 6, contextual: true, hidden: !formToolsAvailable
      || auxiliaryTab.value !== 'forms' && !fillMode.value && !formDesignActive.value, groups: [
      { id: 'pdf-form-design', hidden: !formDesignEnabled.value, items: [
        item(actions.insertFormText, '添加文本字段', Type, designBusy.value, true),
        item(actions.insertDropdown, '添加下拉框', ChevronDown, designBusy.value, true),
        item(actions.insertCheckbox, '添加复选框', SquareCheck, designBusy.value, true), item(actions.insertRadio, '添加单选组', CircleDot, designBusy.value, true),
        item(actions.insertList, '添加列表框', ListChecks, designBusy.value, true),
        { ...item(actions.designForm, formDesignActive.value ? '结束设计' : '设计表单', SquarePen, designBusy.value, true), activated: formDesignActive.value },
        { ...item(actions.removeFormField, '删除设计字段', Trash2, !designSelection.value?.designId || designBusy.value, true), hidden: !formDesignActive.value },
      ] },
      { id: 'pdf-fill', items: [{ ...item(actions.fillForms, fillMode.value ? '结束填写' : '开始填写', SquarePen, !fillMode.value && (!canFillForms.value || !form.hasTargets.value), true), activated: fillMode.value }] },
      { id: 'pdf-form-navigation', items: [item(actions.previousField, '上一个字段', ChevronLeft, !form.canNavigate(-1), true), item(actions.nextField, '下一个字段', ChevronRight, !form.canNavigate(1), true)] },
      { id: 'pdf-form-values', items: [item(actions.clearFields, '清空表单', Eraser, !fillMode.value || !editableFields.value.length || fieldComposing.value, true), item(actions.resetFields, '恢复默认值', RotateCcw, !fillMode.value || !editableFields.value.length || fieldComposing.value, true)] },
      { id: 'pdf-form-submit', hidden: !submitActions.value.length, items: [
        { ...item(actions.submitForm, '提交表单', FileOutput, !canFillForms.value || formSubmitting.value || fieldComposing.value, true), type: 'menu',
          children: submitActions.value.map(action => ({ ...item(actions.submitForm, action.resetAfterSubmission ? `${action.label}（提交后重置）` : action.label, FileOutput, formActionDisabled(action) || !!action.requiresCoordinates),
            id: action.id, tooltip: action.requiresCoordinates ? pdfFormSubmissionMessage('missingCoordinates') : formActionTitle(action), params: { unitId: unitId.value, value: action.id } })) },
      ] },
      { id: 'pdf-form-properties', items: [{ ...item(actions.formProperties, '字段属性', Info, !fillMode.value, true), activated: formProperties.value && fillMode.value }] },
    ] },
    { id: 'redact', title: '脱敏', order: 7, contextual: true, hidden: !redactEnabled.value || auxiliaryTab.value !== 'redact', groups: [
      { id: 'pdf-redact-hidden-data', items: [item(actions.sanitizePdf, '清理 PDF 副本', FileMinus, !sanitizeEnabled.value, true)] },
      { id: 'pdf-redact-mark', items: [{ ...item(actions.redactRegion, '标记区域', Crop, redactionBusy.value, true), activated: redactionDrawing.value },
        item(actions.redactSelectedText, '标记选中文字', ScanText, !textRectangles.value.length, true),
        item(actions.redactCurrentPage, '标记当前页', FileText, !selected.value, true), item(actions.redactPageRange, '标记页码范围', Files, !pages.value.length, true)] },
      { id: 'pdf-redact-find', items: [item(actions.find, '查找文字', Search, !canSearch.value, true),
        item(actions.redactSearchHit, '标记当前结果', Highlighter, !(findOutcome.value?.matches[findIndex.value]), true),
        item(actions.redactSearchAll, '标记全部结果', ListChecks, !findOutcome.value?.matches.length || !!findOutcome.value.truncated, true)] },
      { id: 'pdf-redact-apply', items: [
        item(actions.redactApply, '应用脱敏', SquareCheck, !redactionMarks.value.length || redactionBusy.value, true),
        { ...item(actions.redactList, '标记列表', ListTree, false, true), activated: redactionPanelOpen.value },
        item(actions.redactClear, '清除标记', Eraser, !redactionMarks.value.length || redactionBusy.value, true),
      ] },
    ] },
    { id: 'object', title: '对象', order: 8, hidden: !selectedObject.value, contextual: true, groups: [
      { id: 'pdf-object-inspector', items: [{ ...item(actions.objectProperties, '对象属性', Info, !editing, true), activated: contentPanelOpen.value },
        { ...item(actions.editChart, '编辑图表数据', Table2, !editing, true), hidden: !selectedObject.value?.chart },
        { ...item(actions.replaceImage, '替换图片', ImageUp, !editing || imageBusy.value, true), hidden: selectedObject.value?.kind !== PdfObjectKind.IMAGE }] },
      { id: 'pdf-object-arrange', items: [item(actions.objectFront, '置于顶层', ArrowUpToLine, !editing || layerBlocked(selectedStack.value.length - 1), true),
        item(actions.objectForward, '上移一层', ArrowUp, !editing || layerBlocked(selectedObjectIndex.value + 1), true),
        item(actions.objectBackward, '下移一层', ArrowDown, !editing || layerBlocked(selectedObjectIndex.value - 1), true),
        item(actions.objectBack, '置于底层', ArrowDownToLine, !editing || layerBlocked(0), true),
        item(actions.removeObject, '删除对象', Trash2, !editing, true)] },
    ] },
    { id: 'text', title: '文字', order: 4.1, hidden: !inlineDraft.value || !selectedTextFormatting.value, contextual: true, groups: [
      ...textFormatting(),
      { id: 'pdf-text-properties', title: '属性', items: [placed({ ...item(actions.objectProperties, '对象属性', Info, !editing, true), activated: contentPanelOpen.value }, 1, 1, 2)] },
    ] },
    { id: 'table', title: '表格', order: 4.2, hidden: selectedObject.value?.body?.kind !== PdfObjectKind.TABLE, contextual: true, groups: [
      { id: 'pdf-table-style', title: '表格样式', items: [placed({ ...item(actions.tableTheme, '表格主题', Palette, !editing || !!inlineDraft.value?.composing, true),
        type: 'menu', popupComponent: PdfTableThemeGallery,
        popupProps: { table: tableFormatting.value?.body, pageId: currentId.value, objectId: selectedObject.value?.id } }, 1, 1, 2)] },
      { id: 'pdf-table-cell', title: '单元格', items: [
        placed({ ...item(actions.tableVerticalAlign, '垂直对齐', AlignCenter, !editing || !tableFormatting.value?.cell || !!inlineDraft.value?.composing, true),
          type: 'menu', children: ([['top', '顶部对齐'], ['middle', '垂直居中'], ['bottom', '底部对齐']] as const).map(([value, title]) => ({
            ...item(actions.tableVerticalAlign, title, AlignCenter, !editing || !tableFormatting.value?.cell), id: `${actions.tableVerticalAlign}.${value}`,
            activated: (tableFormatting.value?.cell?.style?.verticalAlign ?? 'top') === value, params: { unitId: unitId.value, value } })) }, 1, 1),
        placed(colorItem(actions.tableCellFill, '单元格背景', (() => {
          const fill = tableFormatting.value?.cell?.style?.fill
          return fill ? annotationHex(pdfStructuredRgb(typeof fill === 'object' && 'color' in fill ? fill.color : fill)) : undefined
        })(), !editing || !tableFormatting.value?.cell || !!inlineDraft.value?.composing), 2, 1),
      ] },
      { id: 'pdf-table-properties', title: '属性', items: [placed({ ...item(actions.objectProperties, '对象属性', Info, !editing, true), activated: contentPanelOpen.value }, 1, 1, 2)] },
    ] },
    { id: 'image', title: '图片', order: 4.3, hidden: selectedObject.value?.kind !== PdfObjectKind.IMAGE, contextual: true, groups: [
      { id: 'pdf-image-source', title: '图片', items: [
        placed(item(actions.replaceImage, '替换图片', ImageUp, !editing || imageBusy.value, true), 1, 1, 2),
        placed(item(actions.cropImage, '裁剪图片', Crop, !editing || !cropAvailable.value, true), 1, 2, 2),
      ] },
      { id: 'pdf-image-transform', title: '变换', items: [
        placed(item(actions.rotateImageLeft, '图片向左旋转', RotateCcw, !editing || imageBusy.value, true), 1, 1),
        placed(item(actions.rotateImageRight, '图片向右旋转', RotateCw, !editing || imageBusy.value, true), 2, 1),
        placed(item(actions.flipImageHorizontal, '水平翻转图片', ArrowLeftRight, !editing || imageBusy.value, true), 1, 2),
        placed(item(actions.flipImageVertical, '垂直翻转图片', ArrowUpDown, !editing || imageBusy.value, true), 2, 2),
      ] },
      { id: 'pdf-image-properties', title: '属性', items: [placed({ ...item(actions.objectProperties, '对象属性', Info, !editing, true), activated: contentPanelOpen.value }, 1, 1, 2)] },
    ] },
    { id: 'view', title: '视图', order: 4, groups: [
      { id: 'pdf-view-zoom', title: '缩放', items: [
        placed({ ...item(actions.setZoom, '缩放', Maximize2, !canView.value, true), id: 'pdf-view-zoom-menu', type: 'select', width: 88,
          value: Math.round(pageSize.value.percentage),
          options: (PDF_ZOOM_PRESETS.includes(Math.round(pageSize.value.percentage) as typeof PDF_ZOOM_PRESETS[number])
            ? [...PDF_ZOOM_PRESETS]
            : [...PDF_ZOOM_PRESETS, Math.round(pageSize.value.percentage)].sort((a, b) => a - b))
            .map(value => ({ value, label: `${value}%` })),
          valueParams: value => ({ unitId: unitId.value, zoom: value }) }, 1, 1, 2),
        placed({ ...item(actions.fullscreen, fullscreen.value ? '退出全屏' : '全屏', Maximize2,
          !fullscreenAvailable(), true), activated: fullscreen.value }, 1, 2, 2),
      ] },
      { id: 'pdf-view-page-layout', title: '显示', items: [
        placed({ ...item(actions.toggleAnnotations, '显示批注', Eye, !canView.value, true), activated: showAnnotations.value }, 1, 1),
        placed({ ...item(actions.setPageLayout, '连续滚动', Files, !canView.value, true), id: 'pdf-page-layout-continuous',
          activated: layout.value === 'continuous', params: { unitId: unitId.value, layout: layout.value === 'continuous' ? 'single' : 'continuous' } }, 2, 1),
      ] },
      { id: 'pdf-file-attributes', items: [placed({ ...item(actions.objectProperties, '属性', Info, !canView.value, true),
        activated: contentPanelOpen.value }, 1, 1, 2)] },
      { id: 'pdf-view', title: '导航', items: [
        { id: 'pdf-fit-page-menu', title: '适合页面', icon: FileText, type: 'menu', disabled: !canView.value,
          children: fitItems },
        { ...item(actions.thumbnails, '页面缩略图', PanelLeft, !canView.value, true), activated: sidebar.value === 'thumbnails' },
        { ...item(actions.outline, '目录导航', ListTree, !canView.value, true), activated: sidebar.value === 'outline' },
        item(actions.addBookmark, '添加当前页书签', BookmarkPlus, !outlineEditable.value, true),
      ] },
      { id: 'pdf-view-tools', items: [
        item(actions.fileTools, '文件工具', FileText, !canView.value, true),
        { ...item(actions.toggleEditMode, editingMode.value ? '编辑模式' : '阅读模式', SquarePen, false, true),
          hidden: !canEdit.value && !canAssemble.value, activated: editingMode.value && !fillMode.value },
      ] },
    ] },
  ]
})

const ribbonTabs = computed(() => pdfRibbonMenuKeys(tabs.value))

const shortcuts = [
  { title: '保存 PDF', shortcut: 'Ctrl+S' }, { title: '打印 PDF', shortcut: 'Ctrl+P' },
  { title: '撤销', shortcut: 'Ctrl+Z' }, { title: '重做', shortcut: 'Ctrl+Y' },
  { title: '复制', shortcut: 'Ctrl+C' }, { title: '剪切', shortcut: 'Ctrl+X' }, { title: '粘贴', shortcut: 'Ctrl+V' },
  { title: '查找', shortcut: 'Ctrl+F' },
  { title: '下一个查找结果', shortcut: 'F3' }, { title: '上一个查找结果', shortcut: 'Shift+F3' },
  { title: '替换', shortcut: 'Ctrl+H' },
  { title: '上一页', shortcut: 'Page Up' }, { title: '下一页', shortcut: 'Page Down' },
]

function onKeydown(event: KeyboardEvent): void {
  const key = event.key.toLowerCase()
  const repeatable = ['arrowleft', 'arrowright', 'arrowup', 'arrowdown', 'pageup', 'pagedown'].includes(key)
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || (event.repeat && !repeatable) || event.ctrlKey && event.metaKey || modalOpen.value
    || extensions.value?.shortcuts.isEnabled() === false) return
  const target = event.target
  if (!(target instanceof HTMLElement) || target.closest('.pdf-workbench') !== root.value || target.closest('[role="dialog"]')) return
  const editingText = !!target.closest('input,textarea,[contenteditable="true"],[role="combobox"]')
  const modifier = event.ctrlKey || event.metaKey
  if (formatPainter.value && key === 'escape' && !modifier && !event.altKey && !event.shiftKey) {
    if (!actionLocked(actions.cancelFormatPainter) && execute(actions.cancelFormatPainter)) event.preventDefault()
    return
  }
  if (redactionDrawing.value && key === 'escape' && !modifier && !event.altKey) {
    event.preventDefault(); redactions.stopDrawing(); return
  }
  if (formDesignActive.value && target === viewport.value && !modifier && !event.altKey) {
    if (key === 'escape') { event.preventDefault(); if (designDrawing.value) formDesign.close(); else formDesign.stop(); return }
    if (key === 'enter' && designDrawing.value) { event.preventDefault(); formDesign.place({ x: .25, y: .25, width: .42, height: .08 }); return }
    if ((key === 'delete' || key === 'backspace') && designSelection.value?.designId) { event.preventDefault(); execute(actions.removeFormField); return }
  }
  if (objectMode.value && target === viewport.value && !modifier && !event.altKey) {
    if (key === 'escape') {
      if (objectMode.value === PDF_SELECT_OBJECT_TOOL) {
        if (selectedObject.value || groupSelected.value || selectedCanvasLink.value) {
          event.preventDefault()
          selectedLinkId.value = undefined
          content.select('', false)
          return
        }
        if (findOpen.value) { event.preventDefault(); closeFind(); return }
        return
      }
      event.preventDefault()
      if (canEditContent.value) content.activate(PDF_SELECT_OBJECT_TOOL)
      else content.stop()
      return
    }
    const link = selectedCanvasLink.value
    if (link && linkMovable.value && selected.value) {
      const page = selected.value, step = event.shiftKey ? 10 : 1
      if (key === 'delete' || key === 'backspace' || key === 'enter') {
        event.preventDefault()
        execute(key === 'enter' ? actions.editLink : actions.removeLink, { pageId: page.id, value: link.id })
        return
      }
      const dx = key === 'arrowleft' ? -step : key === 'arrowright' ? step : 0
      const dy = key === 'arrowup' ? -step : key === 'arrowdown' ? step : 0
      if (dx || dy) {
        event.preventDefault()
        const swapped = page.rotation % 180 !== 0
        const at = projectPdfLinkMove(link, dx / (swapped ? page.height : page.width), dy / (swapped ? page.width : page.height))
        applyCanvasLink(link.id, at, revision.value, canvasInteractionOwner.value, page.id)
        return
      }
    }
    if (objectMode.value === PDF_SELECT_OBJECT_TOOL && groupSelected.value) {
      if (key === 'delete' || key === 'backspace') { event.preventDefault(); execute(actions.removeObject); return }
      const direction = key === 'arrowleft' ? 'left' : key === 'arrowright' ? 'right' : key === 'arrowup' ? 'up' : key === 'arrowdown' ? 'down' : undefined
      if (direction) {
        event.preventDefault(); execute(actions.nudgeObject, { direction, step: event.shiftKey ? 10 : 1 }); return
      }
    }
    if (objectMode.value === PDF_SELECT_OBJECT_TOOL && selectedObject.value) {
      if (key === 'tab' && selectedObject.value.body?.kind === PdfObjectKind.TABLE) {
        event.preventDefault(); execute(actions.navigateTableCell, { value: event.shiftKey ? 'backward' : 'forward' }); return
      }
      if (key === 'delete' || key === 'backspace') { event.preventDefault(); execute(actions.removeObject); return }
      if (key === 'enter' && (selectedObject.value.kind === PdfObjectKind.TEXT || selectedObject.value.body)) { event.preventDefault(); execute(actions.editTextBox); return }
      if (key === 'enter' && selectedObject.value.chart) { event.preventDefault(); execute(actions.editChart); return }
      const direction = key === 'arrowleft' ? 'left' : key === 'arrowright' ? 'right' : key === 'arrowup' ? 'up' : key === 'arrowdown' ? 'down' : undefined
      if (direction) {
        event.preventDefault(); execute(actions.nudgeObject, { direction, step: event.shiftKey ? 10 : 1 }); return
      }
    } else if (objectMode.value !== PDF_SELECT_OBJECT_TOOL && key === 'enter' && !imageBusy.value) {
      if (placementSpec.value) {
        event.preventDefault()
        const center = visiblePageCenter()
        if (placementPoint || center) placePendingAt(placementPoint ?? { x: center![0], y: center![1] }, revision.value)
        return
      }
      event.preventDefault(); createContentObject({ kind: objectMode.value, bounds: [.25, .25, .65, .45] }, revision.value); return
    }
  }
  if (fillMode.value && (target === viewport.value || target.closest('.pdf-form-submit-widget')) && !modifier && !event.altKey) {
    if (key === 'escape') { event.preventDefault(); form.stop(false); return }
    if (key === 'tab' && target === viewport.value) {
      // With no current input, let the browser reach a native submit button or
      // leave the viewport instead of trapping focus on an unavailable field.
      if (!editableFields.value.length || !activeField.value && formActions.value.some(action =>
        action.pageId === currentId.value && !formActionDisabled(action))) return
      event.preventDefault(); execute(event.shiftKey ? actions.previousField : actions.nextField); return
    }
  }
  if (annotationMode.value && !modifier && !event.altKey) {
    if (key === 'escape') { event.preventDefault(); annotation.stop(); return }
    if (key === 'enter' && annotationMode.value === PdfAnnotationType.TEXT && target === viewport.value) {
      event.preventDefault(); annotation.placeNote([.5, .5]); return
    }
  }
  if (drawingLink.value && !modifier && !event.altKey) {
    if (key === 'escape') { event.preventDefault(); cancelLink(); return }
    if (key === 'enter' && target === viewport.value) {
      event.preventDefault()
      placeLink({ x: .25, y: .25, width: .5, height: .25 })
      return
    }
  }
  let command: string | undefined
  if (!modifier && !event.altKey && findOpen.value && key === 'f3') command = event.shiftKey ? actions.findPrevious : actions.findNext
  if (modifier && !event.altKey) {
    if (key === 's' && !event.shiftKey) command = actions.save
    if (key === 'p' && !event.shiftKey) command = actions.print
    if ((key === 'f' || key === 'h') && !event.shiftKey && canSearch.value
      && !target.closest('.pdf-inline-text, .pdf-form-editor') && !findBar.value?.isComposing()) {
      const inFind = !!target.closest('.pdf-find')
      if (key === 'f' && !inFind) command = actions.find
      if (key === 'h' && canEditContent.value && (!inFind || !replaceOpen.value)) command = actions.replace
    }
    if (!editingText && key === 'z') command = event.shiftKey ? PDF_COMMANDS.redo : PDF_COMMANDS.undo
    if (!editingText && key === 'y' && !event.shiftKey) command = PDF_COMMANDS.redo
    if (target === viewport.value && !event.shiftKey && key === 'home') command = actions.first
    if (target === viewport.value && !event.shiftKey && key === 'end') command = actions.last
    if (target === viewport.value && !event.shiftKey && key === 'a' && textReady.value) command = actions.selectAllText
    if (target === viewport.value && !event.shiftKey && key === 'c' && (content.selection.value.length || textRectangles.value.length)) command = actions.copy
    if (target === viewport.value && !event.shiftKey && key === 'x' && content.selection.value.length) command = actions.cut
    if (target === viewport.value && !event.shiftKey && key === 'v' && canPasteIntoPage() && clipboard.hasLocalOnly()) command = actions.paste
  } else if (target === viewport.value && !event.altKey && !event.shiftKey) {
    if (key === 'pageup') command = pageKey(-1)
    if (key === 'pagedown') command = pageKey(1)
  }
  if (target === viewport.value && !modifier && !event.altKey) {
    const stamp = selectedAnnotation.value
    if (stamp && stampMovable.value && !stamp.parentId && !fillMode.value) {
      if (key === 'escape') { event.preventDefault(); annotation.clearSelection(); return }
      if (key === 'delete' || key === 'backspace') {
        event.preventDefault(); execute(actions.removeAnnotation, { pageId: currentId.value, value: stamp.id }); return
      }
      const delta = event.shiftKey ? 10 : 1
      const { width, height } = pageSize.value
      if (['arrowleft', 'arrowright', 'arrowup', 'arrowdown'].includes(key)) {
        event.preventDefault()
        const dx = key === 'arrowleft' ? -delta / width : key === 'arrowright' ? delta / width : 0
        const dy = key === 'arrowup' ? -delta / height : key === 'arrowdown' ? delta / height : 0
        const frame = projectAnnotationGesture(stamp, undefined, { x: 0, y: 0 }, { x: dx, y: dy }, width, height)
        if (stamp.kind === PdfAnnotationType.STAMP) requestStampMove(stamp.id, frame.bounds, revision.value)
        else applyCanvasAnnotation(stamp.id, frame.bounds, frame.angle, revision.value, currentId.value)
        return
      }
    }
    if (key === 'escape' && textRectangles.value.length) { event.preventDefault(); text.clear(); return }
    if (key === 'escape' && findOpen.value) { event.preventDefault(); closeFind(); return }
    if (event.shiftKey && (key === 'arrowleft' || key === 'arrowright') && text.step(key === 'arrowleft' ? -1 : 1)) {
      event.preventDefault()
      return
    }
  }
  if (!command) return
  event.preventDefault()
  execute(command)
}

function pageKey(direction: -1 | 1): string | undefined {
  if (continuous.value) return undefined
  const element = viewport.value!
  const beyond = direction > 0 ? element.scrollTop + element.clientHeight >= element.scrollHeight - 1 : element.scrollTop <= 1
  return beyond ? direction > 0 ? actions.next : actions.previous : undefined
}

watch([root, () => extensions.value?.shortcuts, unitId], ([element, shortcuts, id], _previous, cleanup) => {
  if (!element || !shortcuts) return
  const binding = shortcuts.bind(element, () => unitId.value === id && props.pdf.can('view') && !modalOpen.value && !drawingLink.value, () => id)
  cleanup(() => binding.dispose())
}, { flush: 'post' })

function toggleSidebar(panel: NonNullable<typeof sidebar.value>): void {
  sidebar.value = sidebar.value === panel ? null : panel
  if (sidebar.value) return
  void nextTick(captureWorkbenchActionFocus(() => { if (!sidebar.value && !inlineDraft.value) focus() }))
}

defineExpose({ save, saveCopy, focus })
</script>

<template>
  <ConfigProvider :theme="componentTheme" :direction="direction" :locale="componentLocale">
    <section v-show="extensions?.isUIVisible('global') !== false && extensions?.isUIVisible('unit') !== false" ref="root" v-bind="$attrs"
      class="pdf-workbench" aria-label="PDF 工作台" :dir="direction" tabindex="-1" @keydown="onKeydown">
      <WorkbenchUIPart part="global" :unit-id="unitId" />
      <WorkbenchUIPart part="unit" :unit-id="unitId" />
      <div v-if="printPreparing && !printDialog" class="pdf-print-preparing" aria-busy="true">
        <div role="status" aria-live="polite"><Spin size="small" />正在打印…</div>
      </div>
      <WorkbenchUIPart part="custom-header" :unit-id="unitId" />
      <WorkbenchUIPart part="header" :unit-id="unitId" />
      <header v-if="showHeader && canView && extensions?.isUIVisible('header') !== false" class="pdf-titlebar">
        <FileText :size="16" aria-hidden="true" /><span :title="name">{{ name }}</span>
      </header>
      <WorkbenchUIPart part="header-menu" :unit-id="unitId" />
      <WorkbenchUIPart part="toolbar" :unit-id="unitId" />
      <WorkbenchRibbon v-if="canView && extensions?.isUIVisible('toolbar') !== false" v-model="tab" :tabs="ribbonTabs" :variant="ribbonVariant" :direction="direction" :data-ribbon-editor-owner="ribbonEditorOwner"
        :feature-search-scope="root" :feature-search-context="pdfSearchContext" :context-position="canvasContextPosition" :context-aliases="canvasContextAliases" :ui-host="uiHost" :shortcuts="shortcuts" label="PDF 功能区" delegate-menu
        @execute="execute" @context-command="(_key, command, params) => execute(command, params)" @shortcut-panel="shortcutPanelOpen = $event" />
      <PdfFindBar v-if="canView && findOpen" ref="findBar" v-model:query="findQuery" v-model:match-case="findMatchCase" v-model:whole-word="findWholeWord"
        :index="findIndex" :count="findOutcome?.matches.length ?? 0" :truncated="findOutcome?.truncated" :searched="!!findOutcome"
        :has-page-hits="hasPageHits" :has-document-hits="hasDocumentHits" :busy="findBusy" :error="findError" :editable="canEditContent" :replacing="replacing" :replaced="replaced" :replace-error="replaceError" :search-disabled="!canSearch"
        :is-shortcut-enabled="() => extensions?.shortcuts.isEnabled() !== false"
        :replace-open="replaceOpen" v-model:replacement="replacement" :is-action-disabled="actionLocked"
        @update:replace-open="execute(actions.toggleReplace)"
        @step="direction => execute(direction === 1 ? actions.findNext : actions.findPrevious)"
        @close="execute(actions.closeFind)" @cancel-replacement="execute(actions.cancelReplacement)"
        @replace="scope => execute(scope === 'page' ? actions.replacePage : actions.replaceDocument)" />
      <Alert v-if="error" type="error" :title="error" :closable="true" show-icon @close="error = ''" />
      <Alert v-if="pageCopyWarnings.length" type="warning" :title="'页面已复制：' + pageCopyWarnings.map(warning => warning === 'COPY_TAG_STRUCTURE_REQUIRES_REVIEW'
        ? '结构标签需要复核' : warning === 'COPY_XFA_REQUIRES_REVIEW' ? 'XFA 表单需要复核' : warning).join('；')" :closable="true" show-icon @close="pageCopyWarnings = []" />
      <div v-if="imageBusy && !imageRequest" class="pdf-image-progress" role="status" aria-live="polite">
        <Spin size="small" />正在读取图片<Button size="small" @click="content.cancelImage(); focus()">取消</Button>
      </div>
      <Alert v-if="formError && fillMode" type="error" :title="formError" show-icon />
      <Alert v-if="formSubmitted" type="success" title="表单已提交" closable show-icon @close="formSubmitted = false" />
      <WorkbenchUIPart part="content" :unit-id="unitId" />
      <main v-if="canView" v-show="extensions?.isUIVisible('content') !== false" class="pdf-content">
        <WorkbenchUIPart part="custom-left" :unit-id="unitId" />
        <WorkbenchUIPart part="left-sidebar" :unit-id="unitId" />
        <Splitter class="pdf-page-splitter" :styles="thumbnailSplitterStyles" :destroy-on-hidden="false" @resize="resizeThumbnailDock">
          <SplitterPanel :size="thumbnailDock ? thumbnailWidth : 0" :min="thumbnailDock ? 120 : 0" max="50%"
            :resizable="thumbnailDock" :destroy-on-hidden="false">
          <PdfThumbnailHost v-if="sidebar === 'thumbnails' && !organizerOpen && extensions?.isUIVisible('left-sidebar') !== false" :mobile="studio.pdfMobilePagePanel"
            :locked="actionLocked(actions.thumbnails)" @close="execute(actions.thumbnails)">
            <PdfPageThumbnails :page-labels="sourceInformation?.pageLabels" :user-id="studio.currentUserId" :mobile="studio.pdfMobilePagePanel" :pdf="pdf" :pages="pages" :current-id="currentId" :revision="revision"
              :viewport-regions="visiblePageRegions" :context-items="thumbnailContextItems" :decorate-items="decorateThumbnailItems" @context-command="execute"
              :queue="queue" :editable="canOrganizePages" :copyable="nativeCopyEnabled" :exportable="nativeExportEnabled" :downloadable="nativeDownloadEnabled" :printable="printEnabled && !printBlocked" :frame-editable="frameEnabled" :include-annotations="showAnnotations"
              :begin-zoom="beginThumbnailZoom" :navigate-region="navigateThumbnailRegion" :navigate-page="selectThumbnailPage"
              :is-action-disabled="actionLocked" @close="execute(actions.thumbnails)" @insert="execute(actions.insertAfter)"
              @select="id => execute(actions.goToPage, { pageId: id })" @execute="onThumbnailAction" @move="onMove" />
          </PdfThumbnailHost>
          </SplitterPanel>
          <SplitterPanel :resizable="thumbnailDock">
          <PdfPageOutline v-if="extensions?.isUIVisible('left-sidebar') !== false" v-show="sidebar === 'outline'" :visible="sidebar === 'outline'" :key="unitId" :entries="outline" :current-id="currentId" :selected-id="selectedBookmark" :editable="outlineEditable" :busy="outlineBusy"
            :interaction-owner="canvasInteractionOwner" :revision="revision" :interaction-current="canvasInteractionCurrent"
            :is-action-disabled="actionLocked" @close="execute(actions.outline)"
            @select="id => execute(actions.selectBookmark, { value: id })" @execute="(command, id) => execute(command, { value: id })" />
        <div ref="viewport" class="pdf-viewport" :class="{ 'is-mobile-editor': studio.pdfMobileNavigation && studio.pdfEditorEnabled, 'is-mobile-reader': studio.pdfMobileNavigation && !studio.pdfEditorEnabled, 'is-hand-mode': handEnabled(), 'is-grabbing': grabbing, 'is-format-painter': !!formatPainter }" tabindex="0" role="region"
          :aria-busy="!!formatPainter?.task"
          :aria-label="`PDF 第 ${selectedIndex + 1} 页，共 ${pages.length} 页`"
          :aria-description="drawingLink ? '按 Enter 输入链接区域，按 Escape 取消。' : designDrawing ? '按 Enter 放置字段，按 Escape 取消。' : undefined"
          :aria-keyshortcuts="drawingLink || designDrawing ? 'Enter Escape' : undefined"
          @pointerdown="handDown" @pointermove="handMove" @pointerup="handEnd" @pointercancel="handEnd" @lostpointercapture="handEnd"
          @pointerleave="handLeave" @copy="onNativeCopy" @cut="onNativeCut" @paste="onNativePaste" @scroll.passive="onScroll" @wheel="onViewportWheel">
          <div class="pdf-page-strip" :class="{ 'is-continuous': continuous }"
            :style="continuous && { width: `${continuous.contentWidth}px`, height: `${continuous.contentHeight}px` }">
          <div v-for="frame in mountedPages" :key="frame.id" class="pdf-page-layout" :data-pdf-page-id="frame.id"
            :data-pdf-current-page="frame.id === currentId" :style="continuous && { insetBlockStart: `${frame.top}px` }">
            <PdfPageCanvas ref="touchPages" v-if="pages[frame.index]" :pdf="pdf" :page="pages[frame.index]!" :revision="revision"
              :width="frame.width" :height="frame.height" :hand="readingTool === 'hand'" :preload="!pageVisible(frame)" :queue="queue" :include-annotations="showAnnotations" :background-page="frame.id !== currentId"
              :palette-point="frame.id === currentId ? palettePoint : undefined" :zoom-preview="!!thumbnailZoomPreview || wheelPreview || touchPreview || statusZoomPreview" :activate-page="activateCanvasPage" v-slot="{ textBackdropId }"
              :editing-content-object-id="frame.id === currentId && inlineDraft?.body && inlineContentReady && !inlineText.locked.value ? inlineDraft.object.id : undefined"
              :editing-content-object-body="frame.id === currentId && inlineDraft?.body && inlineContentReady && !inlineText.locked.value ? inlineDraft.body : undefined"
              :editing-content-object-bounds="frame.id === currentId && inlineDraft?.body && inlineContentReady && !inlineText.locked.value ? inlineDraft.object.bounds : undefined"
              :interaction-owner="canvasInteractionOwner" :viewport-region="visiblePageRegions.get(frame.id)"
              :interaction-current="canvasInteractionCurrent"
              :pick-link="selectCanvasLink" :pick-object="selectCanvasObject" :pick-object-group="selectCanvasGroup" :pick-annotation="selectCanvasAnnotation"
              :apply-object-transform="(id, bounds, sourceRevision, angle, owner) => transformCanvasObject(id, bounds, sourceRevision, angle, owner, frame.id)"
              v-bind="canvasTools(frame.id)"
              @follow-link="(id, event) => followLink(id, event, frame.id)" @place-region="placePageRegion"
              @move-link="(id, at, before, owner) => applyCanvasLink(id, at, before, owner, frame.id)"
              @edit-link="link => execute(actions.editLink, { pageId: frame.id, value: link.id })"
              @remove-link="link => execute(actions.removeLink, { pageId: frame.id, value: link.id })" @move-text="text.move" @copy-text="execute(actions.copyText)"
              @text-settled="annotation.applyMarker" @draw-ink="annotation.finishInk" @place-note="annotation.placeNote"
              @move-stamp="requestStampMove"
              @transform-annotation="(id, bounds, angle, sourceRevision) => applyCanvasAnnotation(id, bounds, angle, sourceRevision, frame.id)"
              @edit-annotation="item => execute(actions.editAnnotation, { pageId: frame.id, value: item.id })"
              @remove-annotation="item => execute(actions.removeAnnotation, { pageId: frame.id, value: item.id })"
              @pick-field="value => execute(actions.pickFormField, { pageId: frame.id, value })" @release-field="leaveFormWidget"
              @select-object="selectCanvasObject" @edit-object="requestObjectEditor" @create-object="createContentObject" @placement-hover="onPlacementHover"
              @object-action="objectMenu"
              @context-command="execute">
              <PdfInlineContentCanvas v-if="frame.id === currentId && inlineDraft?.body && selected" :key="inlineDraft.object.id"
                :object="inlineDraft.object" :records="inlineDraft.records" :record-id="inlineDraft.recordId" :width="frame.width" :height="frame.height"
                :scale="frame.width / (selected.rotation % 180 === 0 ? selected.width : selected.height)" :page-rotation="selected.rotation"
                :visible="textBackdropId === inlineDraft.object.id && inlineContentReady" :layout-current="inlineText.layoutCurrent.value"
                @ready="inlineContentMounted" @failed="inlineContentFailed" />
              <PdfInlineTextEditor v-if="frame.id === currentId && inlineDraft && selected"
                :key="inlineDraft.object.id" :transparent-backing="!inlineDraft.object.wordArt && (!inlineDraft.object.text && !inlineDraft.object.body || textBackdropId === inlineDraft.object.id)" :object="inlineText.appearance.value ?? inlineDraft.object" :value="inlineDraft.value"
                :width="frame.width" :height="frame.height" :bounds="inlineText.bounds.value" :text-bounds="inlineText.textBounds.value" :busy="inlineText.busy.value" :locked="inlineText.locked.value"
                :layout="inlineText.layout.value" :layout-current="inlineText.layoutCurrent.value"
                :editor-owner="ribbonEditorOwner" @selection="inlineText.select"
                :is-shortcut-enabled="() => extensions?.shortcuts.isEnabled() !== false"
                @format="value => execute(value === 'bold' ? actions.textBold : actions.textItalic)"
                :record-id="inlineDraft.recordId" :focus-version="inlineDraft.focusVersion" :caret="inlineDraft.caret"
                :scale="frame.width / (selected.rotation % 180 === 0 ? selected.width : selected.height)" :page-rotation="selected.rotation"
                @change="inlineText.change" @composition="inlineText.composition" @commit="inlineText.commit" @cancel="inlineText.cancel"
                @split="(selectionStart, selectionEnd) => execute(actions.splitTextRecord, { selectionStart, selectionEnd })"
                @delete-boundary="(value, selectionStart, selectionEnd) => execute(actions.deleteTextRecordBoundary, { value, selectionStart, selectionEnd })"
                @navigate="(value, selectionStart, selectionEnd) => execute(actions.navigateTextRecord, { value, selectionStart, selectionEnd })" />
              <PdfFormControl v-if="frame.id === currentId && fillMode && activeField && !activeField.readOnly && activeField.pageId === currentId && fieldDraft"
                :key="activeField.id" :field="activeField" :value="fieldDraft" :width="pageSize.width" :height="pageSize.height" :focus-request="fieldFocusRequest" :error="formError"
                :interaction-owner="canvasInteractionOwner" :revision="revision" :interaction-current="canvasInteractionCurrent"
                :input-current="formInputCurrent"
                @change="form.change" @commit="form.commit" @navigate="direction => execute(direction === 1 ? actions.nextField : actions.previousField)"
                @cancel="form.cancelDraft" @composition="fieldComposing = $event" />
              <template v-if="fillMode && frame.id === currentId">
                <Tooltip v-for="action in formActions.filter(action => action.pageId === frame.id)" :key="action.id" :title="formActionTitle(action)">
                  <Button class="pdf-form-submit-widget" type="text" :style="formActionGeometry(action)" :aria-label="formActionTitle(action)"
                    :disabled="formActionDisabled(action)"
                    @pointerdown.stop @click.stop="activateFormWidget(action, $event)" />
                </Tooltip>
              </template>
            </PdfPageCanvas>
          </div>
          </div>
        </div>
          </SplitterPanel>
        </Splitter>
        <PdfAnnotationPanel v-if="annotationPanelOpen && !fillMode" :annotations="panelAnnotations" :user-id="studio.currentUserId" :unread="unreadMentions" :selected="selectedAnnotation?.id" :page-id="currentId" :scope="annotationScope"
          :interaction-owner="canvasInteractionOwner" :revision="revision" :interaction-current="canvasInteractionCurrent"
          :editable="canEditAnnotations" :resolvable="annotation.canResolve.value && !actionLocked(actions.resolveAnnotation)"
          :close-disabled="actionLocked(actions.annotationPanel)" :scope-disabled="actionLocked(actions.annotationScope)"
          :select-disabled="actionLocked(actions.selectAnnotation)" :navigation-disabled="actionLocked(actions.goToPage)"
          :transform-disabled="actionLocked(actions.annotationTransform)" @transform="(item, value) => execute(actions.annotationTransform, { pageId: item.pageId, objectId: item.id, value })"
          :element-order="annotationLayers" :cross-layers="canCrossLayers" :order-disabled="actionLocked(actions.annotationOrder)" @order="(item, value) => execute(actions.annotationOrder, { pageId: item.pageId, objectId: item.id, value })"
          :state-disabled="actionLocked(actions.annotationState)" @state="(item, value) => execute(actions.annotationState, { pageId: item.pageId, objectId: item.id, value })"
          :update-disabled="actionLocked(actions.editAnnotation)" :remove-disabled="actionLocked(actions.removeAnnotation)" :reply-disabled="actionLocked(actions.replyAnnotation)"
          @scope="value => execute(actions.annotationScope, { value })" @select="item => panelAnnotationCommand(actions.selectAnnotation, item)"
          @edit="item => panelAnnotationCommand(actions.editAnnotation, item)" @remove="item => panelAnnotationCommand(actions.removeAnnotation, item)"
          @reply="item => panelAnnotationCommand(actions.replyAnnotation, item)" @resolve="item => panelAnnotationCommand(actions.resolveAnnotation, item)"
          @close="execute(actions.annotationPanel, { value: 'close' })" />
        <PdfRedactionPanel v-if="redactionPanelOpen && !fillMode && !annotationPanelOpen" :marks="redactionMarks" :pages="pages"
          :interaction-owner="canvasInteractionOwner" :revision="revision" :interaction-current="canvasInteractionCurrent"
          :selected="selectedRedactionMark?.id" :busy="redactionBusy" :close-disabled="actionLocked(actions.redactList)"
          :current-page-id="currentId" :navigation-disabled="actionLocked(actions.goToPage)" :select-disabled="actionLocked(actions.selectRedactionMark)" :remove-disabled="actionLocked(actions.removeRedactionMark)"
          @select="mark => execute(actions.selectRedactionMark, { value: mark.id })" @remove="value => execute(actions.removeRedactionMark, { value })" @close="execute(actions.redactList)" />
        <PdfFormPanel v-if="fillMode && formProperties" :fields="formNavigationFields" :selected="activeField" :page-number="linkedPageNumber"
          :close-disabled="actionLocked(actions.formProperties)" :select-disabled="actionLocked(actions.selectFormField)" :reachable="form.reachable"
          @select="value => execute(actions.selectFormField, { value })" @close="execute(actions.formProperties)" />
        <aside v-if="imageCrop && contentPanelOpen && !fillMode && !annotationPanelOpen" class="pdf-image-crop-panel" aria-label="裁剪图片">
          <strong>裁剪图片</strong>
          <PdfImageCropper v-bind="imageCrop" :disabled="!cropAvailable || modalOpen" @close="imageCrop = undefined" />
        </aside>
        <PdfContentObjectPanel v-else-if="contentPanelOpen && selected && !fillMode && !annotationPanelOpen" :key="contentPropertyGeneration" ref="contentProperties" :object="selectedObject" :page="selected" :revision="revision"
          :font-list="pdfFontList"
          :interaction-owner="canvasInteractionOwner" :interaction-current="canvasInteractionCurrent"
          :objects="contentObjects" @object-state="(pageId, objectId, value) => execute(actions.objectState, { pageId, objectId, value })"
          :index="selectedObjectIndex" :count="selectedStack.length" :focus-text="contentFocusText" :table-cell="content.selectedCell.value"
          :editable="canEditContent" :page-geometry-disabled="!frameEnabled" :apply-patch="content.patch" :is-action-disabled="actionLocked" @select-table-cell="content.selectCell"
          @insert-text="execute(actions.insertTextBox, { value: 'horizontal-tb' })" @page-geometry="execute(actions.pageSize)"
          @layer="direction => execute(({ front: actions.objectFront, forward: actions.objectForward, backward: actions.objectBackward, back: actions.objectBack })[direction])"
          :crop-available="cropAvailable" @crop-image="execute(actions.cropImage)"
          @remove="removeInspectedObject" @replace-image="execute(actions.replaceImage)" @close="execute(actions.objectProperties)" />
        <WorkbenchUIPart part="custom-right" :unit-id="unitId" />
      </main>
      <WorkbenchUIPart part="floating" :unit-id="unitId" />
      <WorkbenchUIPart part="footer" :unit-id="unitId" />
      <PdfStatusBar :label-choices="labelChoices" :page-id="currentId" @navigate-label="pageId => execute(actions.goToPage, { pageId })" :owner="canvasInteractionOwner" :get-zoom-owner="() => canvasInteractionOwner" v-if="canView && !organizerOpen && extensions?.isUIVisible('footer') !== false" :index="selectedIndex" :count="pages.length"
        :revision="revision" :is-current="canvasInteractionCurrent" :percentage="pageSize.percentage"
        :navigation-disabled="modalOpen || actionLocked(actions.goToPage)" :zoom-disabled="modalOpen || actionLocked(actions.setZoom)"
        :zoom-in-disabled="actionLocked(actions.zoomIn)" :zoom-out-disabled="actionLocked(actions.zoomOut)"
        :sidebar-disabled="actionLocked(sidebar === 'outline' ? actions.outline : actions.thumbnails)"
        :sidebar-open="sidebar !== null" :sidebar-visible="extensions?.isUIVisible('left-sidebar') !== false"
        @navigate="index => execute(actions.goToPage, { index })" @sidebar="execute(sidebar === 'outline' ? actions.outline : actions.thumbnails)"
        @zoom="zoom => changeStatusZoom(() => execute(actions.setZoom, { zoom }))"
        @zoom-step="delta => changeStatusZoom(() => execute(delta < 0 ? actions.zoomOut : actions.zoomIn))" />
      <WorkbenchUIPart part="custom-footer" :unit-id="unitId" />
      <PdfPageOrganizer :page-labels="sourceInformation?.pageLabels" :interaction-owner="canvasInteractionOwner" :interaction-current="organizerInteractionCurrent" :open="organizerOpen && canView" :pdf="pdf" :pages="pages" :active-id="currentId" :revision="revision" :queue="queue"
        :editable="canOrganizePages && !actionLocked(PDF_COMMANDS.changePages)" :copyable="nativeCopyEnabled" :copy-busy="pageCopyBusy" :numberable="canEditContent" :exportable="nativeExportEnabled" :downloadable="nativeDownloadEnabled" :printable="printEnabled && !printBlocked" :is-action-disabled="actionLocked"
        @close="execute(actions.closeOrganizer)" @closed="pageOrganizerClosed" @open-page="id => execute(actions.goToPage, { pageId: id })"
        @action="execute" />
      <PdfHistoryDialog v-if="remotePdf?.session" :open="versionsOpen && canView" :owner="historyOwner" :locale="studio.regionalSettings.locale.value"
        :current-revision="remotePdf.state?.serverRevision ?? 0" :can-restore="studio.pdfEditorEnabled && remotePdf.policy.capabilities.restore"
        :load="(before, signal) => pdfServerUnitsFor(studio).history(unitId, before, signal)"
        :preview="(revision, signal) => pdfServerUnitsFor(studio).previewVersion(unitId, revision, signal)"
        :restore="(revision, signal) => pdfServerUnitsFor(studio).restore(unitId, revision, signal)"
        @close="closeAuxiliaryModal('history')" @closed="auxiliaryModalClosed('history')" />
      <PdfCrossRecordingDialog :pdf="pdf" :sources="sourceDraft?.sources" :pages="pages" :fields="formFields"
        :locked="actionLocked(actions.importRecording) || actionLocked(PDF_COMMANDS.runSequence)" @replay="replayFrom"
        @close="closeAuxiliaryModal('importRecording')" @closed="auxiliaryModalClosed('importRecording')" />
      <PdfRecordingDialog :fields="formFields" :steps="recordingDraft" :error="recordingError" :locked="!canCopy || actionLocked(actions.editRecording)"
        @save="saveRecordingSteps" @change="recordingError = ''" @close="closeAuxiliaryModal('recording')" @closed="auxiliaryModalClosed('recording')" />
      <PdfCertificateDialog :request="certificateRequest" @signed="downloadSignedCopy"
        @close="closeAuxiliaryModal('certificate')" @closed="auxiliaryModalClosed('certificate')" />
      <PdfChartDialog :request="chartRequest" :error="chartError" @apply="applyChart"
        :locked="actionLocked(chartRequest?.objectId ? actions.editChart : actions.insertChart)"
        @close="closeAuxiliaryModal('chart')" @closed="auxiliaryModalClosed('chart')" />
      <PdfInformationDialog :open="informationOpen && canView" :name="name" :information="information" :page="selected"
        :editable="informationEditable" :busy="informationBusy" :error="informationError"
        @submit="updateInformation" @close="closeInformation()" @closed="restoreInformationFocus" />
      <PdfLinkDialog :page-labels="sourceInformation?.pageLabels" :request="linkDialog" :locked="linkLocked || actionLocked(linkDialog?.link ? actions.editLink : actions.insertLink)" :pages="pages" :page-id="currentId" :error="linkError"
        @submit="submitLink" @cancel="cancelLink()" @closed="restoreLinkFocus" />
      <PdfAnnotationDialog :directory="mentionDirectory" :request="annotationDialog" :locked="annotationSubmitLocked" :error="annotationError" @submit="annotation.submit" @cancel="annotation.close()" @closed="annotation.closed" />
      <PdfImageDialog :open="!!imageStamp" stamp :replace="false" :busy="imageStampBusy" :error="annotationError"
        @submit="annotation.submitImageStamp" @cancel="annotation.close()" @closed="annotation.closed" />
      <PdfImageDialog :open="!!imageRequest" :replace="!!imageRequest?.target" :busy="imageBusy" :error="imageError"
        @submit="content.confirmImage" @cancel="content.cancelImage" @closed="content.imageDialogClosed" />
      <PdfPrintDialog :request="printDialog" :busy="printing" :error="printError" :queue="queue"
        @print="print" @cancel="cancelPrint" @closed="restorePrintFocus" />
      <PdfPageFilesDialog :request="downloadRequest ? undefined : pageFileDialog" :busy="pageFileBusy" :error="pageFileError" :finished="pageFileDone" :warnings="pageFileWarnings"
        :exported="pageFilesExported" :export-total="pageFilesTotal" :appended="pagesAppended" :ready="!!pageFileReady"
        @append="pageFiles.append" @prepare="pageFiles.prepareExport" @download="pageFiles.download"
        @cancel="pageFiles.cancel" @close="pageFiles.close()" @closed="pageFiles.closed" />
      <PdfDownloadDialog :request="downloadRequest" :can-copy="canCopy" :busy="pageFileBusy" :error="pageFileError" :minimum-dpi="1" :maximum-dpi="600"
        @download="pageFiles.downloadFormat" @close="pageFiles.close()" @closed="pageFiles.closed" />
      <PdfSanitizeDialog :open="!!sanitizeDialog" :busy="sanitizing" :error="sanitizeError" @submit="sanitize" @close="closeSanitize()" @closed="restoreSanitizeFocus" />
      <PdfProtectionDialog :mode="protectionDialog?.mode" :encrypted="sourceEncrypted" :reader-permissions="sourceInformation?.readerPermissions"
        :busy="protectionBusy" :error="protectionError" @submit="protection.submit" @close="protection.close()" @closed="protection.closed" />
      <PdfSignatureDialog :open="!!signatureDialog" :busy="signatureBusy" :error="signatureError" :font-list="pdfFontList" :inspect-image="signature.inspectImage"
        @submit="signature.submit" @close="signature.close()" @closed="signature.closed" />
      <PdfOcrDialog :request="ocrDialog" :languages="ocrLanguages" :modes="ocr.modes.value" :busy="recognizing" :progress="ocrProgress" :error="ocrError"
        @recognize="ocr.recognize" @close="ocr.close()" @closed="ocr.closed" />
      <PdfPageFrameDialog :request="pageFrameDialog" :busy="pageFrameBusy" :error="pageFrameError" :queue="queue"
        @submit="pageFrame.submit" @close="pageFrame.close()" @closed="pageFrame.closed" />
      <PdfPageNumberDialog :request="pageNumberDialog" :error="pageNumberError" :locked="!canEditContent || actionLocked(actions.pageNumbers)" @change="applyPageNumbers"
        @close="closePageNumbers" @closed="pageNumbersClosed" />
      <PdfFormDesignDialog :draft="designDraft" :open="designOpen" :busy="designBusy" :error="designError"
        @submit="formDesign.submit" @add-placement="formDesign.addPlacement" @close="formDesign.close" @closed="formDesign.closed" />
      <PdfOutlineEditDialog :page-labels="sourceInformation?.pageLabels" :request="outlineDialog" :entries="outline" :pages="pages" :busy="outlineBusy" :disabled="!outlineEditEnabled" :error="outlineError"
        @submit="outlineEdit.apply" @close="outlineEdit.close()" @closed="outlineEdit.closed" />
      <PdfRedactionDialog :mode="redactionDialogMode" :pages="pages" :page-id="currentId" :marks="redactionMarks.length"
        :can-remove-annotations="canEditAnnotations && redactionMarks.some(mark => !mark.region.textSelection)"
        :areas-only="redactionMarks.length > 0 && redactionMarks.every(mark => !mark.region.textSelection)"
        :busy="redactionBusy" :error="redactionError" @range="pageIds => execute(actions.redactPageRange, { pageIds })" @apply="redactions.apply" @close="closeRedactionDialog" @closed="redactionDialogClosed" />
      <WorkbenchExtensionHost :unit-id="unitId" />
    </section>
  </ConfigProvider>
</template>

<style scoped>
.pdf-workbench { position: relative; display: flex; flex-direction: column; flex: 1 1 auto; height: 100%; width: 100%; min-width: 0; min-height: 0; color: v-bind('token.colorText'); background: v-bind('token.colorBgContainer'); }
.pdf-print-preparing { position: absolute; inset: 0; z-index: 20; display: grid; place-items: center; cursor: wait; background: v-bind('token.colorBgMask'); }
.pdf-print-preparing > div { display: flex; align-items: center; gap: 12px; padding: 12px 20px; border-radius: v-bind('`${token.borderRadiusLG}px`'); background: v-bind('token.colorBgElevated'); box-shadow: v-bind('token.boxShadowSecondary'); }
.pdf-titlebar { display: flex; gap: 8px; align-items: center; min-height: 33px; padding-inline: 12px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); }
.pdf-titlebar svg { flex: none; color: v-bind('token.colorTextSecondary'); }
.pdf-titlebar > span { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; font-size: 13px; }
.pdf-content { display: flex; flex: 1 1 auto; min-height: 0; min-width: 0; }
.pdf-image-crop-panel { display: flex; flex-direction: column; min-height: 0; min-width: 0; flex: 0 0 min(320px, 48%); border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-image-crop-panel > strong { padding: 8px 10px; color: v-bind('token.colorText'); }
.pdf-image-progress { display: flex; align-items: center; justify-content: center; gap: 8px; min-height: 34px; }
.pdf-viewport { flex: 1 1 0; min-height: 0; min-width: 0; overflow: auto; outline: none; background: v-bind('token.colorFillSecondary'); scrollbar-gutter: stable; }
.pdf-viewport:focus-visible { box-shadow: inset 0 0 0 2px v-bind('token.colorPrimary'); }
.pdf-viewport.is-hand-mode { cursor: grab; touch-action: none; user-select: none; }
.pdf-viewport.is-hand-mode.is-grabbing { cursor: grabbing; }
.pdf-viewport.is-hand-mode.is-grabbing :deep(.pdf-page-canvas) { cursor: grabbing; }
.pdf-page-layout { display: flex; justify-content: center; width: max-content; min-width: 100%; box-sizing: border-box; padding: v-bind('`${pageViewport.padding}px`'); }
.pdf-viewport.is-mobile-editor { touch-action: none; overscroll-behavior: none; overflow-anchor: none; }
.pdf-viewport.is-mobile-reader, .pdf-viewport.is-mobile-reader :deep(.pdf-page-canvas) { touch-action: pan-x pan-y; overscroll-behavior: none; overflow-anchor: none; }
.pdf-page-strip { overflow-anchor: none; transform-origin: 0 0; }
.pdf-page-strip.is-continuous { position: relative; min-width: 100%; }
.pdf-page-strip.is-continuous > .pdf-page-layout { position: absolute; width: 100%; padding: 0 v-bind('`${pageViewport.padding}px`'); }
.pdf-page-layout :deep(.pdf-page-canvas) { box-shadow: v-bind('token.boxShadowSecondary'); }
.pdf-viewport.is-format-painter :deep(.pdf-page-canvas) { cursor: copy; }
.pdf-form-submit-widget { position: absolute; z-index: 2; min-width: 0; padding: 0; border-radius: 0; }
.pdf-form-submit-widget:not(:disabled):hover, .pdf-form-submit-widget:not(:disabled):focus-visible { outline: 1px solid v-bind('token.colorPrimary'); }
</style>
