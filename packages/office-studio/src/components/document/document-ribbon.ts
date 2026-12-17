import { DocBlockType, DocControlType } from '../../domain/document-kinds'
import { documentListMarkerCommand, documentListStartCommand } from '../../features/document/commands/document-list-marker'
import type { Component } from 'vue'
import { OPEN_OFFICE_SIGNATURES } from '../../platform/ribbon/workbench-operations.ts'
import { DOCUMENT_REVIEW_COMMANDS, documentReviewActionRequiresWrite, type DocumentReviewPanelAction } from '../../api/document-revision-commands'
export { documentReviewActionRequiresWrite } from '../../api/document-revision-commands'
import { DOCUMENT_SPELLING_COMMANDS } from '../../api/document-spelling-commands'
import { DOCUMENT_CHART_UI_COMMANDS } from '../../api/document-chart-ui-commands.ts'
import type { DocumentBlock, DocumentModel } from '../../domain/model'
import {
  AlignCenter, AlignJustify, AlignLeft, AlignRight, ArrowLeft, ArrowRight, ArrowUp, Bold, Bookmark, Brush, CalendarDays, Check,
  ClipboardPaste, CodeXml, Columns3, Copy, Expand, FileCog, FilePenLine, Grid2X2, ImagePlus,
  IndentDecrease, IndentIncrease, Italic, Layers2, Link, List, ListCollapse, ListOrdered, ListPlus, ListTodo, ListTree, LockKeyhole, MessageSquarePlus,
  Mail, Minimize, Omega, Palette, PanelTop, Printer, Redo2, RemoveFormatting, Scissors, Search, FileText,
  PaintBucket, SeparatorHorizontal, ShieldCheck, Sigma, Smile, SpellCheck, SquareCheckBig, Strikethrough, Subscript, Superscript, History,
  TextCursorInput, Trash2, Type, Underline, Undo2, X, Quote, MessageSquareText,
} from 'lucide-vue-next'
import { isDocumentListNestingLevel, type DocumentCommand, type DocumentListNestingMenuState } from '../../features/document/commands/document-commands'
import { documentStructureCommandFromMenu } from './document-structure-ribbon'
import { DOCUMENT_PASTE_OPTIONS } from '../../features/document/services/document-clipboard'
import { validateDocumentParagraphStylePatch } from '../../features/document/services/document-settings'
import { DOCUMENT_NAMED_PARAGRAPH_STYLES, orderedSelection, sameTarget, textTargets, type DocumentNamedParagraphStyle, type DocumentSelection } from '../../features/document/model/document-model.ts'
import { documentBlockChildContainers } from '../../features/document/model/document-structural-blocks'
import { documentTableSelectedTextTargets } from '../../features/document/model/document-table-selection'
import type { RibbonItem, RibbonOption, RibbonTab } from '../../platform/ribbon/ribbon-schema'
import { featureSearchRibbonItem, shortcutPanelRibbonItem } from '../../platform/ribbon/feature-search'
import { fontSizeOptions, ribbonFontOptions, type OfficeFontList } from '../../platform/ribbon/ribbon-fonts'
import type { DocumentToolbarState } from './document-toolbar-state'
import type { OfficeDirection } from '../../i18n/regional-settings.ts'
import { localizeRibbon, type OfficeTranslator } from '../../i18n/office-i18n.ts'
import DocumentCharacterPicker from './DocumentCharacterPicker.vue'
import type { DocumentCharacterPreferencesStore } from '../../features/document/stores/document-character-preferences-store'
import DocumentListPicker from './DocumentListPicker.vue'
import DocumentTablePicker from './DocumentTablePicker.vue'
import DocumentColorControl from './DocumentColorControl.vue'
import { DOCUMENT_DEFAULT_TEXT_COLOR, DOCUMENT_STANDARD_COLORS, documentColorIsAutomatic, documentColorPreview, isDocumentColorField } from '../../features/document/services/document-colors'
import { isListPreset, listKind, type ListKind } from '../../features/document/model/document-lists'
import type { HeaderFooterRibbonState, HeaderFooterRibbonKind } from './DocumentHeaderFooterRibbonControl.vue'
import DocumentHeaderFooterRibbonGroup from './DocumentHeaderFooterRibbonGroup.vue'
import { headerFooterControlDisabled } from './document-header-footer-capabilities'
import type { DocumentTocActionState } from '../../features/document/toc/document-toc-command'
import { createDocumentTableRibbon, type DocumentTableRibbonContext } from './document-table-ribbon'
import { documentTableCommandFromRibbon } from './document-table-command-parser'
import { isDocumentTableCommand } from '../../features/document/commands/table-command-types'
import { assertDocumentTableInsertionSize } from '../../features/document/commands/table-insertion'
import { createDocumentNoteRibbon, type DocumentNoteRibbonContext } from './document-note-ribbon'
import { createDocumentStructureRibbon, type DocumentStructureRibbonContext } from './document-structure-ribbon'
import { createDocumentLatexRibbon, type DocumentLatexRibbonContext } from './document-latex-ribbon'
import { createDocumentShapeRibbon, documentShapeInsertRibbonItem, documentShapeObjectRibbonItem, type DocumentShapeRibbonState } from './document-shape-ribbon'
import { createFreehandRibbon, type FreehandRibbonState } from '../../platform/ribbon/freehand-ribbon'
import type { DocumentHyperlinkSelectionState } from '../../features/document/services/document-hyperlinks'
import { DOCUMENT_MAX_FONT_SIZE } from '../../features/document/model/document-font-size'
import { documentZoomOptions } from '../../features/document/services/document-zoom'
import { DOCUMENT_HEADER_FOOTER_COMMANDS } from '../../features/document/controllers/document-header-footer-editor'
import { OFFICE_HISTORY_COMMANDS } from '../../features/history/office-history-ui.ts'
import { assertDocumentTextCaseRequest, isDocumentTextCaseMode } from '../../features/document/services/document-text-case'

export interface DocumentTocContextActionStates { update: DocumentTocActionState; delete: DocumentTocActionState }

export interface DocumentRibbonContext {
  freehand?: FreehandRibbonState
  fontsDisabled?: boolean
  paragraphSettingsDisabled?: boolean
  shapes?: DocumentShapeRibbonState
  watermarkDisabled?: boolean
  mailMergeDisabled?: boolean
  reviewDisabled?: boolean
  reviewReadOnly?: boolean
  reviewTracking?: boolean
  latex?: DocumentLatexRibbonContext
  structuredBlock?: DocumentStructureRibbonContext
  notes?: DocumentNoteRibbonContext
  table?: DocumentTableRibbonContext
  fontList?: OfficeFontList
  locale?: string
  direction?: OfficeDirection
  fontSizeNotation?: 'named' | 'numeric'
  painterActive?: boolean
  painterUnavailable?: boolean
  clearFormatting?: { available: boolean; reason?: string }
  editingShapeText?: boolean
  clipboard?: { copy: boolean; cut: boolean; paste: boolean }
  hyperlink?: DocumentHyperlinkSelectionState
  bookmarks?: { disabled: boolean; reason?: string }
  lastTextColor?: string
  lastHighlightColor?: string
  defaultTextColor?: string
  defaultHighlightColor?: string
  numbering?: { canRestart: boolean; canContinue: boolean }
  listNesting?: DocumentListNestingMenuState
  indentation?: { canDecrease: boolean; canIncrease: boolean }
  state: DocumentToolbarState
  canUndo: boolean
  canRedo: boolean
  undoDisabledReason?: string
  redoDisabledReason?: string
  outline: boolean
  outlineDisabled?: boolean
  focus: boolean
  focusDisabled?: boolean
  fullscreen: boolean
  fullscreenDisabled?: boolean
  printDisabled?: boolean
  findDisabled?: boolean
  permissionPanelDisabled?: boolean
  shortcutPanelOpen?: boolean
  paper: string
  orientation: string
  zoom: number
  zoomDisabled?: boolean
  contentControlsAvailable: boolean
  mode?: 'traditional' | 'modern'
  editingHeaderFooter?: boolean
  editingAuxiliaryContent?: boolean
  imageInsertionDisabled?: boolean
  codeInsertionDisabled?: boolean
  latexInsertion?: { available: boolean; reason?: string }
  /** Structural selections accept only a validated repeating section. */
  controlInsertionDisabled?: boolean
  textControlInsertion?: { inline: boolean; block: boolean }
  tableControlInsertion?: { repeatingAvailable: boolean }
  structureInsertion?: { wrap: { available: boolean; reason?: string }; canOpenCallout: boolean; canOpenColumns: boolean }
  chartInsertionDisabled?: boolean
  flowBreakTargetDisabled?: boolean
  tableInsertionDisabled?: boolean
  tableInsertionDialogDisabled?: boolean
  tableInsertionRequestScope?: string
  tableInsertionOwner?: DocumentModel
  persistentHistory?: { available: boolean; disabled: boolean; reason?: string }
  editingDisabled?: boolean
  selectionHasCode?: boolean
  characterPreferences?: DocumentCharacterPreferencesStore
  pageSettingsDisabled?: boolean
  headerFooterOpenDisabled?: boolean
  paragraphFormattingDisabled?: boolean
  namedStyleDisabled?: boolean
  namedStyleDisabledReason?: string
  /** Character formatting can target an active story independently of body-only tools. */
  textFormattingDisabled?: boolean
  fontSizeDisabled?: boolean
  fontSizeDisabledReason?: string
  headerFooter?: HeaderFooterRibbonState
  selectedContentControl?: {
    id: string
    disabledCommands?: readonly string[]
    type: string
    signature?: boolean
    lock?: string
    placeholder?: string
    showingPlaceholder?: boolean
    appearance?: string
    multiLine?: boolean
    temporary?: boolean
    checkboxStyle?: string
    dateFormat?: string
    dateValue?: string
    parentId?: string
    canSelectParent?: boolean
    placement?: string
    canResetPlaceholder?: boolean
    resetPlaceholderDisabledReason?: string
    canReplacePicture?: boolean
    replacePictureDisabledReason?: string
    canDuplicateItem?: boolean
    duplicateItemDisabledReason?: string
    canDeleteItem?: boolean
    deleteItemDisabledReason?: string
  }
  commentPanelDisabled?: boolean
  commentsPanelOpen?: boolean
  canCreateComment?: boolean
  tableOfContents?: {
    available: boolean
    insertDisabled: boolean
    selectedId?: string
    editDisabled: boolean
    updateDisabled?: boolean
    deleteDisabled?: boolean
    updateReason?: string
    deleteReason?: string
  }
}

const action = (id: string, title: string, icon: Component | undefined, commandId = id, params?: unknown, more: Partial<RibbonItem> = {}): RibbonItem => ({ id, type: 'button', title, icon, commandId, params, ...more })

/** Named Chinese sizes and half-point input are retained project extensions;
 * the underlying font command and selection state follow Univer docs-ui. */
const documentFontSizes = [{ label: '8', value: 8 }, ...fontSizeOptions, { label: '96', value: 96 }]
const chineseFontSizes = [
  ['初号', 42], ['小初', 36], ['一号', 26], ['小一', 24], ['二号', 22], ['小二', 18], ['三号', 16], ['小三', 15],
  ['四号', 14], ['小四', 12], ['五号', 10.5], ['小五', 9], ['六号', 7.5], ['小六', 6.5], ['七号', 5.5], ['八号', 5],
] as const
const chineseNumericFontSizes = [5, 5.5, 6.5, 7.5, 8, 9, 10, 10.5, 11, 12, 14, 15, 16, 18, 20, 22, 24, 26, 28, 36, 42, 48, 72, 96]
const chineseDocumentFontOptions: RibbonOption[] = [
  ...chineseFontSizes.map(([label, fontSize]) => ({ label, value: label, params: { patch: { fontSize }, fontSizeNotation: 'named' } })),
  ...chineseNumericFontSizes.map(value => ({ label: String(value), value })),
]
export function documentRibbonFontOptions(locale?: string): RibbonOption[] {
  const language = locale?.toLowerCase().replaceAll('_', '-')
  return language?.split('-')[0] === 'zh' && language !== 'zh-tw' ? chineseDocumentFontOptions : documentFontSizes
}

function reviewRibbonAction(context: DocumentRibbonContext, name: DocumentReviewPanelAction, label: string,
  icon: Component | undefined, column: number): RibbonItem {
  return action(`doc-review-${name}`, label, icon, DOCUMENT_REVIEW_COMMANDS.open, { action: name }, {
    disabled: context.reviewDisabled || documentReviewActionRequiresWrite(name) && context.reviewReadOnly,
    ...(column ? { showLabel: true, gridLayout: { row: 1, column, rowSpan: 2, showLabel: true } } : {}),
  })
}

export function documentRibbonSelectionHasCode(model: DocumentModel, selection: DocumentSelection): boolean {
  const targets = textTargets(model)
  const { start, end } = orderedSelection(model, selection)
  const selected = selection.tableSelection ? documentTableSelectedTextTargets(model, selection.tableSelection)
    : targets.slice(targets.findIndex(target => sameTarget(target, start)), targets.findIndex(target => sameTarget(target, end)) + 1)
  const selectedIds = new Set(selected.map(target => target.cellBlockId ?? target.blockId))
  const intersects = (blocks: readonly DocumentBlock[], inCode: boolean): boolean => blocks.some(block => {
    const code = inCode || block.type === DocBlockType.Code
    if (code && selectedIds.has(block.id)) return true
    return documentBlockChildContainers(block).some(children => intersects(children, code))
  })
  return intersects(model.blocks, false)
}

export function createDocumentRibbon(context: DocumentRibbonContext, translate?: OfficeTranslator): RibbonTab[] {
  const { state } = context
  const textFormattingDisabled = context.textFormattingDisabled ?? context.editingDisabled
  const fontSizeDisabled = textFormattingDisabled || context.fontSizeDisabled
  const insertTextToolDisabled = Boolean(context.editingDisabled || context.selectionHasCode || context.structuredBlock?.type === DocBlockType.Code)
  const breaksDisabled = insertTextToolDisabled || !!context.editingHeaderFooter || !!context.editingAuxiliaryContent
  const flowBreakDisabled = breaksDisabled || state.hasSelection || !!state.table || !!context.flowBreakTargetDisabled
  const tableInsertDisabled = !!(context.editingDisabled || context.tableInsertionDisabled || state.hasSelection)
  const tocInsertDisabled = context.tableOfContents?.insertDisabled ?? true
  const controlsDisabled = !!context.editingDisabled || !!context.controlInsertionDisabled || !context.contentControlsAvailable || context.tableControlInsertion?.repeatingAvailable === false
  const controlTypeDisabled = (type: string) => {
    if (controlsDisabled) return true
    if (context.tableControlInsertion) return type !== DocControlType.RepeatingSection
    const text = context.textControlInsertion
    if (!text) return false
    if (type === DocControlType.Group || type === DocControlType.RepeatingSection) return !text.block
    if (type === DocControlType.RichText || type === DocControlType.Text || type === DocControlType.DocPartObj) return !text.inline && !text.block
    return !text.inline
  }
  // Univer 1.6.3 docs-sdt-ui InsertSdtMenuFactory is SUBITEMS: choose a type before inserting.
  const contentControlItems = [
    { type: 'richText', title: '富文本控件', icon: FilePenLine },
    { type: 'text', title: '纯文本控件', icon: Type },
    { type: 'picture', title: '图片控件', icon: ImagePlus },
    { type: 'checkbox', title: '复选框控件', icon: SquareCheckBig },
    { type: 'comboBox', title: '组合框控件', icon: ListPlus },
    { type: 'dropDownList', title: '下拉列表控件', icon: ListCollapse },
    { type: 'date', title: '日期控件', icon: CalendarDays },
    { type: 'repeatingSection', title: '重复节控件', icon: Copy },
    { type: 'group', title: '分组控件', icon: Layers2 },
    { type: 'docPartObj', title: '文档部件控件', icon: FileCog },
    { type: 'signature', title: '签名字段', icon: FilePenLine },
  ].map((item, order) => action(`doc-controls-${item.type}`, item.title, item.icon, 'doc.operation.insert-content-control', item.type,
    { order, disabled: controlTypeDisabled(item.type) }))
  const wrapDisabled = !!context.editingDisabled || context.structureInsertion?.wrap.available === false
  const columnsDisabled = !!context.editingDisabled || context.structureInsertion?.canOpenColumns === false
  const calloutDisabled = !!context.editingDisabled || context.structureInsertion?.canOpenCallout === false
  const fontSizes = documentRibbonFontOptions(context.locale)
  const fontSize = state.displayFontSize ?? state.marks.fontSize ?? null
  const namedSize = context.fontSizeNotation !== 'numeric' && fontSizes === chineseDocumentFontOptions
    ? chineseFontSizes.find(([, points]) => points === fontSize)?.[0] : undefined
  const tocLabel = (key: string, fallback: string) => translate?.(key, fallback) ?? fallback
  const { spacingRule = 'auto', lineHeight } = state.paragraph
  const paragraphDisabled = context.paragraphFormattingDisabled === true || context.editingDisabled
  const currentAlignment = state.startAlignment ?? state.paragraph.align ?? 'left'
  const lineSpacingTitle = tocLabel('items.doc-line-height', '行距')
  const mixedLineSpacing = state.mixedParagraph?.some(field => field === 'lineHeight' || field === 'spacingRule')
  const lineSpacingStatus = mixedLineSpacing ? tocLabel('doc.paragraph-settings.mixed', '混合')
    : lineHeight === undefined ? undefined
    : spacingRule === 'auto' ? `${lineHeight}×`
    : `${tocLabel(`doc.paragraph-settings.spacing-rule.${spacingRule}`, spacingRule === 'exact' ? '固定值' : '最小值')} ${lineHeight} px`
  const listControl = (kind: ListKind, icon: Component, title: string, row: number, column: number): RibbonItem => ({
    ...action(`doc-${kind}`, title, icon, 'doc.command.set-block-type', { type: kind }), type: 'split',
    disabled: paragraphDisabled, activated: !state.listPresetMixed && (state.listPreset ? listKind(state.listPreset) === kind : state.blockStyle === kind),
    order: kind === 'numbered' ? 7 : 8, shortcut: kind === 'numbered' ? 'Ctrl+Shift+7' : 'Ctrl+Shift+8', gridLayout: { row, column },
    popupComponent: DocumentListPicker, popupCommandId: 'doc.command.change-list-type',
    popupProps: { kind, title: tocLabel(`items.doc-${kind}`, title), active: state.listPreset,
      listNesting: context.listNesting?.kind === kind ? context.listNesting : undefined,
      canRestart: kind === 'numbered' && Boolean(context.numbering?.canRestart), canContinue: kind === 'numbered' && Boolean(context.numbering?.canContinue) },
  })
  const format = (id: string, title: string, icon: Component, key: 'bold' | 'italic' | 'underline' | 'strike'): RibbonItem => {
    const column = ['bold', 'italic', 'underline', 'strike'].indexOf(key) + 1
    return action(id, title, icon, 'doc.command.format-text', { patch: { [key]: state.marks[key] !== true } }, { order: column - 1, disabled: textFormattingDisabled, activated: state.marks[key] === true,
      shortcut: ({ bold: 'Ctrl+B', italic: 'Ctrl+I', underline: 'Ctrl+U', strike: 'Ctrl+Shift+X' })[key],
      tooltip: state.mixedMarks.includes(key) ? `${title}（混合格式）` : title, gridLayout: { row: 2, column, width: 32, minWidth: 28 } })
  }
  const verticalFormat = (id: string, title: string, icon: Component, value: 'subscript' | 'superscript'): RibbonItem => action(id, title, icon, 'doc.command.format-text', { patch: { verticalAlign: state.marks.verticalAlign === value ? 'baseline' : value } }, { order: value === 'subscript' ? 4 : 5, disabled: textFormattingDisabled, activated: state.marks.verticalAlign === value,
    shortcut: value === 'subscript' ? 'Ctrl+,' : 'Ctrl+.', tooltip: state.mixedMarks.includes('verticalAlign') ? `${title}（混合格式）` : title, gridLayout: { row: 2, column: value === 'subscript' ? 6 : 5, width: 32, minWidth: 28 } })
  const alignments = [{ value: 'left', title: '左对齐', icon: AlignLeft, shortcut: 'Ctrl+Shift+L' }, { value: 'center', title: '居中', icon: AlignCenter, shortcut: 'Ctrl+Shift+E' }, { value: 'right', title: '右对齐', icon: AlignRight, shortcut: 'Ctrl+Shift+R' }, { value: 'justify', title: '两端对齐', icon: AlignJustify, shortcut: 'Ctrl+Shift+J' }]
  const palette = (id: string, title: string, key: 'color' | 'highlight', icon: Component): RibbonItem => {
    const defaultColor = key === 'color' ? context.defaultTextColor ?? DOCUMENT_DEFAULT_TEXT_COLOR : context.defaultHighlightColor ?? '#315bc2'
    const selectedPreset = !state.mixedMarks.includes(key) && !documentColorIsAutomatic(key, state.marks[key])
      ? documentColorPreview(key, state.marks[key], defaultColor).toLowerCase() : undefined
    const lastColor = (key === 'color' ? context.lastTextColor : context.lastHighlightColor) ?? defaultColor
    return {
      id, type: 'split', title, icon, order: key === 'color' ? 8 : 9, disabled: textFormattingDisabled,
      commandId: 'doc.command.format-text', params: { patch: { [key]: lastColor } }, value: lastColor, swatch: documentColorPreview(key, lastColor, defaultColor),
      inlineComponent: DocumentColorControl, popupCommandId: 'doc.command.format-text', popupProps: {
        title: tocLabel(`items.${id}`, title), field: key, icon, defaultColor, lastColor,
        selectedColor: state.marks[key], mixed: state.mixedMarks.includes(key),
      },
      gridLayout: { row: 2, column: key === 'color' ? 8 : 7, width: 40, minWidth: 38 },
      children: [
        ...DOCUMENT_STANDARD_COLORS.map((color) => action(`${id}-preset-${color.slice(1)}`, color.toUpperCase(), icon, 'doc.command.format-text', { patch: { [key]: color } }, { activated: selectedPreset === color, tooltip: color.toUpperCase(), swatch: color })),
        action(`${id}-reset`, tocLabel('document.color.reset', '重置颜色'), RemoveFormatting, 'doc.command.format-text', { patch: { [key]: defaultColor } }),
        action(`${id}-clear`, tocLabel(key === 'color' ? 'document.color.automatic' : 'document.color.noBackground', key === 'color' ? '自动文字颜色' : '无背景'), RemoveFormatting, 'doc.command.format-text', { patch: {}, clearFields: [key] }, { activated: !state.mixedMarks.includes(key) && documentColorIsAutomatic(key, state.marks[key]) }),
      ],
    }
  }
  const tabs: RibbonTab[] = [
    { id: 'home', title: '开始', order: 0, groups: [
      { id: 'doc-history', title: '历史与剪贴板', order: 0, items: [
        action('doc-undo', '撤销', context.direction === 'rtl' ? Redo2 : Undo2, 'core.command.undo', undefined, { disabled: !context.canUndo, disabledReason: context.undoDisabledReason ?? '没有可撤销的文档更改', shortcut: 'Ctrl+Z', gridLayout: { row: 1, column: 1, iconSize: 18 } }),
        action('doc-redo', '重做', context.direction === 'rtl' ? Undo2 : Redo2, 'core.command.redo', undefined, { disabled: !context.canRedo, disabledReason: context.redoDisabledReason ?? '没有可重做的文档更改', shortcut: 'Ctrl+Y', gridLayout: { row: 2, column: 1, iconSize: 18 } }),
        action('doc-format-painter', '格式刷', Brush, 'ui.operation.activate-format-painter', undefined, { titleKey: 'ui.formatPainter', subId: 'ui.operation.continuous-format-painter', activated: !!context.painterActive, disabled: !context.painterActive && context.painterUnavailable, gridLayout: { row: 1, column: 2, showLabel: false } }),
        action('doc-clear-format', '清除格式', RemoveFormatting, 'ui.command.clear-formatting', undefined, { titleKey: 'ui.clearFormatting', disabled: context.clearFormatting ? !context.clearFormatting.available : context.painterUnavailable, disabledReason: context.clearFormatting?.reason, gridLayout: { row: 2, column: 2, showLabel: false } }),
        { ...action('doc-paste', '粘贴', ClipboardPaste, 'doc.command.paste-special', undefined, { order: 4, shortcut: 'Ctrl+V', hidden: context.editingShapeText, disabled: context.clipboard ? !context.clipboard.paste : context.editingDisabled, gridLayout: { row: 1, column: 3, rowSpan: 2, showLabel: true } }), type: 'menu', children:
          DOCUMENT_PASTE_OPTIONS.map(({ value, label }) => action(`doc-paste-mode-${value}`, tocLabel(`doc.context.paste-special.${value}`, label), undefined, 'doc.command.paste-special', { value })) },
      ] },
      { id: 'doc-format', title: '字体与样式', order: 1, items: [
        { id: 'doc-block-style', type: 'select', title: '段落样式', order: 5.5, disabled: context.editingDisabled || context.namedStyleDisabled, disabledReason: context.namedStyleDisabledReason, width: 120, value: state.namedStyle?.startsWith('heading') ? `H${state.namedStyle.slice(-1)}` : state.namedStyle ?? state.blockStyle ?? null, placeholder: '段落样式', gridLayout: { row: 1, column: 1, columnSpan: 2, width: 80, minWidth: 72 }, options: [
          ...([
            ['normal', 'normal', 'Normal'], ['title', 'title', 'Title'], ['subtitle', 'subtitle', 'Subtitle'],
            ['H1', 'heading1', 'Heading 1'], ['H2', 'heading2', 'Heading 2'], ['H3', 'heading3', 'Heading 3'],
            ['H4', 'heading4', 'Heading 4'], ['H5', 'heading5', 'Heading 5'],
          ] as const).map(([value, namedStyle, label]) => {
            const style = DOCUMENT_NAMED_PARAGRAPH_STYLES[namedStyle]
            return { label, value, preview: { fontSize: `${style.fontSize}px`, fontWeight: style.bold ? 700 : 400, color: style.color ? 'var(--ant-color-text-secondary, currentColor)' : undefined }, commandId: 'doc.command.set-paragraph-named-style', params: { namedStyle } }
          }),
        ] },
        { id: 'doc-font-family', type: 'select', edit: { kind: 'font' }, title: '字体', order: 7, disabled: textFormattingDisabled, width: 112, value: state.marks.fontFamily ?? null, placeholder: '混合字体', commandId: 'doc.command.format-text', gridLayout: { row: 1, column: 3, columnSpan: 4, width: 140, minWidth: 124 }, options: ribbonFontOptions(state.marks.fontFamily, context.fontList), valueParams: (value) => ({ patch: { fontFamily: value } }) },
        { id: 'doc-font-size', type: 'select', edit: { kind: 'number', min: 1, max: DOCUMENT_MAX_FONT_SIZE }, title: '字号', order: 6, disabled: fontSizeDisabled, disabledReason: context.fontSizeDisabledReason, width: 60, value: namedSize ?? fontSize, placeholder: '混合', commandId: 'doc.command.format-text', gridLayout: { row: 1, column: 7, columnSpan: 2, width: 84, minWidth: 80 },
          options: fontSizes, valueParams: value => ({ patch: { fontSize: Math.floor((Number(value) + 0.4) * 2) / 2 }, fontSizeNotation: 'numeric' }) },
        action('doc-font-size-increase', '增大字号', Expand, 'doc.command.change-font-size', { direction: 1 },
          { order: 8.1, disabled: fontSizeDisabled, disabledReason: context.fontSizeDisabledReason, shortcut: 'Ctrl+]', gridLayout: { row: 1, column: 9, width: 32, minWidth: 28 } }),
        action('doc-font-size-decrease', '减小字号', Minimize, 'doc.command.change-font-size', { direction: -1 },
          { order: 8.2, disabled: fontSizeDisabled, disabledReason: context.fontSizeDisabledReason, shortcut: 'Ctrl+[', gridLayout: { row: 1, column: 10, width: 32, minWidth: 28 } }),
        format('doc-bold', '加粗', Bold, 'bold'), format('doc-italic', '斜体', Italic, 'italic'), format('doc-underline', '下划线', Underline, 'underline'), format('doc-strike', '删除线', Strikethrough, 'strike'),
        verticalFormat('doc-superscript', '上标', Superscript, 'superscript'), verticalFormat('doc-subscript', '下标', Subscript, 'subscript'),
        palette('doc-highlight', '文本高亮', 'highlight', PaintBucket), palette('doc-text-color', '字体颜色', 'color', Palette),
        { id: 'doc-change-case', type: 'menu', title: '更改大小写', icon: TextCursorInput, order: 9.5,
          disabled: textFormattingDisabled, gridLayout: { row: 2, column: 9, width: 32, minWidth: 28 }, children: [
            ['sentence', '句首字母大写'], ['lower', '小写'], ['upper', '大写'], ['capitalize', '每个单词首字母大写'], ['toggle', '切换大小写'],
          ].map(([mode, label]) => action(`doc-change-case-${mode}`, label!, undefined, 'doc.command.change-text-case', { mode }, { disabled: textFormattingDisabled })) },
        action('doc-font-assets', '文档字体资源', FileCog, 'doc.operation.open-font-assets', undefined,
          { order: 10, disabled: context.fontsDisabled, gridLayout: { row: 1, column: 11, rowSpan: 2, showLabel: true } }),
      ] },
      { id: 'doc-layout', title: '段落与列表', order: 2, items: [
        { id: 'doc-align', order: 2, type: 'menu', title: '段落对齐', disabled: paragraphDisabled, icon: alignments.find((item) => item.value === currentAlignment)?.icon ?? AlignLeft, gridLayout: { row: 1, column: 1 }, children: alignments.map((item) => action(`doc-align-${item.value}`, item.title, item.icon, 'doc.command.format-paragraph', { patch: { align: item.value } }, { activated: currentAlignment === item.value, shortcut: item.shortcut })) },
        listControl('numbered', ListOrdered, '有序列表', 2, 1),
        listControl('bullet', List, '无序列表', 1, 2),
        action('doc-checklist', '清单', ListTodo, 'doc.command.set-block-type', { type: 'checklist' }, { order: 9, disabled: paragraphDisabled, activated: !state.listPresetMixed && state.blockStyle === 'checklist', gridLayout: { row: 2, column: 2 } }),
        action('doc-header-footer', '页眉和页脚', PanelTop, DOCUMENT_HEADER_FOOTER_COMMANDS.open, undefined, { order: 10, hidden: context.mode === 'modern', disabled: context.headerFooterOpenDisabled, showLabel: true, gridLayout: { row: 1, column: 3, rowSpan: 2, showLabel: true } }),
      ] },
      { id: 'doc-others', title: '其他', order: 3, items: [
        action('doc-permissions', '文档权限', ShieldCheck, 'doc.operation.open-permissions', undefined, { order: 0, disabled: context.permissionPanelDisabled, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }),
        action('doc-print', '打印文档', Printer, 'doc.command.print', undefined, { order: 0.1, disabled: context.printDisabled, showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }),
        shortcutPanelRibbonItem(tocLabel('shortcut-panel.title', '快捷键面板'), context.shortcutPanelOpen),
        featureSearchRibbonItem(tocLabel('feature-search.title', '搜索功能')),
        action('doc-find', '查找', Search, 'ui.operation.open-find-dialog', undefined, { order: 3, disabled: context.findDisabled, shortcut: 'Ctrl+F', gridLayout: { row: 1, column: context.persistentHistory?.available ? 5 : 3 } }),
        action(OFFICE_HISTORY_COMMANDS.docs, '编辑历史', History, OFFICE_HISTORY_COMMANDS.docs, undefined, {
          titleKey: 'docs-history-ui.menu.history', order: 100, hidden: !context.persistentHistory?.available,
          disabled: context.persistentHistory?.disabled, disabledReason: context.persistentHistory?.reason,
          showLabel: true, gridLayout: { row: 1, column: 3, rowSpan: 2, columnSpan: 2, showLabel: true },
        }),
      ] },
      { id: 'doc-layout-extensions', title: '段落工具', order: 4, items: [
        { id: 'doc-extra-styles', type: 'menu', title: '更多段落样式', icon: FileText, order: 10, disabled: context.editingDisabled, gridLayout: { row: 1, column: 3 }, children: [
          action('doc-heading-six', tocLabel('options.doc.doc-block-style.H6', '标题 6'), undefined, 'doc.command.set-block-type', { type: 'heading', level: 6 }, { activated: state.blockStyle === 'H6' }),
          action('doc-quote', tocLabel('options.doc.doc-block-style.quote', '引用'), undefined, 'doc.operation.insert-quote', undefined, { disabled: wrapDisabled, disabledReason: context.structureInsertion?.wrap.reason, activated: context.structuredBlock?.type === DocBlockType.Quote || state.blockStyle === 'quote' }),
        ] },
        action('doc-indent-less', '减少缩进', IndentDecrease, 'doc.command.change-paragraph-indent', { direction: -1 }, { disabled: context.editingDisabled || !(context.indentation?.canDecrease ?? ((state.paragraph.indentStart ?? (state.paragraph.indent ?? 0) * 24) !== 0)), disabledReason: '当前选区无法减少缩进', gridLayout: { row: 1, column: 1 } }),
        action('doc-indent-more', '增加缩进', IndentIncrease, 'doc.command.change-paragraph-indent', { direction: 1 }, { disabled: context.editingDisabled || !(context.indentation?.canIncrease ?? true), disabledReason: '当前选区无法增加缩进', gridLayout: { row: 2, column: 1 } }),
        // Retained spacing presets extend Univer docs-ui's paragraph-setting/line-spacing.ts;
        // they use the same paragraph command, rule and authored line-height model.
        { id: 'doc-line-height', type: 'menu', title: '行距', disabled: paragraphDisabled, icon: ListCollapse, showLabel: true,
          tooltip: lineSpacingStatus ? `${lineSpacingTitle} (${lineSpacingStatus})` : lineSpacingTitle,
          gridLayout: { row: 1, column: 2, width: 100, minWidth: 72, showLabel: true }, children: [
            ...['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map(label => {
              const multiplier = Number(label)
              return action(`doc-line-height-${multiplier}`, label, undefined, 'doc.command.format-paragraph', { patch: { spacingRule: 'auto', lineHeight: multiplier } },
                { activated: !mixedLineSpacing && spacingRule === 'auto' && lineHeight !== undefined && Math.abs(lineHeight - multiplier) < 0.0001 })
            }),
            action('doc-line-spacing-options', '行距参数', undefined, 'sidebar.operation.doc-paragraph-setting-panel', undefined, { disabled: context.paragraphSettingsDisabled }),
            { id: 'doc-line-spacing-separator', title: '', type: 'button', separator: true },
            ...(['before', 'after'] as const).map(position => {
              const remove = state.paragraphSpacing?.[position] === true
              const title = `${remove ? '删除' : '增加'}${position === 'before' ? '段前' : '段后'}间距`
              return action(`doc-toggle-space-${position}`, title, undefined, 'doc.command.toggle-paragraph-spacing', { position },
                { titleKey: `items.doc-${remove ? 'remove' : 'add'}-space-${position}` })
            }),
          ] },
        { id: 'doc-paragraph-spacing', type: 'menu', title: '段落间距', disabled: paragraphDisabled, icon: IndentIncrease, gridLayout: { row: 2, column: 2 }, children: [
          ...(['spaceBefore', 'spaceAfter'] as const).map(key => {
            const auto = key === 'spaceBefore' ? 'beforeAutoSpacing' : 'afterAutoSpacing'
            const manual = !state.paragraph[auto] && !state.mixedParagraph?.includes(auto)
            return { id: `doc-${key}`, type: 'menu' as const, title: key === 'spaceBefore' ? '段前间距' : '段后间距', children: [0, 6, 8, 12, 18, 24, 36].map((value) => action(`doc-${key}-${value}`, `${value} 像素`, IndentIncrease, 'doc.command.format-paragraph', { patch: { [key]: value } }, { activated: manual && state.paragraph[key] === value })) }
          }),
        ] },
      ] },
      { id: 'doc-home-extensions', title: '其他工具', order: 5, items: [
        action('doc-copy', '复制', Copy, 'doc.command.copy', undefined, { disabled: context.clipboard ? !context.clipboard.copy : !state.hasSelection, shortcut: 'Ctrl+C', gridLayout: { row: 1, column: 1 } }),
        action('doc-cut', '剪切', Scissors, 'doc.command.cut', undefined, { disabled: context.clipboard ? !context.clipboard.cut : !state.hasSelection || context.editingDisabled, shortcut: 'Ctrl+X', gridLayout: { row: 2, column: 1 } }),
        action('doc-outline', '文档大纲', ListTree, 'doc.operation.toggle-outline', undefined, { activated: context.outline, disabled: context.outlineDisabled, showLabel: true, gridLayout: { row: 1, column: 2, rowSpan: 2, showLabel: true } }),
        action('doc-focus', '专注模式', Expand, 'doc.operation.toggle-focus', undefined, { activated: context.focus, disabled: context.focusDisabled, showLabel: true, gridLayout: { row: 1, column: 3, rowSpan: 2, showLabel: true } }),
      ] },
    ] },
    { id: 'insert', title: '插入', order: 1, groups: [
      { id: 'doc-insert-media', title: '媒体', order: 0, items: [
      documentShapeInsertRibbonItem(context.shapes?.canInsert ?? !context.editingDisabled),
      { ...action('doc-breaks', '分页符和分节符', Columns3, 'doc.operation.open-breaks', undefined, { order: 4, hidden: context.mode === 'modern',
        disabled: breaksDisabled || !!state.table,
        showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }), type: 'menu', children: [
        action('doc-column-break', '分栏符', undefined, 'doc.command.insert-column-break', undefined, { disabled: flowBreakDisabled }),
        { id: 'doc-section-breaks', type: 'menu', title: '分节符', disabled: flowBreakDisabled, children: [
          ...([
            ['nextPage', '下一页'],
            ['continuous', '连续'],
            ['nextColumn', '下一栏'],
            ['evenPage', '偶数页'],
            ['oddPage', '奇数页'],
          ] as const).map(([type, title]) => action(`doc-section-break-${type}`, title, undefined, 'doc.command.insert-section-break', { type }, { disabled: flowBreakDisabled })),
        ] },
        action('doc-page-break', '分页符', undefined, 'doc.command.insert-page-break', undefined, { disabled: breaksDisabled || !!state.table }),
      ] },
      { ...action('doc-table', '表格', Grid2X2, 'doc.command.create-table', { rowCount: 3, colCount: 5 }, { order: 2, disabled: tableInsertDisabled, gridLayout: { row: 1, column: 2 } }),
        type: 'menu', popupComponent: DocumentTablePicker, popupCommandId: 'doc.command.create-table',
        popupProps: { advancedDisabled: context.tableInsertionDialogDisabled, requestScope: context.tableInsertionRequestScope, owner: context.tableInsertionOwner } },
      { ...action('doc-emoji', '表情', Smile, 'doc.operation.open-characters', 'emoji', { order: 5, disabled: insertTextToolDisabled, gridLayout: { row: 1, column: 3 } }), type: 'menu', popupComponent: DocumentCharacterPicker, popupProps: { mode: 'emoji', preferences: context.characterPreferences }, popupCommandId: 'doc.command.insert-special-character' },
      { ...action('doc-symbol', '符号', Omega, 'doc.operation.open-characters', 'symbol', { order: 6, disabled: insertTextToolDisabled, gridLayout: { row: 2, column: 3 } }), type: 'menu', popupComponent: DocumentCharacterPicker, popupProps: { mode: 'symbol', preferences: context.characterPreferences }, popupCommandId: 'doc.command.insert-special-character' },
      action('doc-image', '图片', ImagePlus, 'doc.command.insert-float-image', undefined, { order: 0, disabled: context.editingDisabled || context.imageInsertionDisabled, gridLayout: { row: 1, column: 4 } }),
      action('doc-insert-chart', '图表', Grid2X2, DOCUMENT_CHART_UI_COMMANDS.insert, undefined, { order: 2.5,
        disabled: context.editingDisabled || context.chartInsertionDisabled, gridLayout: { row: 2, column: 4 } }),
      action('doc-link', '链接', Link, 'doc.operation.show-hyper-link-edit-popup', undefined, { order: 1,
        disabled: context.hyperlink ? !context.hyperlink.available : context.editingDisabled || !state.hasSelection,
        disabledReason: context.hyperlink?.reason, shortcut: 'Ctrl+K', gridLayout: { row: 1, column: 5 } }),
      action('doc-divider', '分隔线', SeparatorHorizontal, 'doc.command.horizontal-line', undefined, { order: 4, disabled: insertTextToolDisabled || !!state.hasTableRange, gridLayout: { row: 2, column: 5 } }),
      action('doc-insert-quote', '引用块', Quote, 'doc.operation.insert-quote', undefined, { order: 6, disabled: wrapDisabled,
        disabledReason: context.structureInsertion?.wrap.reason, gridLayout: { row: 1, column: 6 } }),
      action('doc-insert-callout', '标注块', MessageSquareText, 'doc.operation.insert-callout', undefined, { order: 5,
        disabled: calloutDisabled, gridLayout: { row: 2, column: 6 } }),
      action('doc-code-block', '代码块', CodeXml, 'doc.operation.insert-code-block', undefined, { order: 7, disabled: context.editingDisabled || context.codeInsertionDisabled, gridLayout: { row: 1, column: 7 } }),
      action('doc-latex', 'LaTeX 公式', Sigma, 'doc.operation.open-latex', undefined, { order: 8, disabled: context.editingDisabled || context.latexInsertion?.available === false, disabledReason: context.latexInsertion?.reason, gridLayout: { row: 2, column: 7 } }),
      ] },
      { id: 'doc-insert-cell', title: '目录', order: 1, items: [{
        ...action('doc-insert-table-of-contents', tocLabel('document.toc.insert', 'Table of Contents'), ListTree, 'doc.operation.insert-table-of-contents', undefined, {
          order: 7,
          hidden: context.tableOfContents?.available !== true,
          disabled: tocInsertDisabled,
          tooltip: tocLabel('document.toc.insert', 'Table of Contents'),
          showLabel: true,
          gridLayout: { row: 1, column: 1, showLabel: true },
        }),
        type: 'menu',
        children: [
          action('doc-insert-table-of-contents-automatic', tocLabel('document.toc.automatic', 'Automatic table'), ListTree, 'doc.operation.insert-table-of-contents', { mode: 'automatic' }, { disabled: tocInsertDisabled }),
          action('doc-insert-table-of-contents-custom', tocLabel('document.toc.custom', 'Custom table of contents'), FileCog, 'doc.operation.insert-table-of-contents', { mode: 'custom' }, { disabled: tocInsertDisabled }),
        ],
      },
      { id: 'doc-controls', title: '内容控件', icon: SquareCheckBig, order: 7.1, showLabel: true,
        disabled: contentControlItems.every(item => item.disabled), disabledReason: !context.contentControlsAvailable ? '内容控件需要连接文档命令服务' : undefined,
        gridLayout: { row: 2, column: 1, showLabel: true }, type: 'menu', children: contentControlItems },
      ] },
      { id: 'doc-insert-structured-blocks', title: '高级块', order: 2, items: [
        { ...action('doc-insert-column-group', '多栏组', Columns3, 'doc.operation.insert-column-group', undefined, { order: 2, disabled: columnsDisabled,
          gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }), type: 'split', children: [
          ...[2, 3, 4, 5].map(columnCount => action(`doc-insert-column-group-${columnCount}`, `${columnCount} 栏`, undefined, 'doc.operation.insert-column-group', { columnCount }, { disabled: wrapDisabled, disabledReason: context.structureInsertion?.wrap.reason })),
          action('doc-insert-column-group-custom', '设置比例和间距', undefined, 'doc.operation.insert-column-group', undefined, { disabled: columnsDisabled }),
        ] },
      ] },
      { id: 'doc-insert-extensions', title: '更多', order: 3, items: [
        action('doc-comment-toggle', '评论', MessageSquarePlus, 'docs.operation.toggle-comment-panel', undefined, { order: 0, disabled: context.commentPanelDisabled, activated: context.commentsPanelOpen, gridLayout: { row: 1, column: 1, showLabel: true } }),
        action('doc-comment-add', '添加评论', MessageSquarePlus, 'docs.operation.start-add-comment', undefined, { order: 0.1, disabled: !context.canCreateComment, disabledReason: '选择文本后可添加评论', gridLayout: { row: 2, column: 1, showLabel: true } }),
        documentShapeObjectRibbonItem(),
        action('doc-bookmarks', '书签', Bookmark, 'doc.operation.open-bookmarks', undefined, { order: 2, disabled: context.bookmarks?.disabled,
          disabledReason: context.bookmarks?.reason, gridLayout: { row: 1, column: 3, showLabel: true } }),
        action('doc-author-watermark', '作者水印', FileText, 'doc.operation.edit-document-watermarks', undefined, { order: 3, disabled: context.watermarkDisabled,
          showLabel: true, gridLayout: { row: 1, column: 4, rowSpan: 2, showLabel: true } }),
      ] },
    ] },
    // Accepted review/mail-merge extensions use the Docs plugin Ribbon and
    // command model. Their additional tab placement remains a local extension.
    { id: 'collaboration', title: '协作', order: 1.5, groups: [
      { id: 'doc-review', title: '修订', order: 0, items: [
        { ...reviewRibbonAction(context, 'toggle', '跟踪更改', TextCursorInput, 1), activated: context.reviewTracking, type: 'split', children: [
          reviewRibbonAction(context, 'local-on', '仅为我开启', undefined, 0),
          reviewRibbonAction(context, 'local-off', '仅为我关闭', undefined, 0),
          reviewRibbonAction(context, 'global-on', '为所有人开启', undefined, 0),
          reviewRibbonAction(context, 'global-off', '为所有人关闭', undefined, 0),
        ] },
        { ...reviewRibbonAction(context, 'open', '审阅显示', FileText, 2), type: 'split', children: [
          { ...reviewRibbonAction(context, 'open', '审阅列表', undefined, 0), id: 'doc-review-list' },
          reviewRibbonAction(context, 'markup', '完整标记', undefined, 0),
          reviewRibbonAction(context, 'original', '原始版', undefined, 0),
          reviewRibbonAction(context, 'final', '最终版', undefined, 0),
        ] },
        reviewRibbonAction(context, 'previous', '上一处', ArrowLeft, 3),
        reviewRibbonAction(context, 'next', '下一处', ArrowRight, 4),
        ...(['accept', 'reject'] as const).map((decision, index) => {
          const title = decision === 'accept' ? '接受' : '拒绝'
          return { ...reviewRibbonAction(context, decision, title, decision === 'accept' ? Check : X, index + 5), type: 'split' as const, children: [
            reviewRibbonAction(context, `${decision}-and-next`, `${title}并到下一处`, undefined, 0),
            reviewRibbonAction(context, `${decision}-selection`, `${title}选区`, undefined, 0),
            reviewRibbonAction(context, `${decision}-all`, `${title}全部`, undefined, 0),
          ] }
        }),
      ] },
      { id: 'doc-compare', title: '比较和合并', order: 7, items: [
        reviewRibbonAction(context, 'compare', '比较文档', Search, 1),
        reviewRibbonAction(context, 'combine', '合并文档修订', Layers2, 2),
      ] },
      { id: 'doc-signatures', title: '数字签名', order: 7.5, items: [
        action('doc-open-signatures', '数字签名', ShieldCheck, OPEN_OFFICE_SIGNATURES, undefined,
          { showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }),
      ] },
      { id: 'doc-proofing', title: '校对', order: 8, items: [
        action('doc-open-spelling', '拼写检查', SpellCheck, DOCUMENT_SPELLING_COMMANDS.open, undefined, {
          disabled: context.reviewDisabled, showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
        }),
        reviewRibbonAction(context, 'autocorrect', '自动更正选项', TextCursorInput, 2),
      ] },
      { id: 'doc-mail-merge', title: '邮件合并', order: 9, items: [
        action('doc-open-mail-merge', '邮件合并', Mail, 'doc.operation.open-mail-merge', undefined, {
          disabled: context.mailMergeDisabled ?? context.editingDisabled, showLabel: true,
          gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
        }),
      ] },
    ] },
    { id: 'view', title: '视图', order: 2, groups: [
      { id: 'doc-display', title: '显示', order: 0, items: [
      action('doc-page-settings', '页面设置', FileCog, 'docs.operation.open-page-setting', undefined, { disabled: context.pageSettingsDisabled, showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }),
      { id: 'doc-zoom', type: 'select', title: '缩放', width: 90, value: context.zoom, disabled: context.zoomDisabled, commandId: 'doc.operation.set-zoom-ratio',
        valueParams: value => ({ zoomRatio: Number(value) / 100 }), gridLayout: { row: 1, column: 2 }, options: documentZoomOptions(context.zoom) },
      action('doc-fullscreen', context.fullscreen ? '退出全屏' : '全屏', context.fullscreen ? Minimize : Expand, 'doc.operation.toggle-fullscreen', undefined, { titleKey: context.fullscreen ? 'common.fullscreen.exit' : 'common.fullscreen.enter', activated: context.fullscreen, disabled: context.fullscreenDisabled, gridLayout: { row: 2, column: 2 } }),
      ] },
    ] },
  ]
  if (context.headerFooter?.visible && context.mode !== 'modern') {
    const headerFooter = context.headerFooter
    const headerFooterControl = (kind: HeaderFooterRibbonKind, title: string, icon: Component, order: number): RibbonItem => ({
      id: `doc-header-footer-${kind}`,
      type: 'button',
      title,
      icon,
      order,
      disabled: headerFooterControlDisabled(kind, headerFooter),
      inlineComponent: DocumentHeaderFooterRibbonGroup,
      popupProps: { kind, title, state: headerFooter },
      popupCommandId: 'doc.operation.header-footer-control',
      gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
    })
    tabs.push({
      id: 'header-footer',
      title: '页眉和页脚',
      order: 90,
      contextual: true,
      groups: [
        ...[
          headerFooterControl('insertion', '插入', FileText, 0),
          headerFooterControl('navigation', '导航', PanelTop, 1),
          headerFooterControl('options', '选项', FileCog, 2),
          headerFooterControl('position', '位置', IndentIncrease, 3),
        ].map(item => ({ id: item.id, title: item.title, order: item.order, items: [item] })),
        { id: 'header-footer-close', title: '关闭', order: 5, items: [action('doc-header-footer-close', '关闭页眉和页脚', X, DOCUMENT_HEADER_FOOTER_COMMANDS.close, undefined, {
            order: 5,
            disabled: headerFooter.navigationDisabled,
            showLabel: true,
            gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
          })] },
      ],
    })
  }
  if (context.tableOfContents?.selectedId) {
    const tocId = context.tableOfContents.selectedId
    tabs.push({
      id: 'table-of-contents',
      title: tocLabel('document.toc.insert', 'Table of Contents'),
      order: 100,
      contextual: true,
      groups: [{
        id: 'table-of-contents-manage',
        title: tocLabel('document.toc.manage', 'Manage'),
        order: 0,
        items: [
          action('doc-update-table-of-contents', tocLabel('document.toc.update', 'Update Table of Contents'), ListTree, 'doc.operation.open-table-of-contents-dialog', { tocId }, {
            showLabel: true,
            disabled: context.tableOfContents.updateDisabled ?? context.tableOfContents.editDisabled,
            disabledReason: context.tableOfContents.updateReason,
            gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
          }),
          action('doc-delete-table-of-contents', tocLabel('document.toc.delete', 'Remove Table of Contents'), Trash2, 'doc.command.delete-table-of-contents', { tocId }, {
            showLabel: true,
            disabled: context.tableOfContents.deleteDisabled ?? context.tableOfContents.editDisabled,
            disabledReason: context.tableOfContents.deleteReason,
            gridLayout: { row: 1, column: 2, rowSpan: 2, showLabel: true },
          }),
        ],
      }],
    })
  }
  const latexRibbon = context.latex && createDocumentLatexRibbon(context.latex, translate)
  if (latexRibbon) tabs.push(latexRibbon)
  if (context.selectedContentControl) {
    const control = context.selectedContentControl
    const values: RibbonItem[] = []
    if (control.type === DocControlType.Checkbox) {
      values.push({
        ...action('doc-controls-checkbox-style', '复选框样式', SquareCheckBig, 'doc.command.set-selected-sdt-checkbox-style'),
        type: 'select', value: control.checkboxStyle ?? null, placeholder: '自定义', order: 0,
        disabled: context.editingDisabled,
        hidden: ['contentLocked', 'sdtContentLocked'].includes(control.lock ?? ''), gridLayout: { row: 1, column: 1, showLabel: true },
        options: [
          { value: 'Cross', label: '叉号' }, { value: 'Check', label: '勾选' },
          { value: 'Minimal', label: '简洁' }, { value: 'Round', label: '圆形' },
        ], valueParams: value => ({ value }),
      })
    }
    if (control.type === DocControlType.Picture) values.push(action('doc-controls-change-picture', control.signature ? '填写签名' : '更换图片', control.signature ? FilePenLine : ImagePlus, 'doc.command.change-selected-sdt-picture', undefined, {
      disabled: control.canReplacePicture === false, disabledReason: control.replacePictureDisabledReason, order: 1,
      gridLayout: { row: 1, column: 1, showLabel: true },
    }))
    if (control.type === DocControlType.Date) values.push({
      ...action('doc-controls-date-format', '日期格式', CalendarDays, 'doc.command.set-selected-sdt-date-format'),
      type: 'select', value: control.dateFormat ?? 'yyyy-MM-dd', order: 2, gridLayout: { row: 1, column: 1, showLabel: true },
      disabled: context.editingDisabled || (['contentLocked', 'sdtContentLocked'].includes(control.lock ?? '') && !control.showingPlaceholder && !!control.dateValue),
      options: ['yyyy-MM-dd', 'yyyy/MM/dd', 'M/d/yyyy', 'dd MMM yyyy', 'MMMM d, yyyy'].map(value => ({ value, label: value })),
      valueParams: value => ({ value }),
    })
    if (control.placeholder || control.signature) values.push(action('doc-controls-reset-placeholder', control.signature ? '清除签名' : '恢复占位符', TextCursorInput, 'doc.command.reset-selected-sdt-placeholder', undefined, {
      disabled: !control.canResetPlaceholder, disabledReason: control.resetPlaceholderDisabledReason, order: 3, gridLayout: { row: 1, column: 2, showLabel: true },
    }))
    if (control.type === DocControlType.Text) values.push(action('doc-controls-multiline', '允许换行', TextCursorInput, 'doc.command.toggle-selected-sdt-multiline', undefined, {
      activated: control.multiLine, disabled: context.editingDisabled, order: 4, gridLayout: { row: 1, column: 1, showLabel: true },
    }))
    if (control.type === DocControlType.Text || control.type === DocControlType.RichText) values.push(action('doc-controls-temporary', '编辑后移除', RemoveFormatting, 'doc.command.toggle-selected-sdt-temporary', undefined, {
      activated: control.temporary, disabled: context.editingDisabled, order: 5, gridLayout: { row: 2, column: 1, showLabel: true },
    }))
    const behavior: RibbonItem[] = [
      { id: 'doc-controls-appearance', type: 'select', title: '外观', icon: Layers2, order: 0,
        value: control.appearance ?? 'boundingBox', commandId: 'doc.command.set-selected-sdt-appearance', disabled: context.editingDisabled,
        gridLayout: { row: 1, column: 1, showLabel: true }, options: [
          { label: '边界框', value: 'boundingBox' }, { label: '开始/结束标记', value: 'tags' }, { label: '不显示标记', value: 'hidden' },
        ].map(option => ({ ...option, commandId: 'doc.command.set-selected-sdt-appearance', params: { value: option.value } })), valueParams: value => ({ value }) },
      { id: 'doc-controls-lock', type: 'select', title: '锁定', icon: LockKeyhole, order: 1,
        value: control.lock === 'controlLocked' ? 'sdtLocked' : control.lock ?? 'unlocked', commandId: 'doc.command.set-selected-sdt-lock',
        disabled: context.editingDisabled, gridLayout: { row: 2, column: 1, showLabel: true }, options: [
          { label: '不锁定', value: 'unlocked' }, { label: '禁止删除控件', value: 'sdtLocked' },
          { label: '禁止编辑内容', value: 'contentLocked' }, { label: '内容和控件均锁定', value: 'sdtContentLocked' },
        ].map(option => ({ ...option, commandId: 'doc.command.set-selected-sdt-lock', params: { value: option.value } })), valueParams: value => ({ value }) },
      action('doc-controls-properties', '属性', FileCog, 'doc.command.open-selected-sdt-properties', undefined, { order: 2, gridLayout: { row: 1, column: 2, showLabel: true } }),
      action('doc-controls-remove', '删除内容控件', Trash2, 'doc.command.remove-selected-sdt', undefined, {
        disabled: context.editingDisabled || ['sdtLocked', 'sdtContentLocked', 'controlLocked'].includes(control.lock ?? ''),
        order: 3, gridLayout: { row: 2, column: 2, showLabel: true },
      }),
    ]
    const duplicateItems = control.type === DocControlType.RepeatingSectionItem && !['cell', 'table'].includes(control.placement ?? '') ? [
      action('doc-controls-duplicate-item', '复制', Copy, 'doc.command.duplicate-selected-repeating-sdt-item', undefined, {
        disabled: control.canDuplicateItem === false, disabledReason: control.duplicateItemDisabledReason, order: 0,
        gridLayout: { row: 1, column: 1, showLabel: true },
      }),
    ] : []
    const actions: RibbonItem[] = [
      action('doc-controls-select-parent', '选择上层控件', ArrowUp, 'doc.operation.select-parent-sdt', undefined, {
        disabled: !control.canSelectParent, order: -1, gridLayout: { row: 1, column: 2, showLabel: true },
      }),
      // Fixed 1.6.3 docs-sdt-ui xn excludes row duplication from stock actions;
      // retain the project's complete repeating-row command as an extension.
      ...(control.placement === 'row' ? [] : duplicateItems),
      ...(control.type === DocControlType.RepeatingSectionItem && !['cell', 'table'].includes(control.placement ?? '') ? [
        action('doc-controls-delete-item', '删除项目', Trash2, 'doc.command.delete-selected-repeating-sdt-item', undefined, {
          disabled: control.canDeleteItem === false, disabledReason: control.deleteItemDisabledReason, order: 1,
          gridLayout: { row: 2, column: 1, showLabel: true },
        }),
      ] : []),
    ]
    tabs.push({
      id: 'content-control', title: '内容控件', order: 110, contextual: true,
      groups: [
        { id: 'content-control-values', title: '值', order: 0, items: values },
        { id: 'content-control-behavior', title: '行为', order: 1, items: behavior },
        { id: 'content-control-actions', title: '操作', order: 2, items: actions },
        ...(control.placement === 'row' && duplicateItems.length ? [
          { id: 'content-control-extensions', title: '扩展', order: 3, items: duplicateItems },
        ] : []),
      ].map(group => ({ ...group, items: group.items.map(item => ({ ...item,
        disabled: item.disabled || !!item.commandId && control.disabledCommands?.includes(item.commandId),
      })) })),
    })
  }
  const tableTab = context.table && createDocumentTableRibbon(context.table)
  if (tableTab) tabs.push(tableTab)
  const noteTab = context.notes && createDocumentNoteRibbon(context.notes)
  if (noteTab) tabs.push(noteTab)
  if (context.structuredBlock) tabs.push(createDocumentStructureRibbon(context.structuredBlock))
  if (context.shapes) tabs.push(createDocumentShapeRibbon(context.shapes))
  if (context.freehand) tabs.push(createFreehandRibbon('doc', context.freehand, 1.5))
  return translate ? localizeRibbon(tabs, 'doc', translate) : tabs
}

export function documentTableContextMenuItems(translate?: OfficeTranslator): RibbonItem[] {
  const label = (key: string, fallback: string) => translate?.(key, fallback) ?? fallback
  // Docs Table UI 1.6.3 MAIN_AREA structure group uses ordered insert and delete submenus.
  // Keep the project's menu IDs so existing Facade customization still resolves them.
  return [
    { id: 'doc.menu.table-insert', type: 'menu', title: label('doc.context.table-insert', '插入'), order: 1, children: [
      { id: 'doc-context-row-before', type: 'button', title: label('items.doc-table-row-before', '在上方插入行'), commandId: 'doc.command.table-insert-row', params: { position: 'before' }, order: 1 },
      { id: 'doc-context-row-after', type: 'button', title: label('items.doc-table-row-after', '在下方插入行'), commandId: 'doc.command.table-insert-row', params: { position: 'after' }, order: 2 },
      { id: 'doc-context-column-before', type: 'button', title: label('items.doc-table-column-before', '在左侧插入列'), commandId: 'doc.command.table-insert-column', params: { position: 'before' }, order: 3 },
      { id: 'doc-context-column-after', type: 'button', title: label('items.doc-table-column-after', '在右侧插入列'), commandId: 'doc.command.table-insert-column', params: { position: 'after' }, order: 4 },
    ] },
    { id: 'doc.menu.table-delete', type: 'menu', title: label('doc.context.table-delete', '删除'), order: 2, children: [
      { id: 'doc-context-delete-rows', type: 'button', title: label('items.doc-table-delete-rows', '删除行'), commandId: 'doc.command.table-delete-rows', order: 1 },
      { id: 'doc-context-delete-columns', type: 'button', title: label('items.doc-table-delete-columns', '删除列'), commandId: 'doc.command.table-delete-columns', order: 2 },
      { id: 'doc-context-delete-table', type: 'button', title: label('items.doc-table-delete', '删除表格'), commandId: 'doc.command.table-delete', order: 3 },
    ] },
  ]
}

export function documentTocContextMenuItems(tocId: string, states: boolean | DocumentTocContextActionStates, translate?: OfficeTranslator): RibbonItem[] {
  const label = (key: string, fallback: string) => translate?.(key, fallback) ?? fallback
  const update: DocumentTocActionState = typeof states === 'boolean' ? { available: !states } : states.update
  const remove: DocumentTocActionState = typeof states === 'boolean' ? { available: !states } : states.delete
  return [
    { id: 'doc-context-update-table-of-contents', type: 'button', title: label('document.toc.update', 'Update Table of Contents'), commandId: 'doc.operation.open-table-of-contents-dialog', params: { tocId }, disabled: !update.available, disabledReason: update.reason, order: -1 },
    { id: 'doc-context-delete-table-of-contents', type: 'button', title: label('document.toc.delete', 'Remove Table of Contents'), commandId: 'doc.command.delete-table-of-contents', params: { tocId }, disabled: !remove.available, disabledReason: remove.reason, order: -0.5 },
  ]
}

function record(value: unknown): value is Record<string, unknown> { return typeof value === 'object' && value !== null && !Array.isArray(value) }

/** Validate toolbar parameters before they enter the same command path as Canvas input. */
export function documentCommandFromRibbon(id: string, params: unknown): DocumentCommand | undefined {
  if (id === 'doc.command.change-font-size') return record(params) && (params.direction === -1 || params.direction === 1) ? { id, direction: params.direction } : undefined
  if (id === 'doc.command.change-text-case') {
    if (!record(params) || !isDocumentTextCaseMode(params.mode) || params.locale !== undefined && typeof params.locale !== 'string') return undefined
    const request = { mode: params.mode, ...(typeof params.locale === 'string' ? { locale: params.locale } : {}) }
    try { assertDocumentTextCaseRequest(request); return { id, ...request } } catch { return undefined }
  }
  const structure = documentStructureCommandFromMenu(id, params)
  if (structure) return structure
  if (isDocumentTableCommand({ id })) return documentTableCommandFromRibbon(id, params)
  if (id === 'doc.command.insert-character') return typeof params === 'string' && params.length > 0 ? { id: 'doc.command.insert-text', text: params } : undefined
  if (id === 'doc.command.insert-special-character') {
    return record(params) && typeof params.value === 'string' && params.value.length > 0 ? { id: 'doc.command.insert-text', text: params.value } : undefined
  }
  if (id === 'ui.command.clear-formatting' || id === 'doc.command.clear-formatting') return { id: 'doc.command.clear-formatting' }
  if (id === 'doc.command.toggle-paragraph-spacing') {
    const position = params && typeof params === 'object' && 'position' in params ? params.position : undefined
    return position === 'before' || position === 'after' ? { id, position } : undefined
  }
  if (id === 'doc.command.change-paragraph-indent') {
    return record(params) && (params.direction === -1 || params.direction === 1) ? { id, direction: params.direction } : undefined
  }
  if (id === 'doc.command.set-list-nesting-level') {
    return record(params) && isDocumentListNestingLevel(params.level) ? { id, level: params.level } : undefined
  }
  if (id === 'docs-list.command.set-start-number') return documentListStartCommand(params)
  if (id.startsWith('docs-list.command.')) return documentListMarkerCommand(id, params)
  if (id === 'doc.command.restart-list-numbering') {
    if (params === undefined) return { id }
    if (!record(params)) return undefined
    const start = params.start
    return start === undefined ? { id } : typeof start === 'number' && Number.isSafeInteger(start) && start >= 0 && start <= 2147483647 ? { id, start } : undefined
  }
  if (id === 'doc.command.continue-list-numbering') return { id }
  if (id === 'doc.command.change-list-type') {
    const listType = record(params) ? params.listType : params
    return isListPreset(listType) ? { id, listType } : undefined
  }
  if (id === 'doc.command.insert-page-break' || id === 'doc.command.insert-column-break') return { id }
  if (id === 'doc.command.insert-divider' || id === 'doc.command.horizontal-line' || id === 'doc.command.insert-horizontal-line-bellow') {
    if (params === undefined) return { id }
    if (!record(params) || params.afterBlockId !== undefined && (typeof params.afterBlockId !== 'string'
      || !params.afterBlockId.trim() || params.afterBlockId.length > 4096)) return undefined
    return { id, ...(typeof params.afterBlockId === 'string' ? { afterBlockId: params.afterBlockId } : {}) }
  }
  if (id === 'doc.command.delete' && record(params) && (params.direction === -1 || params.direction === 1)) return { id, direction: params.direction }
  if ((id === 'doc.command.insert-table' || id === 'doc.command.create-table') && record(params)) {
    const rows = id === 'doc.command.create-table' ? params.rowCount : params.rows
    const columns = id === 'doc.command.create-table' ? params.colCount : params.cols
    if (typeof rows !== 'number' || typeof columns !== 'number') return undefined
    try {
      assertDocumentTableInsertionSize(rows, columns)
      return id === 'doc.command.create-table' ? { id, rowCount: rows, colCount: columns } : { id, rows, cols: columns }
    } catch (error) {
      if (error instanceof RangeError) return undefined
      throw error
    }
  }
  if (id === 'doc.command.insert-section-break' && record(params)) {
    const type = params.type
    if (type === 'nextPage' || type === 'continuous' || type === 'nextColumn' || type === 'evenPage' || type === 'oddPage') return { id, type }
    return undefined
  }
  if (id === 'doc.command.table-delete-rows' || id === 'doc.command.table-delete-columns' || id === 'doc.command.table-delete') return { id }
  if (!record(params)) return undefined
  if (id === 'doc.command.table-insert-row' || id === 'doc.command.table-insert-column') {
    return params.position === 'before' || params.position === 'after' ? { id, position: params.position } : undefined
  }
  if (id === 'doc.command.insert-text') return typeof params.text === 'string' ? { id, text: params.text } : undefined
  if (id === 'doc.command.delete-table-of-contents') return typeof params.tocId === 'string' && params.tocId.trim()
    ? { id, tocId: params.tocId } : undefined
  if (id === 'doc.command.set-paragraph-named-style') {
    const { namedStyle, tableScope } = params
    return typeof namedStyle === 'string' && Object.hasOwn(DOCUMENT_NAMED_PARAGRAPH_STYLES, namedStyle) && (tableScope === undefined || tableScope === 'top-left')
      ? { id, namedStyle: namedStyle as DocumentNamedParagraphStyle, ...(tableScope ? { tableScope } : {}) }
      : undefined
  }
  if (id === 'doc.command.set-block-type') {
    const { type, tableScope } = params
    if (type !== DocBlockType.Paragraph && type !== DocBlockType.Heading && type !== DocBlockType.Bullet && type !== DocBlockType.Numbered && type !== DocBlockType.Checklist && type !== DocBlockType.Quote) return undefined
    const level = params.level
    if (level !== undefined && (typeof level !== 'number' || !Number.isInteger(level) || level < 0 || level > 6)) return undefined
    if (tableScope !== undefined && (tableScope !== 'top-left' || !['bullet', 'numbered', 'checklist'].includes(type))) return undefined
    return { id, type, level, ...(tableScope ? { tableScope } : {}) }
  }
  if (!record(params.patch)) return undefined
  const patch = params.patch
  if (id === 'doc.command.format-text') {
    const clearFields = params.clearFields
    if (clearFields !== undefined && (!Array.isArray(clearFields) || !clearFields.every(isDocumentColorField))) return undefined
    if (!Object.keys(patch).length && !clearFields?.length) return undefined
    if (!Object.entries(patch).every(([key, value]) => ['bold', 'italic', 'underline', 'strike'].includes(key) ? typeof value === 'boolean' : key === 'verticalAlign' ? value === 'baseline' || value === 'subscript' || value === 'superscript' : key === 'fontSize' ? typeof value === 'number' && Number.isFinite(value) && value > 0 && value <= 400 : ['fontFamily', 'color', 'highlight', 'href'].includes(key) && typeof value === 'string')) return undefined
    return { id, patch, ...(clearFields?.length ? { clearFields: [...new Set(clearFields)] } : {}) }
  }
  if (id === 'doc.command.format-paragraph') {
    if (!Object.keys(patch).length) return undefined
    try {
      validateDocumentParagraphStylePatch(patch)
      return { id, patch }
    } catch { return undefined }
  }
  return undefined
}
