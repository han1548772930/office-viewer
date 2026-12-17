import { PdfFieldValueKind } from './pdf-kinds.ts'
import { isWasmRecord } from '../../platform/wasm/task-protocol.ts'
import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import { rotateContentBounds } from './pdf-content-object-model.ts'
import { normalizePdfFormValue, pdfFormOverrides, samePdfFormValue, validPdfFieldId, type PdfFormValue } from './pdf-form-model.ts'
import { normalizedPdfUri, type PdfNamedNavigation } from './pdf-link-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

type PdfFormActionProblem = 'invalidAction' | 'invalidFields' | 'invalidTarget' | 'actionChain' | 'unsupportedAction' | 'passiveTrigger' | 'readOnly'
export type PdfFormSubmissionDiagnosticCode = PdfFormActionProblem | 'missingAction' | 'unsupportedFormat' | 'unsupportedFlags' | 'missingRequired' | 'unavailableField' | 'invalidValue' | 'fileSelect' | 'missingCoordinates'
export type PdfFormSubmissionFormat = 'urlEncoded' | 'xfdf' | 'fdf' | 'pdf'
export type PdfFormSubmissionSelector = Readonly<{ kind: 'field' | 'name'; value: string }>

export interface NativePdfFormAction {
  readonly id: string
  readonly sourceIndex: number
  readonly rotation: PdfPage['rotation']
  readonly bounds: PdfAnnotationBounds
  readonly label: string
  readonly coordinateName?: string
  readonly actionType: string
  readonly event: string
  readonly navigation?: PdfNamedNavigation
  readonly navigationSourceIndex?: number
  readonly target: string | null
  readonly baseUrl: string | null
  readonly flags: number
  readonly selectors: readonly PdfFormSubmissionSelector[] | null
  readonly resetSteps?: readonly Readonly<{ flags: 0 | 1; selectors: readonly PdfFormSubmissionSelector[] | null }>[]
  readonly diagnostic: PdfFormActionProblem | null
}

export interface NativePdfSubmissionField {
  readonly fieldId: string
  readonly name: string
  readonly mappingName?: string
  readonly label: string
  readonly ancestorIds: readonly string[]
  readonly sourceIndices: readonly number[]
  readonly required: boolean
  readonly noExport: boolean
  readonly fileSelect?: boolean
  /** Only fully hidden, writable native widgets with a validated reset value. */
  readonly hiddenResetValue?: PdfFormValue
  readonly hiddenResetButtonPages?: readonly number[]
  readonly value: PdfFormValue
  readonly buttonExports: readonly Readonly<{ state: string; value: string; fdfName: string | null }>[]
  readonly selectedExportValue: string | null
}

export interface NativePdfFormSubmission {
  readonly fields: readonly NativePdfSubmissionField[]
  readonly actions: readonly NativePdfFormAction[]
}

export interface PdfFormAction {
  /** Final Named action resolved against the current page order. */
  readonly navigation?: PdfNamedNavigation
  readonly navigationPageId?: string
  readonly resetAfterSubmission?: boolean
  readonly requiresCoordinates?: boolean
  readonly id: string
  readonly pageId: string
  readonly bounds: PdfAnnotationBounds
  readonly label: string
  readonly actionType: string
  readonly event: string
  readonly target: string | null
  readonly format: PdfFormSubmissionFormat | 'pdf' | null
  readonly method: 'GET' | 'POST' | null
  readonly diagnostic: PdfFormSubmissionDiagnosticCode | null
}

export interface PdfFormSubmissionField {
  readonly fieldId: string
  readonly name: string
  readonly mappingName?: string
  readonly label: string
  readonly value: PdfFormValue
  readonly values: readonly string[]
  readonly fdfName?: string
}

export interface PdfFormSubmissionRequest {
  readonly coordinates?: Readonly<{ name: string; x: number; y: number }>
  readonly actionId: string
  readonly target: string
  readonly format: PdfFormSubmissionFormat
  readonly method: 'GET' | 'POST'
  readonly fields: readonly PdfFormSubmissionField[]
  /** Present only for PDF submission, produced by the native writer at the captured revision. */
  readonly pdf?: Blob
}

export interface PdfFormSubmissionService {
  /** Explicit host transport capability. Web Fetch cannot carry this payload. */
  readonly supportsPdfGetBody?: boolean
  readonly formats: readonly PdfFormSubmissionFormat[]
  submit(request: Readonly<PdfFormSubmissionRequest>, options?: PdfFormSubmissionOptions): Promise<PdfFormSubmissionResult>
}

export interface PdfFormSubmissionOptions { readonly signal?: AbortSignal; readonly unitId?: string }
export interface PdfFormSubmissionResult { readonly status?: number }
export interface PdfFormSubmissionIssue {
  readonly code: PdfFormSubmissionDiagnosticCode
  readonly message: string
  readonly fields: readonly Readonly<{ fieldId: string; name: string; label: string }>[]
}
export type PdfFormSubmissionPreparation = { readonly ok: true; readonly request: PdfFormSubmissionRequest }
  | { readonly ok: false; readonly issue: PdfFormSubmissionIssue }

const MAX_TEXT = 65_536
const MAX_ACTIONS = 4096
const MAX_FIELDS = 32_000
const MAX_WIDGETS = 16_000
const MAX_SELECTORS = 1024
const MAX_DATA_BYTES = 4 * 1024 * 1024
const encoder = new TextEncoder()
const empty: NativePdfFormSubmission = Object.freeze({ fields: Object.freeze([]), actions: Object.freeze([]) })
const diagnostics: Record<PdfFormSubmissionDiagnosticCode, string> = {
  invalidAction: 'PDF 表单动作数据无效。',
  invalidFields: 'PDF 表单动作的字段筛选无效。',
  invalidTarget: 'PDF 表单需要有效的 HTTP 或 HTTPS 提交地址。',
  actionChain: '此表单动作依赖尚未支持的后续动作。',
  unsupportedAction: '此 PDF 字段动作尚未支持。',
  passiveTrigger: '此 PDF 表单动作绑定到非提交事件。',
  readOnly: '当前 PDF 提交控件处于只读状态。',
  missingAction: '当前页面计划中找不到此 PDF 表单动作。',
  unsupportedFormat: '当前提交服务不支持此 PDF 表单编码。',
  unsupportedFlags: '此 PDF 表单动作要求尚未支持的提交选项。',
  missingRequired: '请填写要求提交的必填字段。',
  unavailableField: '当前权限无法提交指定 PDF 字段。',
  invalidValue: 'PDF 字段含有当前提交编码无法表示的内容。',
  missingCoordinates: '请在页面上点击原生提交按钮以提供位置。',
  fileSelect: '此 PDF 表单需要尚未支持的文件选取字段提交。',
}
export const validPdfFdfName = (name: unknown): name is string => typeof name === 'string' && name.length <= 3072
  && /^(?:#[0-9A-F]{2})+$/u.test(name) && !name.includes('#00')

export function pdfFormSubmissionMessage(code: PdfFormSubmissionDiagnosticCode): string { return diagnostics[code] }

function isText(value: unknown, limit: number): value is string {
  return typeof value === 'string' && value.length <= limit && encoder.encode(value).length <= limit
}

function isSourceIndex(index: unknown, pageCount: number): boolean {
  return typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 && index < pageCount
}

/** Admit the typed Worker DTO before retaining any action or value. */
export function normalizeNativePdfFormSubmission(input: unknown, pageCount: number): NativePdfFormSubmission {
  if (input == null) return empty
  const invalid = () => new TypeError('Invalid native PDF form submission data.')
  if (!isWasmRecord(input) || !Array.isArray(input.actions) || input.actions.length > MAX_ACTIONS
    || !Array.isArray(input.fields) || input.fields.length > MAX_FIELDS) throw invalid()
  let total = 0
  let remainingSteps = MAX_ACTIONS
  const actionIds = new Set<string>()
  const actions = input.actions.map((action): NativePdfFormAction => {
    if (!isWasmRecord(action) || !validPdfFieldId(action.id) || actionIds.has(action.id) || !isSourceIndex(action.sourceIndex, pageCount)
      || ![0, 90, 180, 270].some(rotation => rotation === action.rotation)
      || !Array.isArray(action.bounds) || action.bounds.length !== 4 || !action.bounds.every(value => Number.isFinite(value) && value >= 0 && value <= 1)
      || action.bounds[0] >= action.bounds[2] || action.bounds[1] >= action.bounds[3] || !isText(action.label, 1024)
      || action.coordinateName !== undefined && !isText(action.coordinateName, 1024)
      || !isText(action.actionType, 384) || !isText(action.event, 32) || action.target !== null && !isText(action.target, 4096)
      || action.baseUrl !== null && !isText(action.baseUrl, 4096) || typeof action.flags !== 'number' || !Number.isInteger(action.flags)
      || action.flags < 0 || action.flags > 0xffff_ffff || action.diagnostic !== null && ![
        'invalidAction', 'invalidFields', 'invalidTarget', 'actionChain', 'unsupportedAction', 'passiveTrigger', 'readOnly',
      ].some(value => value === action.diagnostic)) throw invalid()
    actionIds.add(action.id)
    let remainingSelectors = MAX_SELECTORS
    const readSelectors = (values: unknown): readonly PdfFormSubmissionSelector[] | null => {
      if (values === null) return null
      if (!Array.isArray(values) || values.length > remainingSelectors) throw invalid()
      remainingSelectors -= values.length
      return Object.freeze(values.map((selector): PdfFormSubmissionSelector => {
        if (!isWasmRecord(selector) || selector.kind !== 'field' && selector.kind !== 'name' || !validPdfFieldId(selector.value)) throw invalid()
        total += 24 + encoder.encode(selector.value).length
        if (total > MAX_DATA_BYTES) throw invalid()
        return Object.freeze({ kind: selector.kind, value: selector.value })
      }))
    }
    const selectors = readSelectors(action.selectors)
    const entry = action as unknown as NativePdfFormAction
    total += 128 + encoder.encode(entry.id + entry.label + (entry.coordinateName ?? '') + entry.actionType + (entry.target ?? '') + (entry.baseUrl ?? '')).length
    let resetSteps: NativePdfFormAction['resetSteps']
    const hasNavigation = action.navigation !== undefined || action.navigationSourceIndex !== undefined
    if (hasNavigation) {
      if ((action.navigationSourceIndex === undefined ? !['first', 'last', 'previous', 'next'].some(name => name === action.navigation)
        : action.navigation !== undefined || !isSourceIndex(action.navigationSourceIndex, pageCount))
        || action.actionType !== 'ResetForm' && !(action.actionType === 'SubmitForm' && action.target)
        || remainingSteps < 1) throw invalid()
      remainingSteps--
      total += 32
    }
    if (action.resetSteps !== undefined) {
      if (action.actionType !== 'ResetForm' && !(action.actionType === 'SubmitForm' && action.target)
        || !Array.isArray(action.resetSteps) || !action.resetSteps.length
        || action.resetSteps.length > Math.min(hasNavigation ? 63 : 64, remainingSteps)) throw invalid()
      remainingSteps -= action.resetSteps.length
      total += 32 * action.resetSteps.length
      resetSteps = Object.freeze(action.resetSteps.map((step): NonNullable<NativePdfFormAction['resetSteps']>[number] => {
        if (!isWasmRecord(step) || step.flags !== 0 && step.flags !== 1) throw invalid()
        return Object.freeze({ flags: step.flags, selectors: readSelectors(step.selectors) })
      }))
    }
    if (total > MAX_DATA_BYTES) throw invalid()
    return Object.freeze({ ...entry, bounds: Object.freeze([...entry.bounds]) as PdfAnnotationBounds,
      selectors, ...(resetSteps && { resetSteps }) })
  })
  const canReset = actions.some(action => (action.actionType === 'ResetForm' || action.resetSteps?.length) && !action.diagnostic)
  const fieldIds = new Set<string>()
  let widgets = 0
  const fields = input.fields.map((field): NativePdfSubmissionField => {
    if (!isWasmRecord(field) || !validPdfFieldId(field.fieldId) || fieldIds.has(field.fieldId) || !validPdfFieldId(field.name)
      || field.mappingName !== undefined && !validPdfFieldId(field.mappingName)
      || !isText(field.label, 1024) || typeof field.required !== 'boolean' || typeof field.noExport !== 'boolean'
      || field.fileSelect !== undefined && typeof field.fileSelect !== 'boolean'
      || !Array.isArray(field.ancestorIds) || field.ancestorIds.length > 64 || !field.ancestorIds.every(validPdfFieldId)
      || !Array.isArray(field.sourceIndices) || field.sourceIndices.length > pageCount || !field.sourceIndices.every(index => isSourceIndex(index, pageCount))
      || !Array.isArray(field.buttonExports) || field.buttonExports.length > MAX_WIDGETS
      || field.buttonExports.some(entry => !isWasmRecord(entry) || !validPdfFieldId(entry.state) || !isText(entry.value, MAX_TEXT)
        || entry.fdfName !== null && !validPdfFdfName(entry.fdfName))
      || field.selectedExportValue !== null && !isText(field.selectedExportValue, MAX_TEXT)) throw invalid()
    fieldIds.add(field.fieldId)
    widgets += field.buttonExports.length
    const entry = field as unknown as NativePdfSubmissionField
    const value = normalizePdfFormValue(entry.value)
    const hiddenResetValue = entry.hiddenResetValue === undefined ? undefined : normalizePdfFormValue(entry.hiddenResetValue)
    const buttonPages = entry.hiddenResetButtonPages
    if (buttonPages !== undefined) {
      const owners = new Set(entry.sourceIndices)
      if (hiddenResetValue?.kind !== PdfFieldValueKind.BUTTON || hiddenResetValue.name === null || !Array.isArray(buttonPages)
        || !buttonPages.length || buttonPages.length > owners.size || new Set(buttonPages).size !== buttonPages.length
        || buttonPages.some(index => !owners.has(index))) throw invalid()
      total += buttonPages.length * 8
    }
    if (hiddenResetValue) {
      if (!canReset || entry.fileSelect || !entry.sourceIndices.length || hiddenResetValue.kind !== value.kind
        || new Set(entry.sourceIndices).size !== entry.sourceIndices.length) throw invalid()
      total += 32 + encoder.encode(JSON.stringify(hiddenResetValue)).length
    }
    const valueBytes = value.kind === PdfFieldValueKind.TEXT ? encoder.encode(value.text).length
      : value.kind === PdfFieldValueKind.CHOICE ? value.values.reduce((count, text) => count + encoder.encode(text).length, 0) : encoder.encode(value.name ?? '').length
    total += 128 + encoder.encode(entry.name + (entry.mappingName ?? '') + entry.label + (entry.selectedExportValue ?? '')).length
      + valueBytes + entry.sourceIndices.length * 8 + entry.ancestorIds.reduce((count, id) => count + encoder.encode(id).length, 0)
      + entry.buttonExports.reduce((count, item) => count + 24 + encoder.encode(item.state + item.value).length + (item.fdfName?.length ?? 0), 0)
    if (total > MAX_DATA_BYTES || widgets > MAX_WIDGETS) throw invalid()
    return Object.freeze({ ...entry, value, ...(hiddenResetValue && { hiddenResetValue }),
      ...(buttonPages && { hiddenResetButtonPages: Object.freeze([...buttonPages]) }), ancestorIds: Object.freeze([...entry.ancestorIds]), sourceIndices: Object.freeze([...entry.sourceIndices]),
      buttonExports: Object.freeze(entry.buttonExports.map(item => Object.freeze({ ...item }))) })
  })
  return Object.freeze({ actions: Object.freeze(actions), fields: Object.freeze(fields) })
}

export function normalizedPdfFormSubmitTarget(value: string, base?: string | null): string | null {
  const normalized = normalizedPdfUri(value, base)
  if (!normalized) return null
  const url = new URL(normalized)
  if (url.protocol !== 'http:' && url.protocol !== 'https:' || url.username || url.password) return null
  url.hash = ''
  return url.href
}

// ISO 32000-1 §12.7.5.2 Submit-Form action flags, zero-based here.
const EXCLUDE_FIELDS = 1
const INCLUDE_EMPTY = 1 << 1
const HTML_FORMAT = 1 << 2
const GET_METHOD = 1 << 3
const SUBMIT_COORDINATES = 1 << 4
const XFDF_FORMAT = 1 << 5
const PDF_FORMAT = 1 << 8
const KNOWN_FLAGS = EXCLUDE_FIELDS | INCLUDE_EMPTY | HTML_FORMAT | GET_METHOD | SUBMIT_COORDINATES | XFDF_FORMAT | PDF_FORMAT

function presentation(action: NativePdfFormAction, page: PdfPage, supportsPdfGetBody = false): PdfFormAction {
  const { flags } = action
  const submit = action.actionType === 'SubmitForm'
  const format = !submit ? null : flags & PDF_FORMAT ? 'pdf' : flags & XFDF_FORMAT ? 'xfdf' : flags & HTML_FORMAT ? 'urlEncoded' : 'fdf'
  const method = !submit ? null : (format === 'urlEncoded' || format === 'pdf') && flags & GET_METHOD ? 'GET' : 'POST'
  const target = action.target ? normalizedPdfFormSubmitTarget(action.target, action.baseUrl) : null
  // PDF 1.7 Table 8.86 retains GetMethod for SubmitPDF. Fetch cannot carry a
  // GET body; expose that unsupported combination instead of changing it to POST.
  const requiresCoordinates = format === 'urlEncoded' && !!(flags & SUBMIT_COORDINATES)
  const diagnostic = action.diagnostic ?? (action.actionType === 'ResetForm'
    ? (flags & ~EXCLUDE_FIELDS) ? 'unsupportedFlags' : !['activate', 'mouseDown', 'mouseUp'].includes(action.event) ? 'passiveTrigger' : null
    : !submit ? 'unsupportedAction' : !target ? 'invalidTarget'
    : format === 'pdf' ? method === 'GET' && supportsPdfGetBody !== true ? 'unsupportedFlags' : null
    : (flags & ~KNOWN_FLAGS) || requiresCoordinates && action.coordinateName === undefined ? 'unsupportedFlags' : null)
  return Object.freeze({
    ...(requiresCoordinates ? { requiresCoordinates: true } : {}),
    ...(submit && action.resetSteps?.length ? { resetAfterSubmission: true } : {}),
    id: action.id, pageId: page.id, bounds: Object.freeze(rotateContentBounds(action.bounds, action.rotation, page.rotation)),
    label: action.label || (action.actionType === 'ResetForm' ? '恢复默认值' : '提交表单'), actionType: action.actionType, event: action.event, target, format, method, diagnostic,
  })
}

export function displayedPdfFormActions(submission: NativePdfFormSubmission | undefined, pages: readonly PdfPage[], supportsPdfGetBody = false,
  formats?: readonly PdfFormSubmissionFormat[]): readonly PdfFormAction[] {
  if (!submission?.actions.length) return []
  const retained = new Map(pages.map((page, index) => [page.sourceIndex, index]))
  return submission.actions.flatMap(action => {
    const index = retained.get(action.sourceIndex)
    if (index === undefined) return []
    const base = presentation(action, pages[index]!, supportsPdfGetBody)
    const name = action.navigation
    const last = pages.length - 1
    const destination = action.navigationSourceIndex !== undefined ? retained.get(action.navigationSourceIndex)
      : name === 'first' ? 0 : name === 'last' ? last : name === 'next' ? Math.min(index + 1, last)
        : name === 'previous' ? Math.max(index - 1, 0) : undefined
    const result = destination !== undefined && !base.diagnostic
      ? Object.freeze({ ...base, ...(name ? { navigation: name } : {}), navigationPageId: pages[destination]!.id }) : base
    if (result.format && formats && !formats.includes(result.format) && !result.diagnostic) {
      return [Object.freeze({ ...result, diagnostic: 'unsupportedFormat' as const })]
    }
    return [result]
  })
}

function selectedFields(action: NativePdfFormAction, fields: readonly NativePdfSubmissionField[], live: ReadonlySet<number | null>): readonly NativePdfSubmissionField[] {
  const names = new Set<string>(), ids = new Set<string>()
  for (const selector of action.selectors ?? []) (selector.kind === 'name' ? names : ids).add(selector.value)
  function matches(field: NativePdfSubmissionField): boolean {
    if (ids.has(field.fieldId) || field.ancestorIds.some(id => ids.has(id))) return true
    if (!names.size) return false
    for (let name = field.name; name;) {
      if (names.has(name)) return true
      const parent = name.lastIndexOf('.')
      name = parent < 0 ? '' : name.slice(0, parent)
    }
    return false
  }
  return fields.filter(field => (action.actionType === 'ResetForm' || !field.noExport) && (!field.sourceIndices.length || field.sourceIndices.some(index => live.has(index)))
    && (action.selectors === null || matches(field) !== Boolean(action.flags & EXCLUDE_FIELDS)))
}

/** Native ResetForm selectors use qualified /T names and field references.
 * NoExport only affects transmission. Reset is local and never calls a service. */
export function nativePdfResetTargets(submission: NativePdfFormSubmission | undefined, pages: readonly PdfPage[], actionId: string, afterSubmit = false): readonly string[] | null {
  const action = submission?.actions.find(entry => entry.id === actionId && (afterSubmit
    ? entry.actionType === 'SubmitForm' && entry.resetSteps?.length : entry.actionType === 'ResetForm'))
  const page = action && pages.find(candidate => candidate.sourceIndex === action.sourceIndex)
  if (!submission || !page || !action || presentation(action, page, afterSubmit).diagnostic) return null
  const live = new Set(pages.map(candidate => candidate.sourceIndex))
  // Every step restores the same native default. Resolve selectors independently
  // so an exclusion in one step cannot cancel an earlier inclusion.
  const targets = new Set<string>(afterSubmit ? [] : selectedFields(action, submission.fields, live).map(field => field.fieldId))
  for (const step of action.resetSteps ?? []) {
    for (const field of selectedFields({ ...action, actionType: 'ResetForm', ...step }, submission.fields, live)) targets.add(field.fieldId)
  }
  return [...targets]
}

/** Hidden fields have no canvas widget. Preserve ownership without creating an input. */
export function hiddenPdfResetFields(submission: NativePdfFormSubmission | undefined, pages: readonly PdfPage[]) {
  const live = new Set(pages.map(page => page.sourceIndex))
  const result = new Map<string, NativePdfSubmissionField & { readonly hiddenResetValue: PdfFormValue }>()
  for (const field of submission?.fields ?? []) {
    if (field.hiddenResetValue && (field.hiddenResetButtonPages ?? field.sourceIndices).some(index => live.has(index))) {
      result.set(field.fieldId, { ...field, hiddenResetValue: field.hiddenResetValue })
    }
  }
  return result
}

function exportValue(field: NativePdfSubmissionField, value: PdfFormValue): { values: readonly string[]; fdfName?: string } {
  if (value.kind === PdfFieldValueKind.TEXT) return { values: value.text === '' ? [] : [value.text] }
  if (value.kind === PdfFieldValueKind.CHOICE) return { values: value.values }
  if (value.name === null) return { values: [] }
  const selected = samePdfFormValue(field.value, value) ? field.selectedExportValue : null
  const exportOption = (selected === null ? undefined : field.buttonExports.find(item => item.state === value.name && item.value === selected))
    ?? field.buttonExports.find(item => item.state === value.name)
  return { values: [selected ?? exportOption?.value ?? value.name], ...(exportOption?.fdfName ? { fdfName: exportOption.fdfName } : {}) }
}

function failure(code: PdfFormSubmissionDiagnosticCode, fields: readonly Pick<PdfFormSubmissionField, 'fieldId' | 'name' | 'label'>[] = []): PdfFormSubmissionPreparation {
  return { ok: false, issue: { code, message: pdfFormSubmissionMessage(code), fields: fields.map(({ fieldId, name, label }) => ({ fieldId, name, label })) } }
}

export interface PdfFormSubmissionPreparationOptions {
  readonly supportsPdfGetBody?: boolean
  /** CSS pixel offsets from the displayed Widget's upper-left corner. */
  readonly widgetPoint?: readonly [number, number]
  readonly formats?: readonly PdfFormSubmissionFormat[]
  readonly allowField?: (id: string) => boolean
}

const xmlChars = /^[\u0009\u000a\u000d\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]*$/u

export function preparePdfFormSubmission(
  submission: NativePdfFormSubmission | undefined, pages: readonly PdfPage[], actionId: string, options: PdfFormSubmissionPreparationOptions = {},
): PdfFormSubmissionPreparation {
  const action = submission?.actions.find(action => action.id === actionId)
  const page = action && pages.find(page => page.sourceIndex === action.sourceIndex)
  if (!submission || !action || !page) return failure('missingAction')
  if (action.actionType !== 'SubmitForm') return failure('unsupportedAction')
  const { target, format, method, diagnostic, requiresCoordinates } = presentation(action, page, options.supportsPdfGetBody)
  if (diagnostic) return failure(diagnostic)
  if (!target || !format || !method || options.formats && !options.formats.includes(format)) return failure('unsupportedFormat')
  const point = options.widgetPoint
  if (requiresCoordinates && (!Array.isArray(point) || point.length !== 2 || !Array.from(point).every(value =>
    typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 && value <= 0x7fffffff))) return failure('missingCoordinates')
  const coordinates = requiresCoordinates && point && action.coordinateName !== undefined
    ? Object.freeze({ name: action.coordinateName, x: point[0], y: point[1] }) : undefined
  const live = new Set(pages.map(page => page.sourceIndex))
  // SubmitPDF sends the entire document. Field selectors and NoExport cannot
  // remove fields from those bytes, so permission checks cover every live field.
  const fields = format === 'pdf' ? submission.fields.filter(field => !field.sourceIndices.length || field.sourceIndices.some(index => live.has(index)))
    : selectedFields(action, submission.fields, live)
  if (options.allowField) {
    const denied = fields.filter(field => !options.allowField!(field.fieldId))
    if (denied.length) return failure('unavailableField', denied)
  }
  const overrides = pdfFormOverrides(pages)
  const entries: PdfFormSubmissionField[] = [], missing: NativePdfSubmissionField[] = [], malformed: NativePdfSubmissionField[] = []
  const fileFields: NativePdfSubmissionField[] = []
  for (const field of fields) {
    const value = overrides.get(field.fieldId)?.value ?? field.value
    const { values, fdfName } = exportValue(field, value)
    if (field.required && !field.noExport && !values.length) missing.push(field)
    if (format !== 'pdf' && !values.length && !(action.flags & INCLUDE_EMPTY)) continue
    if (format !== 'pdf' && field.fileSelect) fileFields.push(field)
    // Selection, diagnostics and permission checks use the original qualified name or ID.
    const exportName = field.mappingName ?? field.name
    if ((format === 'fdf' || format === 'xfdf') && !exportName.split('.').every(Boolean)
      || format === 'xfdf' && (!xmlChars.test(exportName) || !values.every(value => xmlChars.test(value)))) malformed.push(field)
    entries.push(Object.freeze({ fieldId: field.fieldId, name: field.name, label: field.label, value,
      ...(field.mappingName === undefined ? {} : { mappingName: field.mappingName }),
      values: Object.freeze([...values]), ...(fdfName ? { fdfName } : {}) }))
  }
  if (missing.length) return failure('missingRequired', missing)
  if (fileFields.length) return failure('fileSelect', fileFields)
  if (malformed.length) return failure('invalidValue', malformed)
  return { ok: true, request: Object.freeze({ actionId, target, format, method, fields: Object.freeze(entries), ...(coordinates && { coordinates }) }) }
}
