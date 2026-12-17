import { PdfFieldKind, PdfFieldValueKind, isPdfFormKind, pdfValueKindByField, type PdfFormKind } from './pdf-kinds.ts'
import type { PdfAnnotationBounds, PdfPoint } from './pdf-annotation-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export type { PdfFormKind } from './pdf-kinds.ts'
export type PdfFormValue =
  | { readonly kind: typeof PdfFieldValueKind.TEXT; readonly text: string }
  | { readonly kind: typeof PdfFieldValueKind.BUTTON; readonly name: string | null }
  | { readonly kind: typeof PdfFieldValueKind.CHOICE; readonly values: readonly string[] }

export interface PdfFormField {
  readonly id: string
  readonly fieldId: string
  readonly designId: string | null
  readonly pageId: string
  readonly structureOrder?: number
  /** Native spatial traversal expressed in the displayed page orientation. */
  readonly tabOrder?: 'row' | 'row-right-to-left' | 'column' | 'column-right-to-left'
  readonly rotation: PdfPage['rotation']
  /** Native counterclockwise /MK/R, not the screen rotation of the page. */
  readonly widgetRotation?: PdfPage['rotation']
  /** Native /Q: left, center or right; defaults to left. */
  readonly quadding?: 0 | 1 | 2
  readonly bounds: PdfAnnotationBounds
  readonly kind: PdfFormKind
  readonly name: string
  /** Native /TM, independent of the qualified field name and display label. */
  readonly mappingName?: string
  readonly label: string
  readonly value: PdfFormValue
  readonly defaultValue: PdfFormValue | null
  readonly readOnly: boolean
  readonly required: boolean
  readonly noExport?: boolean
  /** Native RadiosInUnison. Repeated on-states within this field share selection. */
  readonly radiosInUnison?: boolean
  /** Native DoNotSpellCheck for text or editable combo boxes. */
  readonly doNotSpellCheck?: boolean
  readonly doNotScroll?: boolean
  readonly multiline: boolean
  readonly password: boolean
  readonly commitOnSelection?: boolean
  /** Original Sort flag. Imported options stay in stored order. */
  readonly sortOptions?: boolean
  /** Zero-based first visible list option. */
  readonly topIndex?: number
  readonly comb?: boolean
  readonly maxLength: number | null
  readonly editable: boolean
  readonly multiSelect: boolean
  readonly options: readonly { readonly value: string; readonly label: string }[]
  readonly onValue: string | null
  readonly exportValue?: string | null
  readonly noToggleToOff: boolean
}

export interface NativePdfFormField extends Omit<PdfFormField, 'pageId'> {
  readonly sourceIndex: number
  readonly ordinal: number
}

export interface PdfFormValueSpec {
  readonly fieldId: string
  readonly value: PdfFormValue
  readonly reset?: boolean
}

export interface PdfFormDesignWidget {
  /** Native /MK/R in counterclockwise degrees. Omit to preserve the placement basis. */
  readonly widgetRotation?: PdfPage['rotation']
  readonly pageId: string
  readonly bounds: PdfAnnotationBounds
  readonly onValue?: string
  /** The native /Opt text submitted for this state. Defaults to onValue. */
  readonly exportValue?: string
}

export interface PdfFormDesignField {
  /** Native /Q for variable text. Omit to inherit the AcroForm alignment. */
  readonly quadding?: 0 | 1 | 2
  readonly id: string
  readonly name: string
  /** Native /TM, independent of the qualified field name and display label. */
  readonly mappingName?: string
  readonly label?: string
  readonly kind: PdfFormKind
  readonly required?: boolean
  readonly noExport?: boolean
  /** Native RadiosInUnison. Repeated on-states within this field share selection. */
  readonly radiosInUnison?: boolean
  /** Native DoNotSpellCheck for text or editable combo boxes. */
  readonly doNotSpellCheck?: boolean
  readonly doNotScroll?: boolean
  readonly readOnly?: boolean
  readonly password?: boolean
  readonly commitOnSelection?: boolean
  /** Set the PDF Sort flag and order new choices by display label, keeping export values paired. */
  readonly sortOptions?: boolean
  /** Zero-based first visible list option. */
  readonly topIndex?: number
  readonly multiline?: boolean
  readonly comb?: boolean
  readonly maxLength?: number
  readonly editable?: boolean
  readonly multiSelect?: boolean
  readonly noToggleToOff?: boolean
  readonly defaultValue?: PdfFormValue
  readonly options?: readonly { readonly value: string; readonly label: string }[]
  readonly widgets: readonly PdfFormDesignWidget[]
}

export interface PdfFormDesignChange {
  readonly fields?: readonly PdfFormDesignField[]
  readonly removeFieldIds?: readonly string[]
}

export interface NativePdfFormDesign extends Omit<PdfFormDesignChange, 'fields'> {
  readonly fields: readonly (Omit<PdfFormDesignField, 'widgets' | 'label'> & { label: string; widgets: readonly {
    pageIndex: number; bounds: PdfAnnotationBounds; basisRotation: PdfPage['rotation']; widgetRotation?: PdfPage['rotation']; onValue?: string; exportValue?: string
  }[] })[]
}

const encoder = new TextEncoder()
const MAX_VALUE_BYTES = 65_536
export const MAX_PDF_FORM_EDITS = 1024

function validText(value: unknown, maxBytes: number): value is string {
  return typeof value === 'string' && value.length <= maxBytes && !/[\uD800-\uDFFF]/u.test(value) && encoder.encode(value).length <= maxBytes
}

export function validPdfFieldId(value: unknown): value is string {
  return validText(value, 1024) && value.length > 0
}

const hasControl = (value: string) => /[\u0000-\u001f\u007f-\u009f]/u.test(value)
function designName(value: unknown, limit: number): value is string {
  return validText(value, limit) && value.trim().length > 0 && !hasControl(value)
}

export function nativePdfFormDesign(change: PdfFormDesignChange, pages: readonly PdfPage[]): NativePdfFormDesign {
  if (!change || typeof change !== 'object' || Array.isArray(change)) throw new TypeError('Invalid PDF form design.')
  const fields = change.fields ?? [], remove = change.removeFieldIds ?? []
  if (!Array.isArray(fields) || !Array.isArray(remove) || fields.length + remove.length > 1024
    || !Array.from(remove).every(id => designName(id, 256)) || new Set(remove).size !== remove.length) {
    throw new TypeError('Invalid PDF form design fields.')
  }
  const pageMap = new Map(pages.map((page, index) => [page.id, { index, rotation: page.rotation }]))
  const ids = new Set<string>(), names = new Set<string>()
  let widgets = 0, bytes = 0
  function charge(text: string): void {
    bytes += encoder.encode(text).length
    if (bytes > 2 * 1024 * 1024) throw new RangeError('PDF form field text budget exceeded.')
  }
  const result = Array.from(fields as readonly PdfFormDesignField[], field => {
    if (!field || !designName(field.id, 256) || ids.has(field.id) || !designName(field.name, 1024)
      || field.name.includes('.') || names.has(field.name)
      || !isPdfFormKind(field.kind)
      || !Array.isArray(field.widgets) || !field.widgets.length || field.widgets.length > 1024) throw new TypeError('Invalid PDF form field design.')
    ids.add(field.id); names.add(field.name)
    widgets += field.widgets.length
    const label = field.label ?? field.name
    const options = field.options ?? []
    if (!validText(label, 1024) || hasControl(label) || !Array.isArray(options) || options.length > 1024 || widgets > 4096) {
      throw new TypeError('Invalid PDF form field options.')
    }
    charge(field.id); charge(field.name); charge(label)
    if (field.mappingName !== undefined) {
      if (!designName(field.mappingName, 1024)) throw new TypeError('Invalid PDF form mapping name.')
      charge(field.mappingName)
    }
    const choiceValues = new Set<string>(), onValues = new Map<string, string>()
    const choices = Array.from(options, option => {
      if (!option || !validText(option.value, MAX_VALUE_BYTES) || hasControl(option.value)
        || !validText(option.label, MAX_VALUE_BYTES) || hasControl(option.label) || choiceValues.has(option.value)) {
        throw new TypeError('Invalid PDF form field choice.')
      }
      choiceValues.add(option.value)
      charge(option.value); charge(option.label)
      return { value: option.value, label: option.label }
    })
    const defaultValue = field.defaultValue === undefined ? undefined : normalizePdfFormValue(field.defaultValue)
    if (defaultValue?.kind === PdfFieldValueKind.TEXT) charge(defaultValue.text)
    else if (defaultValue?.kind === PdfFieldValueKind.BUTTON && defaultValue.name !== null) charge(defaultValue.name)
    else if (defaultValue?.kind === PdfFieldValueKind.CHOICE) defaultValue.values.forEach(charge)
    const placements = Array.from(field.widgets as readonly PdfFormDesignWidget[], widget => {
      const page = pageMap.get(widget?.pageId)
      const bounds = widget?.bounds
      if (!page || !Array.isArray(bounds) || bounds.length !== 4
        || widget.widgetRotation !== undefined && ![0, 90, 180, 270].includes(widget.widgetRotation)
        || !Array.from(bounds).every(value => Number.isFinite(value) && value >= 0 && value <= 1)
        || bounds[0] >= bounds[2] || bounds[1] >= bounds[3] || widget.onValue !== undefined && !validPdfFieldId(widget.onValue)) {
        throw new TypeError('Invalid PDF form field widget placement.')
      }
      if (pdfValueKindByField[field.kind] === PdfFieldValueKind.BUTTON) {
        const state = widget.onValue ?? (field.kind === PdfFieldKind.CHECKBOX ? 'Yes' : undefined)
        if (!designName(state, 1024) || state === 'Off' || (field.kind === PdfFieldKind.RADIO ? !field.radiosInUnison && onValues.has(state) : onValues.size > 0 && !onValues.has(state))) {
          throw new TypeError('Invalid authored PDF button export state.')
        }
        if (widget.exportValue !== undefined) {
          if (!designName(widget.exportValue, MAX_VALUE_BYTES)) throw new TypeError('Invalid PDF button export value.')
          charge(widget.exportValue)
        }
        const exported = widget.exportValue ?? state
        if (onValues.has(state) && onValues.get(state) !== exported) throw new TypeError('Conflicting PDF button export values.')
        onValues.set(state, exported); charge(state)
      } else if (widget.onValue !== undefined || widget.exportValue !== undefined) throw new TypeError('Only PDF buttons have export states.')
      return { pageIndex: page.index, bounds: [bounds[0], bounds[1], bounds[2], bounds[3]] as const, basisRotation: page.rotation,
        ...(widget.widgetRotation === undefined ? {} : { widgetRotation: widget.widgetRotation }),
        ...(widget.onValue === undefined ? {} : { onValue: widget.onValue }),
        ...(widget.exportValue === undefined ? {} : { exportValue: widget.exportValue }) }
    })
    const { id, name, kind, required = false, noExport = false, readOnly = false, multiline = false, comb, maxLength,
      editable = false, multiSelect = false, noToggleToOff = false, radiosInUnison = false, doNotSpellCheck = false } = field
    const valueKind = pdfValueKindByField[kind]
    const { password = false, commitOnSelection = false, doNotScroll = false, sortOptions = false } = field
    if (![password, commitOnSelection, required, noExport, readOnly, multiline, editable, multiSelect, noToggleToOff, radiosInUnison, doNotSpellCheck].every(value => typeof value === 'boolean')
      || typeof sortOptions !== 'boolean' || typeof doNotScroll !== 'boolean' || comb !== undefined && typeof comb !== 'boolean') {
      throw new TypeError('Invalid PDF form field flags.')
    }
    if (maxLength !== undefined && (kind !== PdfFieldKind.TEXT || !Number.isSafeInteger(maxLength) || maxLength < 1 || maxLength > MAX_VALUE_BYTES)) {
      throw new TypeError('Invalid PDF text field character limit.')
    }
    if (field.quadding !== undefined && (valueKind === PdfFieldValueKind.BUTTON || ![0, 1, 2].includes(field.quadding))) {
      throw new TypeError('Invalid PDF form field text alignment.')
    }
    if (multiline && kind !== PdfFieldKind.TEXT || editable && kind !== PdfFieldKind.DROPDOWN || multiSelect && kind !== PdfFieldKind.LIST
      || field.topIndex !== undefined && (kind !== PdfFieldKind.LIST || !Number.isSafeInteger(field.topIndex) || field.topIndex < 0 || field.topIndex >= choices.length)
      || password && (kind !== PdfFieldKind.TEXT || multiline || comb || defaultValue !== undefined)
      || (commitOnSelection || sortOptions) && valueKind !== PdfFieldValueKind.CHOICE
      || (noToggleToOff || radiosInUnison) && kind !== PdfFieldKind.RADIO
      || doNotScroll && kind !== PdfFieldKind.TEXT
      || doNotSpellCheck && kind !== PdfFieldKind.TEXT && !(kind === PdfFieldKind.DROPDOWN && editable)
      || choices.length && valueKind !== PdfFieldValueKind.CHOICE) {
      throw new TypeError('Invalid properties for this PDF field type.')
    }
    if (valueKind === PdfFieldValueKind.BUTTON && defaultValue && (defaultValue.kind !== PdfFieldValueKind.BUTTON
      || defaultValue.name !== null && !onValues.has(defaultValue.name))) throw new TypeError('Invalid PDF button default.')
    if (valueKind === PdfFieldValueKind.CHOICE && defaultValue && (defaultValue.kind !== PdfFieldValueKind.CHOICE
      || !multiSelect && defaultValue.values.length > 1 || defaultValue.values.some(value => hasControl(value)
        || !editable && !choiceValues.has(value)))) throw new TypeError('Invalid PDF choice default.')
    if (kind === PdfFieldKind.TEXT && defaultValue) {
      if (defaultValue.kind !== PdfFieldValueKind.TEXT) throw new TypeError('Invalid PDF text field default.')
      validateTextInput(defaultValue.text, multiline, maxLength ?? null)
    }
    if (comb && (kind !== PdfFieldKind.TEXT || multiline || maxLength === undefined)) {
      throw new TypeError('PDF comb fields require single-line text and a character limit.')
    }
    return { id, name, label, ...(field.mappingName === undefined ? {} : { mappingName: field.mappingName }), kind, required, readOnly, multiline, editable, multiSelect, noToggleToOff, options: choices,
      ...(field.quadding === undefined ? {} : { quadding: field.quadding }),
      widgets: placements, ...(radiosInUnison && { radiosInUnison }), ...(doNotSpellCheck && { doNotSpellCheck }),
      ...(password && { password }), ...(commitOnSelection && { commitOnSelection }),
      ...(sortOptions && { sortOptions }),
      ...(field.topIndex !== undefined && { topIndex: field.topIndex }),
      ...(doNotScroll && { doNotScroll }),
      ...(comb ? { comb } : {}), ...(noExport ? { noExport } : {}), ...(maxLength === undefined ? {} : { maxLength }),
      ...(defaultValue === undefined ? {} : { defaultValue }) }
  })
  return { fields: result, removeFieldIds: [...remove] }
}

export function normalizePdfFormValue(value: PdfFormValue): PdfFormValue {
  if (!value || typeof value !== 'object') throw new TypeError('Invalid PDF field value.')
  if (value.kind === PdfFieldValueKind.TEXT && validText(value.text, MAX_VALUE_BYTES)) {
    return Object.freeze({ kind: PdfFieldValueKind.TEXT, text: value.text })
  }
  if (value.kind === PdfFieldValueKind.BUTTON && (value.name === null || validText(value.name, 1024) && value.name.length > 0)) {
    return Object.freeze({ kind: PdfFieldValueKind.BUTTON, name: value.name })
  }
  if (value.kind === PdfFieldValueKind.CHOICE && Array.isArray(value.values) && value.values.length <= 1024
    && value.values.every(text => validText(text, MAX_VALUE_BYTES)) && new Set(value.values).size === value.values.length
    && value.values.reduce((bytes, text) => bytes + encoder.encode(text).length, 0) <= MAX_VALUE_BYTES) {
    return Object.freeze({ kind: PdfFieldValueKind.CHOICE, values: Object.freeze([...value.values]) })
  }
  throw new TypeError('Invalid PDF field value.')
}

export function samePdfFormValue(first: PdfFormValue, second: PdfFormValue): boolean {
  return first.kind === PdfFieldValueKind.TEXT ? second.kind === PdfFieldValueKind.TEXT && first.text === second.text
    : first.kind === PdfFieldValueKind.BUTTON ? second.kind === PdfFieldValueKind.BUTTON && first.name === second.name
      : second.kind === PdfFieldValueKind.CHOICE && first.values.length === second.values.length
        && first.values.every((value, index) => value === second.values[index])
}

export function emptyPdfFormValue(kind: PdfFormKind): PdfFormValue {
  const valueKind = pdfValueKindByField[kind]
  switch (valueKind) {
    case PdfFieldValueKind.TEXT: return { kind: valueKind, text: '' }
    case PdfFieldValueKind.BUTTON: return { kind: valueKind, name: null }
    default: return { kind: PdfFieldValueKind.CHOICE, values: [] }
  }
}

/** PDF /MaxLen counts characters, independently of the UTF-8 transport budget. */
function validateTextInput(text: string, multiline: boolean, max: number | null): void {
  if (!multiline && /[\r\n]/.test(text)) throw new TypeError('单行 PDF 字段不能包含换行。')
  if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F-\u009F]/u.test(text)) throw new TypeError('PDF 字段包含不支持的控制字符。')
  if (max !== null && text.length > max) {
    let count = 0
    for (const _ of text) if (++count > max) throw new RangeError(`此 PDF 字段最多允许 ${max} 个字符。`)
  }
}

/** Validate against the native field and every visible widget belonging to it. */
export function pdfFieldResetValue(field: Omit<PdfFormField, 'pageId'>, mode: 'default' | 'empty'): PdfFormValue {
  const useDefault = mode === 'default' || field.noToggleToOff && field.defaultValue?.kind === PdfFieldValueKind.BUTTON && field.defaultValue.name !== null
  return useDefault && field.defaultValue ? field.defaultValue : emptyPdfFormValue(field.kind)
}

export function validatePdfFieldValue(fields: readonly Omit<PdfFormField, 'pageId'>[], value: PdfFormValue, reset = false, currentValue?: PdfFormValue): PdfFormValue {
  const field = fields[0]
  if (!field || !fields.some(widget => !widget.readOnly)) throw new Error('PDF form field is read-only or missing.')
  const normalized = normalizePdfFormValue(value)
  if (field.kind === PdfFieldKind.TEXT) {
    if (normalized.kind !== PdfFieldValueKind.TEXT) throw new TypeError('Invalid PDF text field value.')
    validateTextInput(normalized.text, field.multiline, field.maxLength)
  } else if (pdfValueKindByField[field.kind] === PdfFieldValueKind.BUTTON) {
    if (normalized.kind !== PdfFieldValueKind.BUTTON || normalized.name !== null
      && !fields.some(widget => widget.onValue === normalized.name)) throw new TypeError('Invalid PDF button state.')
    const previous = currentValue ?? field.value
    if (field.kind === PdfFieldKind.RADIO && field.noToggleToOff && normalized.name === null && previous.kind === PdfFieldValueKind.BUTTON && previous.name !== null
      && (!reset || (field.defaultValue?.kind === PdfFieldValueKind.BUTTON && field.defaultValue.name !== null))) {
      throw new TypeError('This PDF radio group requires a selection.')
    }
  } else {
    if (normalized.kind !== PdfFieldValueKind.CHOICE || normalized.values.some(hasControl) || !field.multiSelect && normalized.values.length > 1
      || !field.editable && normalized.values.some(value => !field.options.some(option => option.value === value))) {
      throw new TypeError('Invalid PDF choice field value.')
    }
  }
  return normalized
}

export function nativeFormFieldsById(fields: readonly NativePdfFormField[], retained?: ReadonlySet<number | null>): ReadonlyMap<string, readonly NativePdfFormField[]> {
  const byId = new Map<string, NativePdfFormField[]>()
  for (const field of fields) {
    if (retained && !retained.has(field.sourceIndex)) continue
    const list = byId.get(field.fieldId) ?? []
    list.push(field)
    byId.set(field.fieldId, list)
  }
  return byId
}

export function pdfFormOverrides(pages: readonly PdfPage[]): ReadonlyMap<string, PdfFormValueSpec> {
  const entries = new Map<string, PdfFormValueSpec>()
  let bytes = 0
  for (const page of pages) {
    for (const entry of page.formValues ?? []) {
      const { fieldId, value } = entry
      const previous = entries.get(fieldId)
      if (previous) {
        if (!samePdfFormValue(previous.value, value) || !!previous.reset !== !!entry.reset) throw new TypeError('Conflicting PDF form field values.')
        continue
      }
      entries.set(fieldId, entry)
      bytes += encoder.encode(fieldId).length + encoder.encode(JSON.stringify(value)).length
      if (entries.size > MAX_PDF_FORM_EDITS || bytes > 2 * 1024 * 1024) throw new RangeError('PDF form edit budget exceeded.')
    }
  }
  return entries
}

export function displayedPdfFormField(field: NativePdfFormField, page: PdfPage, value?: PdfFormValue): PdfFormField {
  const delta = (page.rotation - field.rotation + 360) % 360
  const transform = ([x, y]: PdfPoint): PdfPoint => delta === 90 ? [1 - y, x] : delta === 180 ? [1 - x, 1 - y] : delta === 270 ? [y, 1 - x] : [x, y]
  const [left, top, right, bottom] = field.bounds
  const first = transform([left, top]), last = transform([right, bottom])
  const { sourceIndex: _source, ordinal: _ordinal, ...remaining } = field
  return {
    ...remaining, pageId: page.id, rotation: page.rotation, value: value ?? field.value,
    bounds: [Math.min(first[0], last[0]), Math.min(first[1], last[1]), Math.max(first[0], last[0]), Math.max(first[1], last[1])],
  }
}

/** Preserve edits on each page that owns a widget of the same native field. */
export function applyPdfFormOverrides(
  pages: readonly PdfPage[],
  fields: readonly NativePdfFormField[],
  changes: ReadonlyMap<string, PdfFormValueSpec>,
  hidden: ReadonlyMap<string, { readonly value: PdfFormValue; readonly sourceIndices: readonly number[]; readonly hiddenResetValue: PdfFormValue }> = new Map(),
): readonly PdfPage[] {
  const overrides = new Map(pdfFormOverrides(pages))
  const original = nativeFormFieldsById(fields)
  for (const [id, entry] of changes) {
    const widgets = original.get(id)
    const target = hidden.get(id)
    const source = widgets?.[0]?.value ?? target?.value
    if (!source || target && (widgets || !entry.reset || !samePdfFormValue(target.hiddenResetValue, entry.value))) {
      throw new RangeError('Invalid PDF form field change.')
    }
    if (samePdfFormValue(source, entry.value)) overrides.delete(id)
    else overrides.set(id, entry)
  }
  const fieldsByPage = new Map<number, Set<string>>()
  for (const field of fields) {
    const ids = fieldsByPage.get(field.sourceIndex) ?? new Set<string>()
    ids.add(field.fieldId)
    fieldsByPage.set(field.sourceIndex, ids)
  }
  for (const [id, field] of hidden) {
    if (!overrides.has(id)) continue
    for (const index of field.sourceIndices) {
      const ids = fieldsByPage.get(index) ?? new Set<string>()
      ids.add(id)
      fieldsByPage.set(index, ids)
    }
  }
  const next = pages.map(page => {
    if (page.sourceIndex === null) return page
    const ids = fieldsByPage.get(page.sourceIndex) ?? new Set<string>()
    const values: PdfFormValueSpec[] = []
    for (const id of ids) {
      const value = overrides.get(id)
      if (value) values.push(value)
    }
    const previous = page.formValues ?? []
    if (values.length === previous.length && values.every((entry, index) =>
      entry.fieldId === previous[index]!.fieldId && !!entry.reset === !!previous[index]!.reset
      && samePdfFormValue(entry.value, previous[index]!.value))) return page
    return { ...page, formValues: Object.freeze(values) }
  })
  pdfFormOverrides(next)
  return next
}

function spatialTabOrder(fields: readonly PdfFormField[], order: NonNullable<PdfFormField['tabOrder']>): PdfFormField[] {
  const rows = order === 'row' || order === 'row-right-to-left'
  const rightToLeft = order === 'row-right-to-left' || order === 'column-right-to-left'
  const positions = fields.map((field, index) => {
    const [left, top, right, bottom] = field.bounds
    const startX = rightToLeft ? -right : left
    const endX = rightToLeft ? -left : right
    return { field, index, start: rows ? top : startX, end: rows ? bottom : endX, within: rows ? startX : top }
  }).sort((a, b) => a.start - b.start || a.index - b.index)

  const result: PdfFormField[] = []
  for (let first = 0; first < positions.length;) {
    let last = first + 1
    let sharedEnd = positions[first]!.end
    // Members share a positive interval on the axis perpendicular to traversal.
    // A chain of overlaps cannot merge two rows or columns without a shared band.
    while (last < positions.length && positions[last]!.start < sharedEnd) {
      sharedEnd = Math.min(sharedEnd, positions[last]!.end)
      last++
    }
    const band = positions.slice(first, last).sort((a, b) => a.within - b.within || a.index - b.index)
    for (const item of band) result.push(item.field)
    first = last
  }
  return result
}

/** Derive widget navigation without changing the source annotation paint order. */
export function pdfFormTabOrder(fields: readonly PdfFormField[]): readonly PdfFormField[] {
  if (!fields.some(field => field.structureOrder !== undefined || field.tabOrder !== undefined)) return fields
  const result: PdfFormField[] = []
  for (let start = 0; start < fields.length;) {
    let end = start + 1
    while (end < fields.length && fields[end]!.pageId === fields[start]!.pageId) end++
    const page = fields.slice(start, end)
    const order = page[0]!.tabOrder
    result.push(...(order ? spatialTabOrder(page, order)
      : page.sort((a, b) => (a.structureOrder ?? Number.MAX_SAFE_INTEGER) - (b.structureOrder ?? Number.MAX_SAFE_INTEGER))))
    start = end
  }
  return result
}
