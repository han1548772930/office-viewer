import { DocControlType } from '../../../domain/document-kinds'
import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { contentControlText, setDocumentContentControlValue } from './content-controls'
import { documentTextFormFormatAccepts, documentTextFormMaximumCharacters, formatDocumentTextFormMask, validateDocumentTextFormProperties } from './document-text-form-format'
import { validContentControlIsoDate } from './content-control-presentation'
import { isDocumentNativeSignatureField } from './document-native-signature-field'
import { documentContentControlPicture } from './content-control-picture'

export interface DocumentFormIssue {
  controlId: string
  key?: string
  code: 'required' | 'maxCharacters' | 'format' | 'date' | 'radio'
  message: string
}
export interface DocumentFormValue { controlId: string; key?: string; type: DocumentContentControl['type']; value: string | boolean; filled: boolean }
export interface DocumentFormValidationResult { valid: boolean; allRequiredFilled: boolean; issues: DocumentFormIssue[]; values: DocumentFormValue[] }
export interface DocumentFormCompletionResult extends DocumentFormValidationResult { changed: boolean }

/** Completion inserts literal mask characters only when every entered scalar
 * is retained and the complete formatted value is valid. A detached candidate
 * prevents partial publication when a later control is locked or malformed. */
export function normalizeDocumentFormMasks(model: DocumentModel, assertValueWrite?: (model: DocumentModel, controlId: string) => void): string[] {
  const candidate = cloneModel(model), changed: string[] = []
  for (const id of (model.contentControls ?? []).map(control => control.id)) {
    const control = candidate.contentControls?.find(control => control.id === id)
    const format = control?.textForm?.format
    if (!control || control.type !== DocControlType.Text || control.showingPlaceholder || format?.type !== 'mask') continue
    const source = contentControlText(candidate, control)
    if (!source) continue
    const value = formatDocumentTextFormMask(source, format.value ?? '')
    if (value === source || !documentTextFormFormatAccepts(format, value, true)) continue
    assertValueWrite?.(candidate, id)
    setDocumentContentControlValue(candidate, id, value); changed.push(id)
  }
  if (changed.length) Object.assign(model, candidate)
  return changed
}

/** Validation reads author content, never placeholder text or a stale scalar
 * cache. Empty mandatory fields remain editable and are reported at completion. */
export function validateDocumentForms(model: DocumentModel): DocumentFormValidationResult {
  const issues: DocumentFormIssue[] = [], values: DocumentFormValue[] = []
  const selectedRadioGroups = new Map<string, number>(), reportedRadioGroups = new Set<string>()
  for (const control of model.contentControls ?? []) if (control.type === DocControlType.Checkbox
    && control.checkbox?.groupKey && (control.checked ?? control.checkbox.checked)) {
    const key = control.checkbox.groupKey
    selectedRadioGroups.set(key, (selectedRadioGroups.get(key) ?? 0) + 1)
  }
  for (const control of model.contentControls ?? []) {
    if (!control.form && !control.textForm && !control.checkbox?.groupKey && !isDocumentNativeSignatureField(control)) continue
    const text = control.showingPlaceholder ? '' : contentControlText(model, control)
    const value = control.type === DocControlType.Checkbox ? control.checked ?? control.checkbox?.checked ?? false
      : control.type === DocControlType.Date ? control.dateValue ?? text
        : ['dropDownList', 'comboBox'].includes(control.type) && !control.showingPlaceholder ? control.value ?? text : text
    const signatureField = isDocumentNativeSignatureField(control)
    let pictureFilled = false
    if (control.type === DocControlType.Picture && !control.showingPlaceholder) {
      try { pictureFilled = !!documentContentControlPicture(model, control)?.image.src } catch { /* Invalid ownership is an unfilled value. */ }
    }
    const filled = !control.showingPlaceholder && (control.type === DocControlType.Checkbox ? control.checkbox?.groupKey
      ? selectedRadioGroups.get(control.checkbox.groupKey) === 1 : value === true
      : control.type === DocControlType.Picture ? pictureFilled
        : control.textForm?.comb && documentTextFormMaximumCharacters(control.textForm) !== undefined
          && documentTextFormMaximumCharacters(control.textForm)! <= 1000 ? [...text].length === documentTextFormMaximumCharacters(control.textForm) : text.length > 0)
    values.push({ controlId: control.id, key: control.form?.key, type: control.type, value, filled })
    const issue = (code: DocumentFormIssue['code'], message: string) => issues.push({ controlId: control.id, key: control.form?.key, code, message })
    const groupKey = control.checkbox?.groupKey
    if (groupKey && (selectedRadioGroups.get(groupKey) ?? 0) > 1 && !reportedRadioGroups.has(groupKey)) {
      reportedRadioGroups.add(groupKey); issue('radio', '同一单选分组存在多个选中项。')
    }
    if (control.form?.required && !filled) issue('required', signatureField ? '此签名字段尚未填写。' : '此表单项尚未填写。')
    if (!filled) continue
    if (control.type === DocControlType.Date && !validContentControlIsoDate(String(value))) issue('date', '日期表单项不是有效日期。')
    if (control.textForm) {
      validateDocumentTextFormProperties(control.textForm)
      const maximum = documentTextFormMaximumCharacters(control.textForm)
      if (maximum !== undefined && [...text].length > maximum) issue('maxCharacters', '表单项超过最大字符数。')
      if (!documentTextFormFormatAccepts(control.textForm.format, text, true)) issue('format', '表单项不符合完整格式。')
    }
  }
  // ONLYOFFICE IsAllRequiredFormsFilled also checks entered text formats,
  // including optional fields, before allowing form completion.
  return { valid: issues.length === 0, allRequiredFilled: issues.length === 0, issues, values }
}
