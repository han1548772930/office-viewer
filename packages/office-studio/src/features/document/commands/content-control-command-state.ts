import { DocControlType } from '../../../domain/document-kinds'
import { documentControlBlockOwner } from '../model/content-control-owner'
import { documentContentControlPicture } from '../services/content-control-picture'
import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentBlockHostForId, sameDocumentBlockHost } from '../model/document-block-host'
import { assertNativeDocumentProtectionAllows, effectiveNativeDocumentProtectionMode } from '../model/document-review-protection'
import { assertDocumentProtectedFormControl } from '../services/document-protected-form'
import { documentModelForBlockHost } from '../services/document-block-host'
import { getDocumentContentControl, assertDocumentContentControlValueEditable, assertDocumentRepeatingSectionItemEditable } from '../services/content-controls'
import { permissionTargetsForImage, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentContentControlPermissionTargets } from '../permissions/content-control-permissions'
import { assertDocumentOformFieldRole } from '../permissions/document-oform-field-roles'
import { isDocumentNativeSignatureField } from '../services/document-native-signature-field'
import type { DocumentContentControlRepeatingItemCommand, DocumentContentControlValueCommand } from './content-control-command-types'

export interface ContentControlCommandState { available: boolean; reason?: string }

export interface ContentControlCommandOptions {
  host?: DocumentAuxiliaryBlockHost
  permission?: DocumentPermissionContext
  disabled?: boolean
}

function commandTarget(model: DocumentModel, id: string, host?: DocumentAuxiliaryBlockHost) {
  const control = getDocumentContentControl(model, id)
  if (!control || control.metadata?.officeStoryLockSource) return
  if (!sameDocumentBlockHost(documentControlBlockOwner(model, control), host)) return
  const scoped = host ? documentModelForBlockHost(model, host, true) : model
  if (host && !getDocumentContentControl(scoped, id)) return
  return { scoped, control }
}

export function contentControlValueCommandState(model: DocumentModel, command: DocumentContentControlValueCommand,
  options: ContentControlCommandOptions = {}): ContentControlCommandState {
  return contentControlEditCommandState(model, command.params.controlId, options, control => {
    if (command.id === 'doc.command.set-content-control-checked' && control.type !== DocControlType.Checkbox
      || command.id === 'doc.command.select-content-control-item' && !['dropDownList', 'comboBox'].includes(control.type)
      || command.id === 'doc.command.set-content-control-value' && !['text', 'richText', 'date', 'dropDownList', 'comboBox'].includes(control.type)) return { available: false, reason: '此控件不支持该值操作。' }
    if (command.id === 'doc.command.set-content-control-checked' && command.params.checked && control.checkbox?.groupKey) {
      for (const peer of model.contentControls ?? []) if (peer.id !== control.id && peer.type === DocControlType.Checkbox
        && peer.checkbox?.groupKey === control.checkbox.groupKey && (peer.checked ?? peer.checkbox.checked)) {
        const peerState = contentControlEditCommandState(model, peer.id,
          { ...options, host: documentBlockHostForId(model, peer.blockId) }, () => undefined)
        if (!peerState.available) return peerState
      }
    }
    if (command.id === 'doc.command.reset-content-control-placeholder') {
      if (!['text', 'richText', 'date', 'dropDownList', 'comboBox', 'picture'].includes(control.type)
        || !control.placeholder) return { available: false, reason: '此控件没有可恢复的占位文字。' }
      if (control.type === DocControlType.Picture && effectiveNativeDocumentProtectionMode(model) === 'forms') {
        return { available: false, reason: '清除受保护的图框需要先解除表单保护。' }
      }
      if (control.showingPlaceholder) return { available: false, reason: '此控件已经显示占位文字。' }
    }
    return undefined
  })
}

export function contentControlPictureCommandState(model: DocumentModel, controlId: string,
  options: ContentControlCommandOptions = {}): ContentControlCommandState {
  return contentControlEditCommandState(model, controlId, options, control => control.type === DocControlType.Picture && !isDocumentNativeSignatureField(control)
    ? undefined : { available: false, reason: '此控件需要签名填写操作或不支持图片替换。' }, 'picture')
}

export function contentControlSignatureCommandState(model: DocumentModel, controlId: string,
  options: ContentControlCommandOptions = {}): ContentControlCommandState {
  return contentControlEditCommandState(model, controlId, options, control => isDocumentNativeSignatureField(control)
    ? undefined : { available: false, reason: '此控件不是签名字段。' }, 'signature')
}

export function contentControlRepeatingItemCommandState(model: DocumentModel, command: DocumentContentControlRepeatingItemCommand,
  options: ContentControlCommandOptions = {}): ContentControlCommandState {
  if (options.disabled) return { available: false, reason: '当前内容区无法编辑。' }
  try {
    assertNativeDocumentProtectionAllows(model, 'edit')
    const target = commandTarget(model, command.params.controlId, options.host)
    if (!target) return { available: false, reason: '内容控件身份不唯一、已删除或已切换内容区。' }
    const { scoped, control } = target
    const permission = options.permission ?? { documentId: model.id ?? '', userId: 'local-user' }
    const targets = documentContentControlPermissionTargets(scoped, control, model)
    if (!resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', targets).allowed) return { available: false, reason: '没有查看此重复项目的权限。' }
    const decision = resolveDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
    if (!decision.allowed) return { available: false, reason: '没有编辑此重复项目的权限。' }
    if (command.id === 'doc.command.duplicate-repeating-section-item'
      && !resolveDocumentPermission(model.permissionRules ?? [], permission, 'copy', targets).allowed) return { available: false, reason: '没有复制此重复项目的权限。' }
    assertDocumentRepeatingSectionItemEditable(scoped, control.id, command.id === 'doc.command.duplicate-repeating-section-item' ? 'duplicate' : 'delete')
    return { available: true }
  } catch (reason) { return { available: false, reason: reason instanceof Error ? reason.message : String(reason) } }
}

function contentControlEditCommandState(model: DocumentModel, controlId: string, options: ContentControlCommandOptions,
  validateType: (control: DocumentContentControl) => ContentControlCommandState | undefined, picture?: 'picture' | 'signature'): ContentControlCommandState {
  if (options.disabled) return { available: false, reason: '当前内容区无法编辑。' }
  try {
    assertNativeDocumentProtectionAllows(model, 'fillForm')
    const target = commandTarget(model, controlId, options.host)
    if (!target) return { available: false, reason: '内容控件身份不唯一、已删除或已切换内容区。' }
    const { scoped, control } = target
    const unsupported = validateType(control)
    if (unsupported) return unsupported
    const permission = options.permission ?? { documentId: model.id ?? '', userId: 'local-user' }
    if (picture === 'signature') {
      assertDocumentOformFieldRole(model, control, permission)
      if (!resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', documentContentControlPermissionTargets(scoped, control, model)).allowed) {
        return { available: false, reason: '没有查看此签名字段的权限。' }
      }
    }
    else if (isDocumentNativeSignatureField(control)) return { available: false, reason: '签名字段请使用填写签名或清除签名。' }
    if (effectiveNativeDocumentProtectionMode(model) === 'forms') {
      const image = assertDocumentProtectedFormControl(model, control.id, permission, picture === 'signature' ? 'signature' : 'value')
      return picture === 'picture' && !image && !control.blockRange
        ? { available: false, reason: '此表单图片控件没有可替换的图片或独立值范围。' } : { available: true }
    }
    const targets = documentContentControlPermissionTargets(scoped, control, model)
    if (control.type === DocControlType.Picture) {
      const image = documentContentControlPicture(scoped, control)
      if (image) targets.push(...permissionTargetsForImage(scoped, image.imageId))
    }
    if (!resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', targets).allowed) return { available: false, reason: '没有查看此内容控件的权限。' }
    const decision = resolveDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
    if (!decision.allowed) return { available: false, reason: '没有编辑此内容控件的权限。' }
    assertDocumentContentControlValueEditable(scoped, control.id)
    return { available: true }
  } catch (reason) { return { available: false, reason: reason instanceof Error ? reason.message : String(reason) } }
}
