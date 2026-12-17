<script setup lang="ts">
import { DocBlockType } from '../../domain/document-kinds'
import { computed, h, shallowRef, type CSSProperties } from 'vue'
import { useI18n } from 'vue-i18n'
import { Sigma, Table2 } from 'lucide-vue-next'
import { Button, ColorPicker, Divider, Drawer, Dropdown, Menu, Popover, Tooltip, type MenuItemType } from 'antdv-next'
import type { DocumentCodeConfig } from '../../domain/model'
import type { RibbonItem } from '../../platform/ribbon/ribbon-schema'
import type { DocumentStructuredCanvasTarget, DocumentStructuredCanvasCommandRequest, DocumentStructuredCanvasOperationRequest } from '../../features/document/controllers/document-structured-canvas'
import { documentStructureContextItems, documentStructureCommandFromMenu, documentStructuredMountedMenuItems,
  type DocumentStructureRibbonContext, type DocumentStructuredParagraphMenuContext } from './document-structure-ribbon'
import { documentStructuredCodeLanguageOptions } from '../../features/document/code-blocks/document-code-languages'
import { documentDecorationAction, type DocumentDecoratedToolbar, type DocumentDecorationAction } from './document-decorated-toolbar'
import DocumentColumnCountPicker from './DocumentColumnCountPicker.vue'
import DocumentCodeControls from './DocumentCodeControls.vue'
import '../../platform/ribbon/office-menu-popup.css'
import { documentLatexMountedMenuItem } from './document-latex-menu'
import { DOCUMENT_TABLE_BLOCK_MENU_SIZE } from '../../features/document/layout/document-table-interaction'

interface Control { key?: string; style: CSSProperties; context: DocumentStructuredParagraphMenuContext; empty?: boolean }
interface TableBlockControl extends Control { key: string; page: number; title: string; items: RibbonItem[] }
const props = defineProps<{ decoration?: DocumentDecoratedToolbar; commandLocked?: (id: string) => boolean; active?: DocumentStructureRibbonContext & { title: string }; toolbarStyle: CSSProperties;
  paragraph?: Control; contentInsert?: Control; tables: Control[]; tableBlock?: TableBlockControl; mobile: boolean; disabled: boolean;
  latexState?: { available: boolean; reason?: string }; floatLatex?: { item: RibbonItem; style: CSSProperties };
  mobileLatex?: { items: RibbonItem[]; style: CSSProperties };
  captureTarget: () => DocumentStructuredCanvasTarget; targetCurrent: (target: DocumentStructuredCanvasTarget) => boolean }>()
const emit = defineEmits<{ command: [request: DocumentStructuredCanvasCommandRequest]; operation: [request: DocumentStructuredCanvasOperationRequest]; focus: [target: DocumentStructuredCanvasTarget] }>()
const { t } = useI18n({ useScope: 'global' })
type MenuKind = 'paragraph' | 'content' | 'table' | 'table-block' | 'structure'
interface MenuSession { kind: MenuKind; key?: string; title: string; target: DocumentStructuredCanvasTarget; items: RibbonItem[] }
type CodeControlKind = 'font' | 'language' | 'settings'
interface CodeSession { kind: CodeControlKind; blockId: string; target: DocumentStructuredCanvasTarget; config: DocumentCodeConfig; fontFamily: string; actions: RibbonItem[] }
const menu = shallowRef<MenuSession>()
const code = shallowRef<CodeSession>()
const direct = shallowRef<{ target: DocumentStructuredCanvasTarget; blockId: string }>()
const directLatex = shallowRef<{ target: DocumentStructuredCanvasTarget; itemId: string }>()
const codeTitle = computed(() => code.value?.kind === 'font' ? '等宽字体' : code.value?.kind === 'language' ? '代码语言' : '代码块设置')
const languageTitle = computed(() => documentStructuredCodeLanguageOptions(props.active?.code?.language ?? 'plaintext').find(value => value.value === props.active?.code?.language)?.label ?? '代码语言')
const floatingStyle = computed(() => props.mobile ? { maxWidth: '100%' } : props.toolbarStyle)
const paragraphStyle = computed(() => props.mobile ? undefined : props.paragraph?.style)
const tableBlockOpen = computed(() => menu.value?.kind === 'table-block' && menu.value.key === props.tableBlock?.key)
const tableBlockButtonStyle = { width: `${DOCUMENT_TABLE_BLOCK_MENU_SIZE.width}px`, height: `${DOCUMENT_TABLE_BLOCK_MENU_SIZE.height}px` }

function paragraphItems(control: Control): RibbonItem[] {
  const context = control.context, mount = control.empty ? 'quick-insert' : 'quick-edit'
  const choices = documentStructuredMountedMenuItems(context, mount)
  if (control.empty && props.latexState) choices.splice(3, 0, documentLatexMountedMenuItem('insert-menu', props.latexState, t))
  const below = documentStructuredMountedMenuItems(context, 'quick-insert-below')
  const codeActions = props.active?.code ? documentStructureContextItems(props.active).filter(item =>
    ['doc-context-code-language', 'doc-context-code-font', 'doc-context-code-more'].includes(item.id)) : []
  return [...codeActions,
    { id: 'doc-context-structured-insert-current', type: 'menu', title: control.empty ? '插入' : '转换段落', children: choices },
    { id: 'doc-context-structured-insert-below', type: 'menu', title: '在段落下方插入', children: below },
    ...(props.latexState ? [documentLatexMountedMenuItem(control.empty ? 'insert-quick-bottom' : 'edit-quick-bottom', props.latexState, t)] : [])]
}
function itemsFor(kind: MenuKind, control?: Control): RibbonItem[] {
  if (kind === 'structure') return props.active ? documentStructureContextItems(props.active) : []
  if (kind === 'table-block') return props.tableBlock?.key === control?.key ? props.tableBlock?.items ?? [] : []
  if (!control) return []
  return kind === 'paragraph' ? paragraphItems(control) : documentStructuredMountedMenuItems(control.context, kind === 'table' ? 'table-below' : 'content-insert')
}
function convertItem(item: RibbonItem): MenuItemType {
  const options = item.children?.filter(child => !child.hidden && child.commandId === 'doc.command.menu-insert-column-group')
  if (!props.mobile && options?.length && options.length === item.children?.length) {
    const session = menu.value
    const byCount = new Map(options.map(child => [(child.params as { columnCount: number }).columnCount, child] as const))
    const disabledCounts = [2, 3, 4, 5].filter(count => {
      const option = byCount.get(count)
      return !option || option.disabled || props.commandLocked?.('doc.command.menu-insert-column-group')
    })
    return { key: item.id, label: item.title, disabled: item.disabled || disabledCounts.length === 4,
      popupClassName: 'office-command-submenu', children: [{ key: `${item.id}-picker`,
        label: h(DocumentColumnCountPicker, { disabledCounts, onSelect: (count: number) => {
          const child = byCount.get(count)
          if (child && session && session === menu.value && !disabledCounts.includes(count)) clickMenu({ key: child.id })
        } }) }] }
  }
  return { key: item.id, label: item.title, disabled: item.disabled,
    ...(item.children?.length ? { popupClassName: 'office-command-submenu', children: item.children.filter(child => !child.hidden).map(convertItem) } : {}) }
}
function findItem(items: readonly RibbonItem[], key: string): RibbonItem | undefined {
  for (const item of items) { if (item.id === key) return item; const child = item.children && findItem(item.children, key); if (child) return child }
  return undefined
}
function selectedKeys(items: readonly RibbonItem[]): string[] {
  return items.flatMap(item => [...(item.activated ? [item.id] : []), ...selectedKeys(item.children ?? [])])
}
function menuConfig(kind: MenuKind, control?: Control) {
  const session = menu.value?.kind === kind && menu.value.key === control?.key ? menu.value : undefined
  const items = kind === 'table-block' ? itemsFor(kind, control) : session?.items ?? itemsFor(kind, control)
  return { rootClass: 'office-command-menu', items: items.filter(item => !item.hidden).map(convertItem), selectedKeys: selectedKeys(items),
    onClick: (info: { key: string | number }) => { if (session && session === menu.value) clickMenu(info) } }
}
function closeMenu(refocus = false) {
  const pending = menu.value; menu.value = undefined
  if (refocus && pending && props.targetCurrent(pending.target)) emit('focus', pending.target)
}
function closeCode(refocus = false) {
  const pending = code.value; code.value = undefined
  if (refocus && pending && props.targetCurrent(pending.target)) emit('focus', pending.target)
}
function openMenu(kind: MenuKind, open: boolean, control?: Control) {
  if (!open) { if (menu.value?.kind === kind && menu.value.key === control?.key) closeMenu(kind !== 'table-block'); return }
  if (props.disabled || control?.context.disabled) return
  if (kind === 'table-block' && (!props.tableBlock || props.tableBlock.key !== control?.key || tableBlockOpen.value)) return
  const target = props.captureTarget(), resolved = control ?? (kind === 'paragraph' ? props.paragraph : undefined)
  if (!props.targetCurrent(target)) return
  closeCode(); menu.value = { kind, key: resolved?.key, target, items: itemsFor(kind, resolved),
    title: kind === 'table-block' ? props.tableBlock!.title : kind === 'table' ? '在表格下方插入' : kind === 'content' ? '插入内容' : kind === 'structure' ? '高级块操作' : '段落操作' }
}
function menuOpenChange(kind: MenuKind, open: boolean, info: { source: 'trigger' | 'menu' }, control?: Control) {
  // Dropdown's menu override can notify closure before the item callback. Keep
  // the captured document target until clickMenu has dispatched that item.
  if (!open && info.source === 'menu') return
  openMenu(kind, open, control)
}
function openCode(kind: CodeControlKind, open: boolean, target = props.captureTarget()) {
  if (!open) { if (code.value?.kind === kind) closeCode(true); return }
  const active = props.active
  if (props.disabled || !active?.code || !props.targetCurrent(target)) return
  closeMenu(); code.value = { kind, blockId: active.blockId, target, config: { ...active.code }, fontFamily: active.fontFamily ?? 'monospace',
    actions: documentStructureContextItems(active).filter(item => ['doc-context-structured-properties', 'doc-context-structured-unwrap', 'doc-context-structured-exit', 'doc-context-structured-remove'].includes(item.id)) }
}
function dispatch(item: RibbonItem, target: DocumentStructuredCanvasTarget) {
  if (item.hidden || item.disabled || !item.commandId || props.commandLocked?.(item.commandId) || !props.targetCurrent(target)) return
  const command = documentStructureCommandFromMenu(item.commandId, item.params)
  if (command) emit('command', { ...target, command })
  else if (item.commandId === 'doc.operation.edit-code-font' || item.commandId === 'doc.operation.edit-code-settings') openCode(item.commandId === 'doc.operation.edit-code-font' ? 'font' : 'settings', true, target)
  else emit('operation', { ...target, id: item.commandId, params: item.params })
}
function clickMenu(info: { key: string | number }) {
  const pending = menu.value
  const items = pending?.kind === 'table-block' ? props.tableBlock?.key === pending.key ? props.tableBlock?.items ?? [] : [] : pending?.items ?? []
  const item = findItem(items, String(info.key))
  closeMenu()
  if (pending && item) dispatch(item, pending.target)
}
function applyCode(value: { patch?: Partial<DocumentCodeConfig>; fontFamily?: string }) {
  const pending = code.value; closeCode()
  if (!pending || !props.targetCurrent(pending.target)) return
  const command = value.fontFamily === undefined
    ? documentStructureCommandFromMenu('doc.command.update-code-settings', { blockId: pending.blockId, patch: value.patch })
    : documentStructureCommandFromMenu('doc.command.set-code-font-family', { blockId: pending.blockId, fontFamily: value.fontFamily })
  if (command) emit('command', { ...pending.target, command })
}
function codeAction(info: { key: string | number }) {
  const pending = code.value, item = pending && findItem(pending.actions, String(info.key)); closeCode()
  if (pending && item) dispatch(item, pending.target)
}
const colorSession = shallowRef<{ target: DocumentStructuredCanvasTarget; state: DocumentDecoratedToolbar; action: DocumentDecorationAction }>()
function colorDisabled(action: DocumentDecorationAction) {
  const command = props.decoration && documentDecorationAction(props.decoration, action, '#000000')
  return props.disabled || !command || !!props.commandLocked?.(command.id)
}
function prepareColor(action: DocumentDecorationAction, open: boolean) {
  if (!open) { if (colorSession.value?.action === action) colorSession.value = undefined; return }
  const state = props.decoration
  if (!state || colorDisabled(action)) return
  const target = props.captureTarget()
  if (props.targetCurrent(target)) colorSession.value = { target, state, action }
}
function applyDecoration(action: DocumentDecorationAction, value?: unknown) {
  const pending = colorSession.value
  colorSession.value = undefined
  if (!pending || pending.action !== action || pending.state.blockId !== props.active?.blockId
    || pending.state.type !== props.active?.type || !props.targetCurrent(pending.target)) return
  const command = documentDecorationAction(pending.state, action, value)
  if (command && !props.commandLocked?.(command.id)) emit('command', { ...pending.target, command })
}
function decorationButton(action: DocumentDecorationAction, event: MouseEvent) {
  if (event.detail === 0) prepareColor(action, true)
  applyDecoration(action)
}
function prepareProperties() { if (!props.disabled && props.active) direct.value = { target: props.captureTarget(), blockId: props.active.blockId } }
function properties() {
  const pending = direct.value ?? (props.active ? { target: props.captureTarget(), blockId: props.active.blockId } : undefined)
  direct.value = undefined
  if (pending && props.targetCurrent(pending.target)) emit('operation', { ...pending.target, id: 'doc.operation.edit-structured-block', params: { blockId: pending.blockId } })
}
function prepareLatexItem(item: RibbonItem, event: PointerEvent) {
  event.preventDefault()
  if (props.disabled || item.disabled) return
  const target = props.captureTarget()
  if (props.targetCurrent(target)) directLatex.value = { target, itemId: item.id }
}
function clickLatexItem(item: RibbonItem) {
  const pending = directLatex.value; directLatex.value = undefined
  dispatch(item, pending?.itemId === item.id ? pending.target : props.captureTarget())
}
function cancelInteraction(refocus = false) {
  const pending = colorSession.value
  colorSession.value = undefined
  if (refocus && pending && props.targetCurrent(pending.target)) emit('focus', pending.target)
  closeMenu(refocus); closeCode(refocus); direct.value = undefined; directLatex.value = undefined }
function closeTableBlockMenu() { if (menu.value?.kind === 'table-block') closeMenu() }
function hasInteraction() { return !!menu.value || !!code.value || !!colorSession.value }
defineExpose({ cancelInteraction, closeTableBlockMenu, hasInteraction })
</script>

<template>
  <div class="structured-quick-tools" :class="{ 'structured-quick-tools--mobile': mobile }" :data-document-mobile-quick-tools="mobile || undefined">
  <div v-if="floatLatex" class="structured-latex-toolbar" :style="mobile ? undefined : floatLatex.style" role="toolbar" :aria-label="t('document.latex.floating-tools')" data-document-float-text-style>
    <Tooltip :title="floatLatex.item.disabledReason ?? floatLatex.item.title">
      <Button size="small" :disabled="disabled || floatLatex.item.disabled" :aria-label="floatLatex.item.title" data-document-latex-mount="float-text-style"
        @pointerdown="(event: PointerEvent) => floatLatex && prepareLatexItem(floatLatex.item, event)" @click="clickLatexItem(floatLatex.item)"><template #icon><Sigma :size="14" /></template>{{ floatLatex.item.title }}</Button>
    </Tooltip>
  </div>
  <div v-if="mobile && mobileLatex" class="structured-latex-toolbar" role="toolbar" :aria-label="t('document.latex.floating-tools')" data-document-mobile-latex-actions>
    <Tooltip v-for="item in mobileLatex.items" :key="item.id" :title="item.disabledReason ?? item.title">
      <Button size="small" :danger="item.commandId === 'doc.command.remove-latex-formula'" :disabled="disabled || item.disabled" :aria-label="item.title"
        :data-document-latex-action="item.id" @pointerdown="(event: PointerEvent) => prepareLatexItem(item, event)" @click="clickLatexItem(item)">{{ item.title }}</Button>
    </Tooltip>
  </div>
  <div v-if="active" class="structured-toolbar" :class="{ 'structured-toolbar--mobile': mobile }" :style="floatingStyle" data-document-structured-toolbar :data-document-mobile-toolbar="mobile || undefined">
    <template v-if="active.code">
      <Popover v-if="!mobile" :open="code?.kind === 'font'" :trigger="[]" placement="bottomRight" destroy-on-hidden @open-change="open => openCode('font', open)">
        <template #content><div class="document-code-popup"><DocumentCodeControls v-if="code?.kind === 'font'" kind="font" :config="code.config" :font-family="code.fontFamily" :disabled="disabled" @apply="applyCode" @cancel="closeCode(true)" /></div></template>
        <Tooltip :title="active.fontFamily ?? '等宽字体'" :trigger="['hover', 'focus']" :open="code ? false : undefined">
          <Button class="structured-code-control" :classes="{ content: 'structured-code-control__label' }" size="small" :disabled="disabled" aria-label="代码块字体" @click="openCode('font', code?.kind !== 'font')">
            {{ active.fontFamily ?? '等宽字体' }}
          </Button>
        </Tooltip>
      </Popover>
      <Button v-else size="small" :disabled="disabled" aria-label="代码块字体" @click="openCode('font', true)">字体</Button>
      <Popover v-if="!mobile" :open="code?.kind === 'language'" :trigger="[]" placement="bottomRight" destroy-on-hidden @open-change="open => openCode('language', open)">
        <template #content><div class="document-code-popup"><DocumentCodeControls v-if="code?.kind === 'language'" kind="language" :config="code.config" :font-family="code.fontFamily" :disabled="disabled" @apply="applyCode" @cancel="closeCode(true)" /></div></template>
        <Tooltip :title="languageTitle" :trigger="['hover', 'focus']" :open="code ? false : undefined">
          <Button class="structured-code-control" :classes="{ content: 'structured-code-control__label' }" size="small" :disabled="disabled" aria-label="代码块语言选择" @click="openCode('language', code?.kind !== 'language')">
            {{ languageTitle }}
          </Button>
        </Tooltip>
      </Popover>
      <Button v-else size="small" :disabled="disabled" aria-label="代码块语言选择" @click="openCode('language', true)">语言</Button>
      <Popover v-if="!mobile" :open="code?.kind === 'settings'" :trigger="[]" placement="bottomRight" destroy-on-hidden @open-change="open => openCode('settings', open)">
        <template #content>
          <div v-if="code?.kind === 'settings'" class="document-code-popup">
            <DocumentCodeControls kind="settings" :config="code.config" :font-family="code.fontFamily" :disabled="disabled" @apply="applyCode" @cancel="closeCode(true)" />
            <Divider /><Menu class="office-command-menu" :items="code.actions.map(convertItem)" :selectable="false" @click="codeAction" />
          </div>
        </template>
        <Button size="small" :disabled="disabled" aria-label="高级块操作" @click="openCode('settings', code?.kind !== 'settings')">更多</Button>
      </Popover>
      <Button v-else size="small" :disabled="disabled" aria-label="高级块操作" @click="openCode('settings', true)">更多</Button>
    </template>
    <template v-else>
      <template v-if="decoration">
        <template v-for="color in decoration.colors" :key="color.id">
          <Tooltip :title="color.title">
            <ColorPicker :value="color.value" value-format="hex" size="small" :aria-label="color.title" :disabled="colorDisabled(color.id)"
              :open="colorSession?.action === color.id" :data-document-decoration-color="color.id"
              @open-change="open => prepareColor(color.id, open)" @update:value="value => applyDecoration(color.id, value)" />
          </Tooltip>
          <Button v-if="color.id === 'border'" size="small" :aria-pressed="decoration.borderWidth === 0" :disabled="colorDisabled('no-border')"
            @pointerdown.prevent="prepareColor('no-border', true)" @click="decorationButton('no-border', $event)">无边框</Button>
        </template>
        <Button v-if="decoration.type === DocBlockType.Callout" size="small" :disabled="colorDisabled('reset')"
          @pointerdown.prevent="prepareColor('reset', true)" @click="decorationButton('reset', $event)">重置颜色</Button>
        <Button size="small" :disabled="colorDisabled('unwrap')" @pointerdown.prevent="prepareColor('unwrap', true)"
          @click="decorationButton('unwrap', $event)">转为段落</Button>
      </template>
      <Tooltip :title="`${active.title}属性`"><Button size="small" :disabled="disabled" @pointerdown="prepareProperties" @click="properties">属性</Button></Tooltip>
      <Dropdown v-if="!mobile" :open="menu?.kind === 'structure'" :trigger="[]" :menu="menuConfig('structure')" :disabled="disabled" destroy-on-hidden @open-change="(open, info) => menuOpenChange('structure', open, info)"><Button size="small" :disabled="disabled" aria-label="高级块操作" @click="openMenu('structure', menu?.kind !== 'structure')">更多</Button></Dropdown>
      <Button v-else size="small" :disabled="disabled" aria-label="高级块操作" @click="openMenu('structure', true)">更多</Button>
    </template>
  </div>
  <div v-if="paragraph" class="structured-paragraph-control" :style="paragraphStyle" data-document-paragraph-insert :data-document-paragraph-menu="paragraph.empty ? 'quick-insert' : 'quick-edit'">
    <Dropdown v-if="!mobile" :open="menu?.kind === 'paragraph'" :trigger="[]" :menu="menuConfig('paragraph', paragraph)" :disabled="disabled" destroy-on-hidden @open-change="(open, info) => menuOpenChange('paragraph', open, info, paragraph)">
      <Button type="text" size="small" :disabled="disabled" :aria-label="paragraph.empty ? '空段落插入' : '段落操作'" @click="openMenu('paragraph', menu?.kind !== 'paragraph', paragraph)">{{ paragraph.empty ? '＋' : 'T' }}</Button>
    </Dropdown>
    <Button v-else size="small" :disabled="disabled" aria-label="段落操作" @click="openMenu('paragraph', true, paragraph)">段落</Button>
  </div>
  </div>
  <div v-if="contentInsert" class="structured-content-insert" :style="contentInsert.style" data-document-content-insert>
    <Dropdown v-if="!mobile" :open="menu?.kind === 'content'" :trigger="[]" :menu="menuConfig('content', contentInsert)" :disabled="disabled" destroy-on-hidden @open-change="(open, info) => menuOpenChange('content', open, info, contentInsert)"><Button type="text" size="small" :disabled="disabled" aria-label="在下方插入内容" @click="openMenu('content', menu?.kind !== 'content', contentInsert)">＋</Button></Dropdown>
    <Button v-else size="small" :disabled="disabled" aria-label="在下方插入内容" @click="openMenu('content', true, contentInsert)">＋</Button>
  </div>
  <div v-for="control in tables" :key="control.key" class="structured-table-insert" :style="control.style" data-document-table-below-insert :data-document-table-id="control.context.afterBlockId">
    <Dropdown v-if="!mobile" :open="menu?.kind === 'table' && menu.key === control.key" :trigger="[]" :menu="menuConfig('table', control)" :disabled="disabled" destroy-on-hidden @open-change="(open, info) => menuOpenChange('table', open, info, control)"><Button size="small" :disabled="disabled" aria-label="在表格下方插入" @click="openMenu('table', menu?.kind !== 'table' || menu.key !== control.key, control)">＋</Button></Dropdown>
    <Button v-else size="small" :disabled="disabled" aria-label="在表格下方插入" @click="openMenu('table', true, control)">＋</Button>
  </div>
  <div v-if="tableBlock" :key="tableBlock.key" class="structured-table-block" :style="tableBlock.style" data-document-table-block-menu
    :data-document-table-id="tableBlock.context.afterBlockId" :data-document-table-page="tableBlock.page">
    <Dropdown v-if="!mobile" :open="tableBlockOpen" :trigger="['hover', 'click']" :menu="menuConfig('table-block', tableBlock)"
      :mouse-enter-delay="0.8" :mouse-leave-delay="0.24" placement="rightTop" :disabled="tableBlock.context.disabled" destroy-on-hidden
      @open-change="(open, info) => menuOpenChange('table-block', open, info, tableBlock)">
      <Button class="structured-table-block__button" size="small" :style="tableBlockButtonStyle" :disabled="tableBlock.context.disabled"
        :aria-label="tableBlock.title" aria-haspopup="menu" :aria-expanded="tableBlockOpen" @pointerdown.prevent><Table2 :size="16" /></Button>
    </Dropdown>
    <Button v-else class="structured-table-block__button" size="small" :style="tableBlockButtonStyle" :disabled="tableBlock.context.disabled"
      :aria-label="tableBlock.title" aria-haspopup="dialog" :aria-expanded="tableBlockOpen" @click="openMenu('table-block', true, tableBlock)"><Table2 :size="16" /></Button>
  </div>
  <Drawer :open="mobile && !!menu" :title="menu?.title" placement="bottom" size="min(360px, calc(100dvh - 16px))" :focusable="{ focusTriggerAfterClose: false }" destroy-on-hidden @close="closeMenu(true)">
    <Menu v-if="menu" class="office-command-menu" :items="(menu.kind === 'table-block' ? itemsFor('table-block', tableBlock) : menu.items).filter(item => !item.hidden).map(convertItem)"
      :selected-keys="selectedKeys(menu.items)" mode="inline" @click="clickMenu" />
  </Drawer>
  <Drawer :open="mobile && !!code" :title="codeTitle" placement="bottom" size="min(440px, calc(100dvh - 16px))" :focusable="{ focusTriggerAfterClose: false }" destroy-on-hidden @close="closeCode(true)">
    <template v-if="code">
      <DocumentCodeControls :kind="code.kind" :config="code.config" :font-family="code.fontFamily" :disabled="disabled" @apply="applyCode" @cancel="closeCode(true)" />
      <template v-if="code.kind === 'settings'"><Divider /><Menu class="office-command-menu" :items="code.actions.map(convertItem)" :selectable="false" @click="codeAction" /></template>
    </template>
  </Drawer>
</template>

<style scoped>
.structured-quick-tools { display: contents; }
.structured-quick-tools--mobile { position: absolute; left: 8px; bottom: 8px; display: flex; flex-direction: column; align-items: flex-start; gap: 6px; max-width: calc(100% - 16px); }
.structured-quick-tools--mobile > .structured-latex-toolbar, .structured-quick-tools--mobile > .structured-toolbar, .structured-quick-tools--mobile > .structured-paragraph-control { position: static; max-width: 100%; }
.structured-toolbar { position: absolute; display: flex; flex-wrap: wrap; gap: 4px; padding: 3px; border: 1px solid var(--structured-border); border-radius: 6px; background: var(--structured-bg); box-shadow: var(--structured-shadow); pointer-events: auto; }
.document-code-popup { max-width: calc(100vw - 48px); max-height: calc(100dvh - 96px); overflow-x: hidden; overflow-y: auto; overscroll-behavior: contain; }
.structured-toolbar--mobile { flex-wrap: wrap; }
.structured-code-control { min-width: 0; max-width: 118px; }
.structured-code-control :deep(.structured-code-control__label) { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.structured-latex-toolbar { position: absolute; display: flex; gap: 4px; padding: 4px; border: 1px solid var(--structured-border); border-radius: 6px; background: var(--structured-bg); box-shadow: var(--structured-shadow); pointer-events: auto; }
.structured-latex-toolbar :deep(.ant-btn) { display: inline-flex; align-items: center; gap: 4px; }
.structured-paragraph-control, .structured-content-insert, .structured-table-insert, .structured-table-block { position: absolute; pointer-events: auto; }
.structured-paragraph-control :deep(.ant-btn), .structured-content-insert :deep(.ant-btn) { padding-inline: 5px; }
.structured-table-block__button { display: grid; place-items: center; padding: 0; border-color: var(--structured-border); background: var(--structured-bg); }
</style>
