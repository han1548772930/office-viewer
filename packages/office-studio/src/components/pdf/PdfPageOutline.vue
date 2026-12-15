<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import { Button, Empty, Tooltip, Tree, theme } from 'antdv-next'
import type { TreeDataNode, TreeEmits } from 'antdv-next'
import { BookmarkPlus, CornerDownRight, Move, Pencil, Trash2, X } from 'lucide-vue-next'
import type { FPdf } from '../../api/pdf-facade.ts'
import { PDF_WORKBENCH_ACTIONS as actions, type PdfWorkbenchAction } from '../../features/pdf/pdf-workbench-actions.ts'
import { pdfOutlineAncestors, pdfOutlineExpanded } from '../../features/pdf/pdf-outline-expansion.ts'
import { usePdfPanelReveal } from './use-pdf-panel-reveal.ts'

type OutlineEntry = ReturnType<FPdf['getOutline']>[number]
type OutlineAction = 'add' | 'child' | 'edit' | 'move' | 'delete'
const props = defineProps<{ entries: readonly OutlineEntry[]; currentId: string; selectedId?: string; editable?: boolean; busy?: boolean;
  interactionOwner?: unknown; revision?: number; interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean;
  visible?: boolean; isActionDisabled?: (action: string) => boolean }>()
const emit = defineEmits<{ close: []; select: [id: string]; execute: [action: PdfWorkbenchAction, id?: string] }>()
const editActions = { add: actions.addBookmark, child: actions.addChildBookmark, edit: actions.editBookmark,
  move: actions.moveBookmark, delete: actions.removeBookmark } as const
const { token } = theme.useToken()
const body = ref<HTMLElement>()
const selectionReveal = usePdfPanelReveal(() => body.value)
const tree = ref<{ scrollTo(options: { key: string; align: 'auto' }): void }>()
const height = ref(340)
const userExpanded = shallowRef<ReadonlyMap<string, boolean>>(new Map())
let observer: ResizeObserver | undefined

const entriesById = computed(() => new Map(props.entries.map(entry => [entry.id, entry])))
const shownSelection = computed(() => props.selectedId && entriesById.value.has(props.selectedId)
  ? props.selectedId : props.entries.find(entry => entry.pageId === props.currentId)?.id)
function selectionDisabled(entry: OutlineEntry): boolean {
  const destination = entry.destination
  const changesZoom = destination && (destination.kind !== 'xyz' || destination.zoom !== null)
  return !!props.isActionDisabled?.(actions.selectBookmark) || (entry.pageId !== null || !!entry.navigation)
    && (!!props.isActionDisabled?.(actions.goToPage) || !!changesZoom && !!props.isActionDisabled?.(actions.setZoom))
}
const treeData = computed(() => {
  const roots: TreeDataNode[] = []
  const nodes = new Map<string, TreeDataNode>()
  for (const entry of props.entries) {
    const node: TreeDataNode = { key: entry.id, title: entry.title, selectable: props.editable || !!entry.navigation || entry.pageId !== null,
      disabled: selectionDisabled(entry) }
    const parent = entry.parentId === null ? undefined : nodes.get(entry.parentId)
    if (parent) (parent.children ??= []).push(node)
    else roots.push(node)
    nodes.set(entry.id, node)
  }
  return roots
})

const expanded = computed(() => pdfOutlineExpanded(props.entries, userExpanded.value))
const ancestorKey = computed(() => JSON.stringify(pdfOutlineAncestors(entriesById.value, shownSelection.value)))

function expand(keys: readonly (string | number)[]): void {
  const open = new Set(keys.map(String)), previous = new Set(expanded.value), overrides = new Map(userExpanded.value)
  for (const entry of props.entries) {
    if (previous.has(entry.id) !== open.has(entry.id)) overrides.set(entry.id, open.has(entry.id))
  }
  userExpanded.value = overrides
}

// Explicit saved expansion changes (including undo) take precedence over old UI choices.
watch(entriesById, (next, previous) => {
  const overrides = new Map(userExpanded.value)
  for (const id of overrides.keys()) {
    if (!next.has(id) || next.get(id)?.expanded !== previous.get(id)?.expanded) overrides.delete(id)
  }
  if (overrides.size !== userExpanded.value.size) userExpanded.value = overrides
}, { flush: 'sync' })

const select: TreeEmits<TreeDataNode>['select'] = (_keys, { node }) => {
  const entry = entriesById.value.get(String(node.key))
  if (!entry || selectionDisabled(entry)) return
  emit('select', entry.id)
}

function editDisabled(action: OutlineAction): boolean {
  return !props.editable || !!props.busy || action !== 'add' && !shownSelection.value || !!props.isActionDisabled?.(editActions[action])
}

function edit(action: OutlineAction): void {
  if (!editDisabled(action)) emit('execute', editActions[action], action === 'add' ? undefined : shownSelection.value)
}

watch(() => props.interactionOwner, () => { userExpanded.value = new Map(); selectionReveal.cancel() }, { flush: 'sync' })
watch([shownSelection, () => props.visible, () => props.interactionOwner, body, ancestorKey], ([id, visible, owner], _previous, onCleanup) => {
  if (!id || visible === false) return
  const overrides = new Map(userExpanded.value)
  for (const id of pdfOutlineAncestors(entriesById.value, shownSelection.value)) {
    if (!(overrides.get(id) ?? entriesById.value.get(id)?.expanded)) overrides.set(id, true)
  }
  userExpanded.value = overrides
  const revision = props.revision, pageId = props.currentId, target = tree.value
  onCleanup(selectionReveal.cancel)
  void selectionReveal.reveal(() => shownSelection.value === id && props.visible !== false && props.interactionOwner === owner
    && props.revision === revision && props.currentId === pageId && tree.value === target
    && (revision === undefined || props.interactionCurrent?.(owner, revision, pageId) !== false),
  () => target?.scrollTo({ key: id, align: 'auto' }))
}, { immediate: true, flush: 'post' })

onMounted(() => {
  const element = body.value
  if (!element) return
  const resize = () => { height.value = Math.max(1, element.clientHeight) }
  resize()
  if (typeof ResizeObserver === 'undefined') return
  observer = new ResizeObserver(resize)
  observer.observe(element)
})
onBeforeUnmount(() => observer?.disconnect())
</script>

<template>
  <aside class="pdf-outline" aria-label="PDF 目录">
    <header class="pdf-outline-header">
      <span>目录</span>
      <Tooltip title="关闭目录"><Button size="small" type="text" aria-label="关闭目录" :disabled="isActionDisabled?.(actions.outline)" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip>
    </header>
    <nav v-if="editable" class="pdf-outline-actions" aria-label="编辑 PDF 书签">
      <Tooltip title="添加书签"><Button type="text" size="small" aria-label="添加书签" :disabled="editDisabled('add')" @click="edit('add')"><template #icon><BookmarkPlus :size="15" /></template></Button></Tooltip>
      <Tooltip title="添加子书签"><Button type="text" size="small" aria-label="添加子书签" :disabled="editDisabled('child')" @click="edit('child')"><template #icon><CornerDownRight :size="15" /></template></Button></Tooltip>
      <Tooltip title="编辑书签"><Button type="text" size="small" aria-label="编辑书签" :disabled="editDisabled('edit')" @click="edit('edit')"><template #icon><Pencil :size="15" /></template></Button></Tooltip>
      <Tooltip title="移动书签"><Button type="text" size="small" aria-label="移动书签" :disabled="editDisabled('move')" @click="edit('move')"><template #icon><Move :size="15" /></template></Button></Tooltip>
      <Tooltip title="删除书签"><Button type="text" size="small" danger aria-label="删除书签" :disabled="editDisabled('delete')" @click="edit('delete')"><template #icon><Trash2 :size="15" /></template></Button></Tooltip>
    </nav>
    <div ref="body" class="pdf-outline-body">
      <Tree v-if="treeData.length" ref="tree" :tree-data="treeData" :expanded-keys="expanded" :selected-keys="shownSelection ? [shownSelection] : []" :height="height"
        block-node virtual aria-label="PDF 书签" @expand="expand" @select="select" />
      <Empty v-else description="此 PDF 没有目录" />
    </div>
  </aside>
</template>

<style scoped>
.pdf-outline { display: flex; flex-direction: column; flex: 0 0 clamp(154px, 21vw, 240px); width: clamp(154px, 21vw, 240px); min-height: 0; background: v-bind('token.colorBgContainer'); border-inline-end: 1px solid v-bind('token.colorBorderSecondary'); }
.pdf-outline-header { display: flex; flex: none; height: 34px; align-items: center; justify-content: space-between; padding-inline: 10px 6px; border-block-end: 1px solid v-bind('token.colorBorderSecondary'); color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.pdf-outline-actions { display: flex; flex: none; align-items: center; justify-content: space-around; min-height: 28px; border-block-end: 1px solid v-bind('token.colorBorderSecondary'); }
.pdf-outline-body { flex: 1 1 auto; min-height: 0; overflow: hidden; }
.pdf-outline-body :deep(.ant-tree-node-content-wrapper) { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
</style>
