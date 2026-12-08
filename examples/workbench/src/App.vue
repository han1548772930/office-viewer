<script setup lang="ts">
import { Alert, Button, ConfigProvider, Form, FormItem, Input, Layout, Modal, Result, Tooltip, Upload } from 'antdv-next'
import { UsersRound } from 'lucide-vue-next'
import { computed, onMounted, onUnmounted, provide, ref, watch } from 'vue'
import { useI18n } from 'vue-i18n'
import { DocumentWorkbench, ExcelWorkbench, OfficeServerPanel, useOfficePresence, useOfficeServerViewBlocked, getAntdvLocale, OfficeDirectionKey, OfficeLocaleKey, OfficeRegionKey, OfficeTranslatorKey, WorkbenchDisplayKey, type OfficeLocale } from '@office-studio/office-studio'
import { useDisplayPreferences } from './display-preferences'
import WorkspaceHeader, { type WorkspaceHeaderAction } from './WorkspaceHeader.vue'
import WorkspaceFeedback from './WorkspaceFeedback.vue'
import WorkspaceDiagnostics from './WorkspaceDiagnostics.vue'
import { useWorkspaceController } from './useWorkspaceController'
import type { FileAction } from './workspace-file-operations'
import type { OfficeServerPlugin } from '@office-studio/office-studio'
import { workspaceUnitRoute } from './workspace-unit-route'
import { WorkbenchThemeKey } from '@office-studio/office-studio'

const {
  editor, studio, workspaceActive, notice, activeFileName, workbookKey, documentApi, modified,
  exportTask, diagnosticsOpen, renameOpen, renameValue, renameError, pendingNewKind,
  files, showNotice, undoContent, redoContent, cancelImport, switchWorkspace, requestNew, createNew,
  requestRename, renameFile, onExcelChange, onDocumentChange, saveWorkbook,
  saveDocument, onDragOver, onDrop,
} = useWorkspaceController()

interface WorkbenchHandle { save: () => void; focus?: () => void }
const workbookRef = ref<WorkbenchHandle | null>(null)
const documentRef = ref<WorkbenchHandle | null>(null)
const serviceOpen = ref(false)
const requestedUnit = ref<ReturnType<typeof workspaceUnitRoute>>()
try { requestedUnit.value = workspaceUnitRoute(window.location.href); serviceOpen.value = !!requestedUnit.value }
catch (error) { showNotice('error', error instanceof Error ? error.message : '在线文档链接无效。') }
function serviceConnection(plugin?: OfficeServerPlugin): void {
  if (!plugin) { studio.oleOptions.attachmentIo = undefined; return }
  const user = studio.currentUserId
  const assertUser = () => { if (studio.isDisposed || studio.currentUserId !== user) throw new Error('附件读取的登录用户已变化。') }
  studio.oleOptions.attachmentIo = {
    read: async (reference, signal) => { assertUser(); const bytes = await plugin.client.readMedia(reference, { signal }); assertUser(); return bytes },
    upload: async (file, unitId, signal) => { assertUser(); const reference = await plugin.client.uploadMedia(file, unitId, { signal }); assertUser(); return reference },
  }
}
const currentUnitId = computed(() => (editor.state.activeKind === 'workbook' ? editor.state.workbook.id : editor.state.document.id) ?? '')
const { members: presenceMembers, cursors: remoteCursors } = useOfficePresence(studio, () => currentUnitId.value)
const viewBlocked = useOfficeServerViewBlocked(studio, () => currentUnitId.value)
const presenceLabel = computed(() => '在线协作者 ' + new Set(presenceMembers.value.map(member => member.userId)).size + ' 人')
const { locale, t, te } = useI18n()
const { p: preferences, display, reset, setAccent, setDarkMode } = useDisplayPreferences(localStorage, studio.workbenchTheme)
const workbenchTheme = studio.workbenchTheme.config
provide(WorkbenchThemeKey, studio.workbenchTheme.currentTheme)
const themeAccent = studio.workbenchTheme.accent
const regional = studio.regionalSettings
regional.setLocale(locale.value)
regional.setDirection(preferences.value.direction)
function setLanguage(value: OfficeLocale) {
  regional.setLocale(value)
  regional.setDirection(undefined)
}
function setRegion(value: OfficeLocale | 'auto') {
  if (value === 'auto') regional.followLanguage()
  else regional.setRegion(value)
}
setRegion(preferences.value.region)
watch(regional.regionPreference, value => { preferences.value.region = value }, { flush: 'sync' })
watch(regional.locale, value => { locale.value = value }, { flush: 'sync' })
watch(regional.directionPreference, value => { preferences.value.direction = value }, { flush: 'sync' })
const ribbonVariant = computed(() => preferences.value.ribbon)
const direction = regional.direction
const componentLocale = computed(() => getAntdvLocale(regional.locale.value))
watch(direction, value => { document.documentElement.dir = value }, { immediate: true })
function resetPreferences() { setLanguage('zh-CN'); regional.followLanguage(); reset() }
const importTrigger = ref<{ $el: HTMLElement } | null>(null)
function requestImport(): void { importTrigger.value?.$el.click() }
function importSelectedFile(file: File): false { void files.importFile(file); return false }
provide(OfficeLocaleKey, regional.locale)
provide(OfficeDirectionKey, direction)
provide(OfficeRegionKey, regional.region)
provide(WorkbenchDisplayKey, display)
provide(OfficeTranslatorKey, (key, fallback) => {
  const normalized = key.replace(/^(sheet|doc|core)\./, '')
  return te(key) ? t(key) : te(normalized) ? t(normalized) : fallback
})
watch(locale, value => {
  localStorage.setItem('office-studio.locale', value)
  document.documentElement.lang = value
}, { flush: 'sync', immediate: true })
let requestedAction: FileAction = 'save'

function requestExport(action: FileAction = 'save'): void {
  if (exportTask.value) return
  const workbench = editor.state.activeKind === 'workbook' ? workbookRef.value : documentRef.value
  requestedAction = action
  try {
    if (workbench?.save) workbench.save()
    else void files.exportFile(action)
  } finally { requestedAction = 'save' }
}

function onHeaderAction(action: WorkspaceHeaderAction): void {
  if (action === 'new-workbook') requestNew('workbook')
  else if (action === 'new-document') requestNew('document')
  else if (action === 'open') requestImport()
  else if (action === 'save' || action === 'export' || action === 'export-pdf') requestExport(action)
  else if (action === 'rename') requestRename()
  else if (action === 'diagnostics') diagnosticsOpen.value = true
  else if (action === 'service') serviceOpen.value = true
  else if (action === 'cancel-import') cancelImport()
  else if (action === 'cancel-export') files.cancelExport()
}

function onGlobalKeydown(event: KeyboardEvent): void {
  if (!workspaceActive.value) return
  if (document.querySelector('[data-office-embedded-editor]')) return
  if (event.defaultPrevented || event.isComposing || event.altKey || !(event.ctrlKey || event.metaKey)) return
  const key = event.key.toLowerCase()
  const target = event.target
  if (target instanceof HTMLElement && target.closest('[role="dialog"], .ant-modal')) return
  if (key === 'o') { event.preventDefault(); requestImport(); return }
  if (key === 's') { event.preventDefault(); requestExport(); return }
  if (target instanceof HTMLElement && (target.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName))) return
  if (key === 'z' && !event.shiftKey) { event.preventDefault(); undoContent() }
  else if (key === 'y' || (key === 'z' && event.shiftKey)) { event.preventDefault(); redoContent() }
}

onMounted(() => window.addEventListener('keydown', onGlobalKeydown))
onUnmounted(() => window.removeEventListener('keydown', onGlobalKeydown))
</script>

<template>
  <ConfigProvider :locale="componentLocale" :direction="direction" :theme="workbenchTheme">
  <Layout v-if="workspaceActive" class="app-shell" @dragover="onDragOver" @drop="onDrop">
    <WorkspaceHeader
      :active-kind="editor.state.activeKind" :file-name="activeFileName" :modified="modified"
      :parser-status="editor.state.parserStatus" :parser-message="editor.state.parserMessage"
      :export-task="exportTask" :diagnostic-count="editor.state.diagnostics.length" :locale="locale as OfficeLocale"
      :ribbon-variant="ribbonVariant" :direction="direction" :dark="preferences.dark" :accent="themeAccent" :region="preferences.region" :chrome="preferences.chrome" :zoom="preferences.zoom"
      @ribbon="preferences.ribbon = $event" @direction="regional.setDirection($event)" @dark="setDarkMode" @accent="setAccent" @region="setRegion" @chrome="preferences.chrome = $event" @zoom="preferences.zoom = $event" @reset="resetPreferences"
      @action="onHeaderAction" @switch="switchWorkspace" @locale="setLanguage"
    >
      <template #collaboration>
        <Tooltip v-if="presenceMembers.length" :title="presenceLabel">
          <Button type="text" :aria-label="presenceLabel" @click="serviceOpen = true"><UsersRound :size="16" /></Button>
        </Tooltip>
      </template>
    </WorkspaceHeader>
    <Upload class="file-picker-host" :styles="{ root: { display: 'none' } }" aria-hidden="true" accept=".doc,.docx,.odt,.xls,.xlsx,.xlsb,.ods,.csv,.tsv,.xml,.office.json" :show-upload-list="false" :before-upload="importSelectedFile"><Button ref="importTrigger" class="file-picker-trigger" aria-hidden="true" tabindex="-1" /></Upload>

    <main :id="editor.state.activeKind === 'workbook' ? 'workbook-workspace' : 'document-workspace'" class="workspace" role="tabpanel" :aria-labelledby="editor.state.activeKind === 'workbook' ? 'workbook-tab' : 'document-tab'" :aria-label="editor.state.activeKind === 'workbook' ? t('workspace.workbook-area') : t('workspace.document-area')">
      <WorkspaceFeedback :parser-status="editor.state.parserStatus" :parser-message="editor.state.parserMessage" :notice="notice" @cancel-import="cancelImport" @dismiss-parser-error="editor.state.parserStatus = 'idle'" />
      <Result v-if="viewBlocked" status="403" title="查看权限已失效">
        <template #extra><Button @click="serviceOpen = true">打开协作与版本</Button></template>
      </Result>
      <KeepAlive v-else :max="2">
        <ExcelWorkbench
          v-if="editor.state.activeKind === 'workbook'" :key="workbookKey" ref="workbookRef"
          :studio-workbook-model="editor.state.workbook" :remote-presence="remoteCursors" :ribbon-variant="ribbonVariant" :studio="studio" :show-header="false" :can-undo="editor.canUndo" :can-redo="editor.canRedo" class="workbench"
          @update:model-value="onExcelChange" @import="files.importFile" @save="(view) => saveWorkbook(view, requestedAction)" @export="(view) => saveWorkbook(view, 'export')"
          @undo="undoContent('workbook', $event?.workbookId)" @redo="redoContent('workbook', $event?.workbookId)" @notify="(payload) => showNotice(payload.type, payload.message)"
        />
        <DocumentWorkbench
          v-else :key="'document:' + editor.state.document.id" ref="documentRef"
          :model-value="editor.state.document" :remote-presence="remoteCursors" :ribbon-variant="ribbonVariant" :file-name="editor.state.document.name" :document-api="documentApi" :studio="studio" :show-header="false"
          :permission-user-id="studio.currentUserId" :permission-admin-user-id="studio.permissionAdminUserId"
          :can-undo="editor.canUndo" :can-redo="editor.canRedo" class="workbench"
          @update:model-value="onDocumentChange" @import-file="files.importFile" @save="(payload) => saveDocument(payload, requestedAction)"
          @undo="undoContent('document', $event)" @redo="redoContent('document', $event)" @notify="(message) => showNotice('info', message)"
        />
      </KeepAlive>
    </main>

    <Modal v-model:open="renameOpen" :title="t('workspace.rename-title')" :ok-text="t('workspace.confirm')" :cancel-text="t('workspace.cancel')" @ok="renameFile">
      <Form :model="{ name: renameValue }" layout="vertical" @finish="renameFile">
        <FormItem name="name" :label="t('workspace.file-name')" :validate-status="renameError ? 'error' : undefined">
          <Input v-model:value="renameValue" :aria-label="t('workspace.file-name')" :aria-invalid="!!renameError" :aria-describedby="renameError ? 'workspace-rename-error' : undefined" :maxlength="255" />
        </FormItem>
        <Alert v-if="renameError" id="workspace-rename-error" type="error" :message="renameError" show-icon />
      </Form>
    </Modal>
    <OfficeServerPanel v-model:open="serviceOpen" :studio="studio" :unit-id="currentUnitId" :requested-unit-id="requestedUnit?.unitId"
      :requested-unit-type="requestedUnit?.type" @connection="serviceConnection" />
    <Modal :open="pendingNewKind !== null" :title="pendingNewKind === 'workbook' ? t('workspace.new-workbook') : t('workspace.new-document')" :ok-text="t('workspace.continue-create')" :cancel-text="t('workspace.return-editing')" @ok="pendingNewKind && createNew(pendingNewKind)" @cancel="pendingNewKind = null">
      <p>{{ t('workspace.pending-new', { kind: t(pendingNewKind === 'workbook' ? 'workspace.pending-workbook' : 'workspace.pending-document') }) }}</p>
    </Modal>
    <Modal v-model:open="diagnosticsOpen" :title="t('workspace.diagnostics-title')" :footer="null">
      <WorkspaceDiagnostics :diagnostics="editor.state.diagnostics" />
    </Modal>
  </Layout>
  </ConfigProvider>
</template>
