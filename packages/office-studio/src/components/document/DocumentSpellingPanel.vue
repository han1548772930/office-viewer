<script setup lang="ts">
import { DocHostKind, DocNoteKind } from '../../domain/document-kinds'
import { Alert, Button, Drawer, Form, FormItem, Input, Select, Space, Spin, Switch, Tag, theme } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import DocumentSpellingDictionary from './DocumentSpellingDictionary.vue'
import type { DocumentSpellingPersonalEntry } from '../../features/document/spelling/document-spelling-personal-dictionary'
import { BUNDLED_DOCUMENT_SPELLING_LANGUAGES } from '../../features/document/spelling/document-spelling-dictionaries'
import { DOCUMENT_GRAMMAR_LANGUAGES } from '../../features/document/spelling/document-grammar-protocol'
import { validDocumentProofingReplacement, type DocumentSpellingIssue, type DocumentSpellingOptions } from '../../features/document/spelling/document-spelling-model'
import type { DocumentSpellingState } from '../../features/document/spelling/document-spelling-session'

const props = defineProps<{ open: boolean; state: DocumentSpellingState; issue?: DocumentSpellingIssue; suggestions: readonly string[]; suggestionsLoading: boolean; canReplace: boolean; error?: string; dictionaryBusy?: boolean; dictionaryNotice?: string }>()
const emit = defineEmits<{ 'update:open': [value: boolean]; select: [id: string]; ignore: [id: string, all: boolean];
  replace: [id: string, value: string]; configure: [options: Partial<DocumentSpellingOptions>]; refresh: []; setLanguage: [id: string, language: string];
  addIssueToDictionary: [id: string]; addDictionaryWord: [entry: DocumentSpellingPersonalEntry]; removeDictionaryWord: [entry: DocumentSpellingPersonalEntry];
  importDictionary: [file: File, language: string] }>()
const { token } = theme.useToken()
const replacement = ref(''), dictionaryOpen = ref(false)
watch(() => props.open, visible => { if (!visible) dictionaryOpen.value = false })
const current = computed(() => props.state.issues.findIndex(item => item.id === props.issue?.id))
const languages = computed(() => Array.from(new Set([...BUNDLED_DOCUMENT_SPELLING_LANGUAGES, ...DOCUMENT_GRAMMAR_LANGUAGES, ...props.state.availableLanguages, props.state.options.defaultLanguage, ...props.state.missingLanguages]))
  .filter(language => language !== 'und').map(value => ({ value, label: languageName(value) })))
function languageName(value: string): string {
  if (value === 'und') return '未指定语言'
  try { return new Intl.DisplayNames(['zh-CN'], { type: 'language' }).of(value) ?? value } catch { return value }
}
function issueArea(word: DocumentSpellingIssue): string {
  const host = word.host
  if (!host) return '正文'
  if (host.kind === DocHostKind.Story) return host.story.toLowerCase().includes('header') ? '页眉' : '页脚'
  const area = host.noteKind === DocNoteKind.Footnote ? '脚注' : '尾注'
  return host.kind === DocHostKind.NoteDecoration ? `${area}分隔内容` : area
}
function selectLanguage(value: unknown): void { if (typeof value === 'string') emit('configure', { defaultLanguage: value }) }
function setWordLanguage(value: unknown): void { if (props.issue && typeof value === 'string' && value !== props.issue.language) emit('setLanguage', props.issue.id, value) }
function navigate(direction: -1 | 1): void {
  const list = props.state.issues
  if (!list.length) return
  const index = current.value < 0 ? (direction === 1 ? 0 : list.length - 1) : (current.value + direction + list.length) % list.length
  emit('select', list[index]!.id)
}
watch(() => props.issue?.id, () => { replacement.value = props.issue?.word ?? '' }, { immediate: true })
watch(() => props.suggestions, values => { if (values.length && replacement.value === props.issue?.word) replacement.value = values[0]! })
function apply(): void { if (props.issue && props.canReplace && validDocumentProofingReplacement(props.issue, replacement.value)) emit('replace', props.issue.id, replacement.value) }
</script>

<template>
  <Drawer :open="open" title="拼写与语法" :size="390" :mask="false" destroy-on-hidden @close="emit('update:open', false)">
    <Form layout="vertical" :model="state.options" class="document-spelling-settings">
      <FormItem label="键入时检查"><Switch :checked="state.options.enabled" @update:checked="value => emit('configure', { enabled: value === true })" /></FormItem>
      <FormItem label="检查语法与文风" extra="支持美式、英式、加拿大、澳大利亚和印度英语。"><Switch :checked="state.options.grammarEnabled !== false" :disabled="!state.options.enabled" @update:checked="value => emit('configure', { grammarEnabled: value === true })" /></FormItem>
      <FormItem label="默认校对语言" extra="用于没有指定校对语言的文本。">
        <Select :value="state.options.defaultLanguage" :options="languages" show-search option-filter-prop="label" @update:value="selectLanguage" />
      </FormItem>
      <FormItem label="忽略全大写词"><Switch :checked="state.options.ignoreUppercase" @update:checked="value => emit('configure', { ignoreUppercase: value === true })" /></FormItem>
      <FormItem label="忽略含数字的词"><Switch :checked="state.options.ignoreDigits" @update:checked="value => emit('configure', { ignoreDigits: value === true })" /></FormItem>
    </Form>
    <Space direction="vertical" :size="12" class="document-spelling-content" aria-live="polite">
      <Alert v-if="error || state.error" type="error" :message="error || state.error" show-icon />
      <Alert v-if="state.missingLanguages.length" type="warning" :message="'未安装词典：' + state.missingLanguages.map(languageName).join('、')" show-icon />
      <Alert v-for="entry in state.failedLanguages" :key="entry.language" type="error" :message="languageName(entry.language) + '：' + entry.message" show-icon />
      <Alert v-if="state.grammar.unsupportedLanguages.length" type="warning" :message="'以下语言尚未完成语法检查：' + state.grammar.unsupportedLanguages.map(languageName).join('、')" show-icon />
      <Alert v-for="entry in state.grammar.failedLanguages" :key="'grammar:' + entry.language" type="error" :message="languageName(entry.language) + '语法检查：' + entry.message" show-icon />
      <Alert v-if="state.grammar.skippedSegments" type="warning" :message="state.grammar.skippedSegments + ' 个文本片段因长度限制或检查失败尚未完成语法检查。'" show-icon />
      <Space wrap>
        <Button :disabled="!state.options.enabled || state.status === 'checking'" @click="emit('refresh')">重新检查</Button>
        <Button :disabled="!state.issues.length" @click="navigate(-1)">上一处</Button>
        <Button :disabled="!state.issues.length" @click="navigate(1)">下一处</Button>
      </Space>
      <Button :aria-expanded="dictionaryOpen" @click="dictionaryOpen = !dictionaryOpen">管理个人词典</Button>
      <Alert v-if="dictionaryNotice" type="success" :message="dictionaryNotice" show-icon />
      <DocumentSpellingDictionary v-if="open && dictionaryOpen" :dictionary="state.personalDictionary" :languages="languages" :busy="dictionaryBusy"
        @add="entry => emit('addDictionaryWord', entry)" @remove="entry => emit('removeDictionaryWord', entry)"
        @import="(file, language) => emit('importDictionary', file, language)" />
      <Space v-if="state.status === 'checking'"><Spin size="small" /> 正在检查拼写与语法</Space>
      <div v-else-if="state.status === 'disabled'">校对检查已关闭。</div>
      <div v-else-if="state.status === 'ready' && !state.issues.length && !state.missingLanguages.length && !state.failedLanguages.length && !state.grammar.unsupportedLanguages.length && !state.grammar.failedLanguages.length && !state.grammar.skippedSegments && !state.truncated">{{ state.options.grammarEnabled === false ? '未发现拼写问题。' : '已检查的文本未发现拼写或语法问题。' }}</div>
      <Alert v-if="state.truncated" type="info" message="检查结果达到当前容量限制。处理这些标记后请继续检查，其余内容尚未完成校对。" />
      <template v-if="issue">
        <div class="document-spelling-current" :style="{ color: token.colorText }">
          <strong>{{ issue.word || '插入位置' }}</strong><Tag>{{ issue.kind === 'grammar' ? '语法与文风' : '拼写' }}</Tag><Tag>{{ languageName(issue.language) }}</Tag><Tag>{{ issueArea(issue) }}</Tag><span>{{ current + 1 }} / {{ state.issues.length }}</span>
        </div>
        <Alert v-if="issue.message" type="info" :message="issue.message" />
        <Space v-if="suggestionsLoading"><Spin size="small" /> 正在查找建议</Space>
        <Space v-else-if="suggestions.length" wrap>
          <Button v-for="sample in suggestions" :key="sample" size="small" :type="replacement === sample ? 'primary' : 'default'" :disabled="!canReplace" @click="replacement = sample">{{ sample === '' ? '删除' : sample }}</Button>
        </Space>
        <div v-else>此处没有替换建议。</div>
        <Form :model="{ replacement }" layout="vertical" @finish="apply">
          <FormItem label="当前文本的校对语言">
            <Select :value="issue.language" :options="languages" :disabled="!canReplace || issue.start === issue.end" show-search option-filter-prop="label" @update:value="setWordLanguage" />
          </FormItem>
          <FormItem label="替换为" name="replacement">
            <Input v-model:value="replacement" :disabled="!canReplace" :maxlength="issue.kind === 'grammar' ? 4096 : 160" spellcheck="false" />
          </FormItem>
          <Space wrap>
            <Button type="primary" html-type="submit" :disabled="!canReplace || replacement === issue.word || !validDocumentProofingReplacement(issue, replacement)">替换</Button>
            <Button @click="emit('ignore', issue.id, false)">忽略</Button>
            <Button @click="emit('ignore', issue.id, true)">{{ issue.kind === 'grammar' ? '忽略此语法规则' : '全部忽略' }}</Button>
            <Button v-if="issue.kind !== 'grammar'" :disabled="!state.personalDictionary.available || dictionaryBusy" @click="emit('addIssueToDictionary', issue.id)">加入个人词典</Button>
          </Space>
        </Form>
      </template>
    </Space>
  </Drawer>
</template>

<style scoped>
.document-spelling-settings { display: grid; grid-template-columns: 1fr 1fr; column-gap: 12px; }
.document-spelling-settings > :nth-child(3) { grid-row: 2; grid-column: 1 / -1; }
.document-spelling-content { width: 100%; }
.document-spelling-current { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; overflow-wrap: anywhere; }
</style>
