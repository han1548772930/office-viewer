<script setup lang="ts">
import { Alert, Button, Card, Form, FormItem, Input, Pagination, Select, Space, Tag, Upload } from 'antdv-next'
import { computed, reactive, ref, watch } from 'vue'
import { DOCUMENT_SPELLING_ALL_LANGUAGES, type DocumentSpellingPersonalDictionaryView, type DocumentSpellingPersonalEntry } from '../../features/document/spelling/document-spelling-personal-dictionary'

const props = defineProps<{ dictionary: DocumentSpellingPersonalDictionaryView; languages: readonly { value: string; label: string }[]; busy?: boolean }>()
const emit = defineEmits<{ add: [entry: DocumentSpellingPersonalEntry]; remove: [entry: DocumentSpellingPersonalEntry]; import: [file: File, language: string] }>()
const draft = reactive({ word: '', language: DOCUMENT_SPELLING_ALL_LANGUAGES as string }), filter = ref(''), page = ref(1)
const pageSize = 12
const disabled = computed(() => props.busy || !props.dictionary.available)
const languages = computed(() => [{ value: DOCUMENT_SPELLING_ALL_LANGUAGES, label: '所有语言' }, ...props.languages])
const selected = computed(() => {
  const query = filter.value.trim().normalize('NFC').toLowerCase()
  return query ? props.dictionary.entries.filter(entry => entry.word.toLowerCase().includes(query)) : props.dictionary.entries
})
const visible = computed(() => selected.value.slice((page.value - 1) * pageSize, page.value * pageSize))
watch(filter, () => { page.value = 1 })
watch(() => selected.value.length, total => { page.value = Math.min(page.value, Math.max(1, Math.ceil(total / pageSize))) })
function languageName(language: string): string { return languages.value.find(item => item.value === language)?.label ?? language }
function setLanguage(value: unknown): void { if (typeof value === 'string') draft.language = value }
function add(): void { if (!disabled.value && draft.word.trim()) emit('add', { ...draft }) }
function choose(file: File): false { if (!disabled.value) emit('import', file, draft.language); return false }
</script>

<template>
  <Card title="个人词典" size="small" class="document-spelling-dictionary">
    <Alert v-if="dictionary.error" type="error" :message="dictionary.error" show-icon />
    <Form :model="draft" layout="vertical" @finish="add">
      <FormItem label="添加与导入语言">
        <Select :value="draft.language" :options="languages" :disabled="disabled" show-search option-filter-prop="label" @update:value="setLanguage" />
      </FormItem>
      <FormItem label="个人词条" name="word">
        <Input v-model:value="draft.word" :disabled="disabled" :maxlength="80" spellcheck="false" />
      </FormItem>
      <Space wrap>
        <Button html-type="submit" :disabled="disabled || !draft.word.trim()">保存词条</Button>
        <Upload accept=".txt,.dic" :show-upload-list="false" :before-upload="choose" :disabled="disabled">
          <Button :loading="busy" :disabled="disabled">导入词条文件</Button>
        </Upload>
      </Space>
    </Form>
    <p>支持每行一个词的 .txt 或 .dic，UTF-8 或带 BOM 的 UTF-16。词条区分大小写。</p>
    <Form :model="{ filter }" layout="vertical" class="document-spelling-dictionary-search">
      <FormItem label="查找个人词条" name="filter"><Input v-model:value="filter" allow-clear /></FormItem>
    </Form>
    <div v-if="dictionary.available && !visible.length">{{ filter.trim() ? '没有匹配的词条。' : '个人词典为空。' }}</div>
    <ul v-if="visible.length" class="document-spelling-dictionary-list">
      <li v-for="entry in visible" :key="JSON.stringify([entry.language, entry.word])">
        <span>{{ entry.word }} <Tag>{{ languageName(entry.language) }}</Tag></span>
        <Button type="text" size="small" :aria-label="`删除词条 ${entry.word}（${languageName(entry.language)}）`" :disabled="disabled" @click="emit('remove', entry)">删除</Button>
      </li>
    </ul>
    <Pagination v-if="selected.length > pageSize" v-model:current="page" :page-size="pageSize" :total="selected.length" :show-size-changer="false" size="small" />
  </Card>
</template>

<style scoped>
.document-spelling-dictionary { width: 100%; }
.document-spelling-dictionary p { margin-block: 12px; }
.document-spelling-dictionary-list { margin: 0 0 8px; padding: 0; list-style: none; }
.document-spelling-dictionary-list li { display: flex; align-items: center; justify-content: space-between; gap: 4px; overflow-wrap: anywhere; }
</style>
