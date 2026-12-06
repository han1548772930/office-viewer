<script setup lang="ts">
import { Alert, Avatar, Button, Empty, Form, FormItem, Input, Listy, Pagination, Space, Tag, theme } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import type { OfficeServerPlugin } from '../office-server-plugin'
import { officePresenceColor } from '../office-presence-style'
const props = defineProps<{ plugin: OfficeServerPlugin; unitId: string }>()
const { token } = theme.useToken()
const query = ref(''), page = ref(1)
const state = computed(() => props.plugin.state.directories[props.unitId])
const online = computed(() => new Set(props.plugin.state.presence[props.unitId]?.map(member => member.userId) ?? []))
const matches = computed(() => {
  const term = query.value.trim().toLocaleLowerCase()
  return (state.value?.members ?? []).filter(member => !term || (member.displayName + ' ' + member.userId).toLocaleLowerCase().includes(term))
})
const visible = computed(() => matches.value.slice((page.value - 1) * 10, page.value * 10))
watch(() => [query.value, props.plugin, props.unitId], () => { page.value = 1 })
watch(() => matches.value.length, length => { page.value = Math.min(page.value, Math.max(1, Math.ceil(length / 10))) })
function refresh(): void { void props.plugin.members(props.unitId).refresh().catch(() => {}) }
</script>
<template>
  <section aria-label="文档成员目录">
    <Alert v-if="state?.error" type="error" :message="state.error" show-icon />
    <Form layout="vertical"><FormItem label="查找文档成员"><Input v-model:value="query" allow-clear placeholder="名称或用户标识" /></FormItem></Form>
    <Button size="small" :loading="state?.loading" @click="refresh">刷新成员</Button>
    <Listy v-if="visible.length" :items="visible" row-key="userId" :row-hoverable="false">
      <template #itemRender="member">
        <Space wrap>
          <Avatar size="small" :style="{ backgroundColor: officePresenceColor(member.userId), color: token.colorWhite }">{{ Array.from(member.displayName)[0] }}</Avatar>
          <span>{{ member.displayName }}</span><Tag>{{ member.userId === plugin.studio.currentUserId ? '我' : online.has(member.userId) ? '在线' : '离线' }}</Tag>
          <Tag v-if="member.external">外部用户</Tag>
        </Space>
      </template>
    </Listy>
    <Empty v-else-if="state?.ready" description="没有匹配的成员" :image="Empty.PRESENTED_IMAGE_SIMPLE" />
    <Pagination v-if="matches.length > 10" v-model:current="page" :total="matches.length" :page-size="10" :show-size-changer="false" />
  </section>
</template>
