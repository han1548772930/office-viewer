<script setup lang="ts">
import { Alert, Button, Empty, Flex, Modal, Pagination, theme } from 'antdv-next'
import { ArrowRight, Check, LocateFixed, Undo2 } from 'lucide-vue-next'
import { computed, ref, watch } from 'vue'
import type { WorkbookRevisionAction, WorkbookRevisionCell, WorkbookRevisionRow } from '../../features/sheet-protection/workbook-revision-review'

const props = defineProps<{ open: boolean; rows: readonly WorkbookRevisionRow[]; error?: string }>()
const emit = defineEmits<{
  'update:open': [value: boolean]; closed: []
  locate: [row: WorkbookRevisionRow, side: 'destination' | 'source']; review: [row: WorkbookRevisionRow, action: WorkbookRevisionAction]
}>()
const { token } = theme.useToken()
const pageSize = 24
const page = ref(1)
const visibleRows = computed(() => props.rows.slice((page.value - 1) * pageSize, page.value * pageSize))
watch(() => props.open, open => { if (open) page.value = 1 })
watch(() => props.rows.length, length => { page.value = Math.min(page.value, Math.ceil(length / pageSize) || 1) })
const descriptions: Readonly<Record<string, string>> = {
  rcc: '单元格', rrc: '行列变更', rm: '移动单元格', rcv: '视图', rsnm: '工作表更名', ris: '插入工作表',
  rfmt: '格式', raf: '自动格式', rdn: '定义名称', rcmt: '批注', rqt: '查询字段',
}
const styleNames: Record<string, string> = {
  'font.family': '字体', 'font.size': '字号', 'font.bold': '加粗', 'font.italic': '倾斜', 'font.underline': '下划线',
  'font.strike': '删除线', 'font.color': '字体颜色', 'font.script': '上下标', fill: '填充颜色', patternFill: '图案填充',
  'patternFill.pattern': '图案类型', 'patternFill.foreground': '图案前景色', 'patternFill.background': '图案背景色',
  numberFormat: '数字格式', horizontal: '水平对齐', vertical: '垂直对齐', wrap: '自动换行', wrapStrategy: '换行策略',
  border: '边框', rotation: '旋转角度', rotationVertical: '竖排', indent: '缩进', shrinkToFit: '缩小字体填充',
  'protection.locked': '锁定', 'protection.hidden': '隐藏公式',
}
const borderLabels = {
  top: '上边框', right: '右边框', bottom: '下边框', left: '左边框', diagonal: '对角线', diagonalDown: '向下斜线', diagonalUp: '向上斜线',
  topLeftBottomCenter: '左上至下中', topLeftMiddleRight: '左上至右中', middleLeftTopRight: '左中至右上', bottomCenterTopRight: '下中至右上',
}
for (const [side, label] of Object.entries(borderLabels)) {
  styleNames[`border.${side}.style`] = `${label}线型`
  styleNames[`border.${side}.color`] = `${label}颜色`
}
const axisDescriptions = { insertRow: '插入行', deleteRow: '删除行', insertCol: '插入列', deleteCol: '删除列' } as const
function cellText(cell?: WorkbookRevisionCell): string {
  if (!cell) return '无法显示'
  return cell.formula ?? (cell.value !== null ? String(cell.value) : '空白')
}
function revisionDescription(row: WorkbookRevisionRow): string {
  if (row.rowColumn) return axisDescriptions[row.rowColumn.action]
  if (row.cellStyles) return '单元格格式变更'
  return descriptions[row.kind] ?? row.kind
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="工作簿修订" width="min(620px, 95vw)" :footer="null" destroy-on-hidden
    @cancel="emit('update:open', false)">
    <Alert v-if="error" type="error" :message="error" show-icon />
    <Empty v-if="!rows.length" description="没有可查看的修订" />
    <ul v-else class="revision-list" :style="{ '--office-revision-border': token.colorBorderSecondary, '--office-revision-secondary': token.colorTextSecondary }">
      <li v-for="row in visibleRows" :key="`${row.logId}:${row.revisionId}`" class="revision-row">
        <Flex align="baseline" wrap="wrap" gap="small">
          <strong>{{ [row.sheetName, revisionDescription(row), row.address].filter(Boolean).join(' · ') }}</strong>
          <span class="revision-details">{{ [row.author, row.dateTime].filter(Boolean).join(' · ') }}</span>
        </Flex>
        <Flex v-if="row.before || row.after || row.sheetRename || row.cellMove" class="revision-values" align="center" gap="small">
          <span>{{ row.cellMove ? [row.sourceSheetName, row.cellMove.sourceAddress].filter(Boolean).join(' · ') : row.sheetRename?.previousName ?? cellText(row.before) }}</span>
          <ArrowRight :size="14" aria-hidden="true" /><span>{{ row.cellMove ? [row.sheetName, row.address].filter(Boolean).join(' · ') : row.sheetRename?.currentName ?? cellText(row.after) }}</span>
        </Flex>
        <template v-if="row.cellStyles">
          <span v-if="!row.styleChanges" class="revision-details">缺少原始样式，无法比较格式</span>
          <span v-else-if="!row.styleChanges.length" class="revision-details">已识别的格式相同</span>
          <Flex v-for="change in row.styleChanges" :key="change.property" class="revision-values revision-style" align="center" gap="small">
            <span class="revision-details">{{ styleNames[change.property] ?? change.property }}</span>
            <span>{{ change.before }}</span><ArrowRight :size="14" aria-hidden="true" /><span>{{ change.after }}</span>
          </Flex>
        </template>
        <Flex wrap="wrap" gap="small" align="center">
          <Button v-if="row.canLocateSource" size="small" @click="emit('locate', row, 'source')">
            <template #icon><LocateFixed :size="14" /></template>定位来源
          </Button>
          <Button v-if="row.canLocate" size="small" @click="emit('locate', row, 'destination')">
            <template #icon><LocateFixed :size="14" /></template>{{ row.cellMove ? '定位目标' : '定位' }}
          </Button>
          <span v-if="row.reviewed" class="revision-details">{{ row.reviewed === 'accept' ? '已审阅' : '已拒绝' }}</span>
          <Button v-if="row.canAccept" size="small" @click="emit('review', row, 'accept')">
            <template #icon><Check :size="14" /></template>接受
          </Button>
          <Button v-if="row.canReject" size="small" @click="emit('review', row, 'reject')">
            <template #icon><Undo2 :size="14" /></template>拒绝
          </Button>
        </Flex>
      </li>
    </ul>
    <Pagination v-if="rows.length > pageSize" v-model:current="page" :total="rows.length" :page-size="pageSize"
      :show-size-changer="false" size="small" />
  </Modal>
</template>

<style scoped>
.revision-list { list-style: none; margin: 0; padding: 0; max-block-size: 60vh; overflow: auto; }
.revision-row { display: grid; gap: 6px; padding: 9px 0; border-block-end: 1px solid var(--office-revision-border); }
.revision-row strong, .revision-values span { min-inline-size: 0; overflow-wrap: anywhere; white-space: pre-wrap; }
.revision-details { color: var(--office-revision-secondary); overflow-wrap: anywhere; }
.revision-values svg { flex-shrink: 0; }
</style>
