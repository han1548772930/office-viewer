<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, InputNumber, Modal, Progress } from 'antdv-next'
import type { GoalSeekAction, GoalSeekProgress } from '../../compute/goal-seek-protocol.ts'
import type { GoalSeekForm, GoalSeekPicker, SheetGoalSeekRequest } from './use-sheet-goal-seek.ts'
const props = defineProps<{ request: SheetGoalSeekRequest; busy: boolean; editable: boolean; progress?: GoalSeekProgress;
  awaitingAcceptance: boolean; picking?: GoalSeekPicker; picked?: { field: GoalSeekPicker; reference: string } }>()
const emit = defineEmits<{ submit: [form: GoalSeekForm]; cancel: []; action: [action: GoalSeekAction]; accept: []; pick: [field: GoalSeekPicker] }>()
const formulaReference = ref(props.request.formulaReference), changingReference = ref(''), targetValue = ref<number | null>(0)
const tolerance = ref<number | null>(0.0001), maxIterations = ref<number | null>(100)
watch(() => props.picked, value => { if (value?.field === 'formula') formulaReference.value = value.reference
  else if (value) changingReference.value = value.reference })
const disabled = computed(() => props.busy || !props.editable)
const valid = computed(() => !!formulaReference.value.trim() && !!changingReference.value.trim() && typeof targetValue.value === 'number'
  && Number.isFinite(targetValue.value) && typeof tolerance.value === 'number' && tolerance.value > 0 && Number.isFinite(tolerance.value)
  && typeof maxIterations.value === 'number' && Number.isSafeInteger(maxIterations.value) && maxIterations.value >= 1 && maxIterations.value <= 10_000)
const status = computed(() => props.progress?.paused ? '已暂停' : ({ running: '正在求解', converged: '已找到满足目标的解',
  iterationLimit: '已达到迭代上限，可接受当前近似值', numericLimit: '已达到数值边界，可接受当前值',
  invalidValue: '公式未返回有效数值', stopped: '已停止，可接受最后一次有效试算' }[props.progress?.status ?? 'running']))
function submit() { if (valid.value) emit('submit', { formulaReference: formulaReference.value, changingReference: changingReference.value,
  targetValue: targetValue.value!, tolerance: tolerance.value!, maxIterations: maxIterations.value! }) }
</script>
<template>
  <Modal :open="!picking" title="单变量求解" :footer="null" :mask-closable="false" @cancel="emit('cancel')">
    <Form layout="vertical">
      <FormItem label="公式单元格" name="formulaReference">
        <div class="goal-seek-address"><Input v-model:value="formulaReference" :disabled="disabled" aria-label="公式单元格" />
          <Button :disabled="disabled" @click="emit('pick', 'formula')">选取</Button></div>
      </FormItem>
      <FormItem label="目标值" name="targetValue"><InputNumber v-model:value="targetValue" :disabled="disabled" aria-label="目标值" /></FormItem>
      <FormItem label="可变单元格" name="changingReference">
        <div class="goal-seek-address"><Input v-model:value="changingReference" :disabled="disabled" placeholder="例如 A1 或 'Sheet 2'!B3" aria-label="可变单元格" />
          <Button :disabled="disabled" @click="emit('pick', 'changing')">选取</Button></div>
      </FormItem>
      <div class="goal-seek-limits">
        <FormItem label="容差" name="tolerance"><InputNumber v-model:value="tolerance" :disabled="disabled" :min="0" aria-label="容差" /></FormItem>
        <FormItem label="最大迭代次数" name="maxIterations"><InputNumber v-model:value="maxIterations" :disabled="disabled" :min="1" :max="10000" :precision="0" aria-label="最大迭代次数" /></FormItem>
      </div>
      <template v-if="progress">
        <Alert :type="progress.status === 'converged' ? 'success' : progress.status === 'running' ? 'info' : 'warning'" :message="status" show-icon />
        <p role="status">迭代 {{ progress.iteration }} · 当前公式值 {{ progress.currentValue ?? '—' }} · 可变格试值 {{ progress.changingValue ?? '—' }}</p>
        <Progress :percent="Math.min(100, Math.round(progress.iteration / (maxIterations || 100) * 100))" :show-info="false" size="small" />
      </template>
      <div class="goal-seek-actions">
        <Button @click="emit('cancel')">取消</Button>
        <template v-if="busy && progress?.status === 'running'">
          <Button @click="emit('action', progress.paused ? 'resume' : 'pause')">{{ progress.paused ? '继续' : '暂停' }}</Button>
          <Button :disabled="!progress.paused" @click="emit('action', 'step')">单步</Button>
          <Button @click="emit('action', 'stop')">停止</Button>
        </template>
        <Button v-if="awaitingAcceptance" type="primary" :disabled="progress?.changingValue == null || !editable" @click="emit('accept')">接受结果</Button>
        <Button v-else-if="!busy" type="primary" :disabled="disabled || !valid" @click="submit">开始求解</Button>
        <Button v-else-if="progress?.status !== 'running'" type="primary" loading disabled>准备结果</Button>
      </div>
    </Form>
  </Modal>
</template>
<style scoped>
.goal-seek-address, .goal-seek-limits, .goal-seek-actions { display: flex; gap: 8px; }
.goal-seek-address :deep(.ant-input) { min-width: 0; flex: 1; }
.goal-seek-limits { gap: 24px; }
.goal-seek-actions { justify-content: flex-end; margin-top: 16px; flex-wrap: wrap; }
</style>
