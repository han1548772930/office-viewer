<script setup lang="ts">
import { computed, reactive, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select } from 'antdv-next'
import type { SolverAction, SolverProgress } from '../../compute/solver-protocol.ts'
import type { SolverForm } from '../../features/sheet-workbench/sheet-solver-form.ts'
import type { SheetSolverRequest, SolverPicker } from './use-sheet-solver.ts'
const props = defineProps<{ request: SheetSolverRequest; busy: boolean; editable: boolean; progress?: SolverProgress;
  awaitingAcceptance: boolean; picking?: SolverPicker; picked?: { field: SolverPicker; reference: string } }>()
const emit = defineEmits<{ submit: [form: SolverForm]; cancel: []; action: [action: SolverAction]; accept: []; pick: [field: SolverPicker];
  saveClose: [form: SolverForm, reset: boolean]; restore: []; returnParameters: [] }>()
const defaults = (): SolverForm => ({ objectiveReference: props.request.objectiveReference, changingReference: '', optimize: 'max', targetValue: 0,
  constraints: [], nonNegative: true, precision: 0.000001, automaticScaling: false, maxIterations: 1000, maxTimeSeconds: 120 })
const form = reactive<SolverForm>(props.request.form ? structuredClone(props.request.form) : defaults())
const resetRequested = ref(false)
const disabled = computed(() => props.busy || !props.editable)
const status = computed(() => ({ building: '正在建立线性模型', running: props.progress?.paused ? '已暂停' : '正在求解', optimal: '已找到满足约束的最优解',
  infeasible: '没有满足全部约束的可行解', unbounded: '目标函数没有有限最优值', nonlinear: '目标或约束不满足线性条件', linearityUnproven: '尚不能证明目标与约束满足线性条件', invalidValue: '目标或约束没有返回有效数值',
  iterationLimit: '已达到迭代限额', timeLimit: '已达到时间限额', stopped: '已停止求解', numericLimit: '已达到数值边界' }[props.progress?.status ?? 'building']))
watch(() => props.picked, value => {
  if (!value) return
  if (value.field === 'objective') form.objectiveReference = value.reference
  else if (value.field === 'changing') form.changingReference = value.reference
  else { const [side, index] = value.field.split(':'), row = form.constraints[Number(index)]
    if (row && (side === 'left' || side === 'right')) row[side] = value.reference }
})
function submit() { emit('submit', { ...form, constraints: form.constraints.map(entry => ({ ...entry })) }) }
function closeWindow() {
  if (props.awaitingAcceptance) emit('restore')
  else if (props.busy) emit('cancel')
  else emit('saveClose', { ...form, constraints: form.constraints.map(entry => ({ ...entry })) }, resetRequested.value)
}
</script>
<template>
  <Modal :open="!picking" title="规划求解" :width="720" :footer="null" :mask-closable="false" @cancel="closeWindow">
    <Alert v-if="request.importDiagnostic" type="warning" :message="request.importDiagnostic" show-icon />
    <Form layout="vertical" :model="form">
      <FormItem label="目标单元格" name="objectiveReference"><div class="solver-line">
        <Input v-model:value="form.objectiveReference" :disabled="disabled" aria-label="目标单元格" />
        <Button :disabled="disabled" @click="emit('pick', 'objective')">选取</Button>
      </div></FormItem>
      <div class="solver-line">
        <FormItem label="优化目标" name="optimize"><Select v-model:value="form.optimize" :disabled="disabled" aria-label="优化目标"
          :options="[{value:'max',label:'最大值'},{value:'min',label:'最小值'},{value:'value',label:'指定值'}]" /></FormItem>
        <FormItem v-if="form.optimize === 'value'" label="目标值" name="targetValue"><InputNumber v-model:value="form.targetValue" :disabled="disabled" aria-label="规划目标值" /></FormItem>
      </div>
      <FormItem label="可变单元格（多个区域用分号分隔）" name="changingReference"><div class="solver-line">
        <Input v-model:value="form.changingReference" :disabled="disabled" placeholder="例如 A1:B2; D1:D3" aria-label="可变单元格区域" />
        <Button :disabled="disabled" @click="emit('pick', 'changing')">选取</Button>
      </div></FormItem>
      <div v-for="(constraint, index) in form.constraints" :key="index" class="solver-constraint">
        <FormItem :label="`约束 ${index + 1} 的单元格`" :name="['constraints',index,'left']"><div class="solver-line">
          <Input v-model:value="constraint.left" :disabled="disabled" :aria-label="`约束 ${index + 1} 左侧`" />
          <Button :disabled="disabled" @click="emit('pick', `left:${index}`)">选取</Button>
        </div></FormItem>
        <FormItem label="关系" :name="['constraints',index,'relation']"><Select v-model:value="constraint.relation" :disabled="disabled" :aria-label="`约束 ${index + 1} 关系`"
          :options="[{value:'<=',label:'≤'},{value:'=',label:'='},{value:'>=',label:'≥'}]" /></FormItem>
        <FormItem label="数值或相同大小的区域" :name="['constraints',index,'right']"><div class="solver-line">
          <Input v-model:value="constraint.right" :disabled="disabled" :aria-label="`约束 ${index + 1} 右侧`" />
          <Button :disabled="disabled" @click="emit('pick', `right:${index}`)">选取</Button>
        </div></FormItem>
        <Button :disabled="disabled" :aria-label="`删除约束 ${index + 1}`" @click="form.constraints.splice(index,1)">删除</Button>
      </div>
      <Button :disabled="disabled || form.constraints.length >= 10000" @click="form.constraints.push({left:'',relation:'<=',right:''})">添加约束</Button>
      <FormItem label="变量范围" name="nonNegative"><Checkbox v-model:checked="form.nonNegative" :disabled="disabled">无约束变量为非负数</Checkbox></FormItem>
      <FormItem label="求解方法"><Select value="simplex" :disabled="disabled" :options="[{value:'simplex',label:'Simplex LP（线性规划）'}]" /></FormItem>
      <div class="solver-line solver-options">
        <FormItem label="约束精度" name="precision"><InputNumber v-model:value="form.precision" :disabled="disabled" :min="0" :max="0.999999" aria-label="约束精度" /></FormItem>
        <FormItem label="每轮最大迭代次数" name="maxIterations"><InputNumber v-model:value="form.maxIterations" :disabled="disabled" :min="1" :max="1000000" :precision="0" aria-label="求解迭代限额" /></FormItem>
        <FormItem label="每轮时间限额（秒）" name="maxTimeSeconds"><InputNumber v-model:value="form.maxTimeSeconds" :disabled="disabled" :min="1" :max="86400" :precision="0" aria-label="求解时间限额" /></FormItem>
      </div>
      <FormItem name="automaticScaling"><Checkbox v-model:checked="form.automaticScaling" :disabled="disabled">自动缩放</Checkbox></FormItem>
      <template v-if="progress"><Alert :type="progress.status === 'optimal' ? 'success' : progress.status === 'running' || progress.status === 'building' ? 'info' : 'warning'" :message="status" show-icon />
        <p role="status">迭代 {{ progress.iteration }} · 公式试算 {{ progress.evaluations }} 次 · 目标值 {{ progress.objective ?? '—' }}</p>
      </template>
      <div class="solver-actions">
        <Button :disabled="disabled" @click="Object.assign(form, defaults()); resetRequested = true">重置全部</Button>
        <Button v-if="awaitingAcceptance" @click="emit('returnParameters')">返回参数</Button>
        <Button v-if="awaitingAcceptance" @click="emit('restore')">恢复原始值</Button>
        <Button v-else-if="busy" @click="emit('cancel')">取消</Button>
        <template v-else><Button @click="emit('cancel')">放弃参数</Button><Button @click="closeWindow">关闭</Button></template>
        <template v-if="busy && !awaitingAcceptance">
          <Button @click="emit('action', progress?.paused ? 'resume' : 'pause')">{{ progress?.paused ? '继续' : '暂停' }}</Button>
          <Button @click="emit('action', 'stop')">停止</Button>
        </template>
        <Button v-if="awaitingAcceptance" type="primary" :disabled="!progress?.feasible || !editable" @click="emit('accept')">保留求解结果</Button>
        <Button v-else-if="!busy" type="primary" :disabled="disabled" @click="submit">求解</Button>
      </div>
    </Form>
  </Modal>
</template>
<style scoped>
.solver-line, .solver-actions { display: flex; gap: 8px; }
.solver-line > :deep(.ant-input) { min-width: 0; flex: 1; }
.solver-line > :deep(.ant-form-item) { flex: 1; min-width: 0; }
.solver-constraint { display: grid; grid-template-columns: minmax(0,1fr) 72px minmax(0,1fr) auto; gap: 8px; align-items: center; }
.solver-options { flex-wrap: wrap; }
.solver-actions { flex-wrap: wrap; justify-content: flex-end; margin-top: 16px; }
</style>
