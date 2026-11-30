import { defineStore } from 'pinia'
import { reactive } from 'vue'
import type { ComputeErrorData, ComputeProgress } from '../../compute/protocol.ts'

export interface WorkbookFormulaTaskState {
  generation: number
  modelRevision: number
  status: 'idle' | 'queued' | 'calculating' | 'applied' | 'cancelled' | 'failed'
  forceCalculation: boolean
  progress?: ComputeProgress
  requestId?: string
  error?: ComputeErrorData
}

/** Serializable UI state; Workers, controllers and promises stay in the service. */
export const useFormulaTaskStore = defineStore('workbook-formula-tasks', () => {
  const units = reactive<Record<string, WorkbookFormulaTaskState>>(Object.create(null) as Record<string, WorkbookFormulaTaskState>)
  function set(unitId: string, state: WorkbookFormulaTaskState): void { units[unitId] = state }
  function remove(unitId: string): void { delete units[unitId] }
  function clear(): void { for (const unitId of Object.keys(units)) delete units[unitId] }
  return { units, set, remove, clear }
})
