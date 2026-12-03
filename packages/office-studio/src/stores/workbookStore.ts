import { defineStore } from 'pinia'
import { markRaw, shallowRef } from 'vue'
import { createBlankWorkbook, type WorkbookModel } from '../domain/model'

export const useWorkbookStore = defineStore('workbook-model', () => {
  const model = shallowRef<WorkbookModel>(markRaw(createBlankWorkbook()))
  // The reactive session facade must retain the same replacement boundary.
  function replace(value: WorkbookModel): void { model.value = markRaw(value) }
  return { model, replace }
})
