import { defineStore } from 'pinia'
import { markRaw, onScopeDispose, shallowRef } from 'vue'
import { createBlankWorkbook, type WorkbookModel } from '../domain/model'

export const useWorkbookStore = defineStore('workbook-model', () => {
  const model = shallowRef<WorkbookModel>(markRaw(createBlankWorkbook()))
  // A host may keep the disposed facade/store. Release the old document even
  // when that facade itself is still reachable.
  onScopeDispose(() => { model.value = markRaw(createBlankWorkbook()) })
  // The reactive session facade must retain the same replacement boundary.
  function replace(value: WorkbookModel): void { model.value = markRaw(value) }
  return { model, replace }
})
