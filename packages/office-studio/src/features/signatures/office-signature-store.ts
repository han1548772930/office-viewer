import { defineStore } from 'pinia'
import { ref } from 'vue'
import type { OfficeSignatureProgress, OfficeSignatureVerification } from './office-signature-types.ts'
export interface OfficeSignatureState {
  requestId?: string
  busy: boolean
  revision: number
  packageSha256?: string
  signatures: OfficeSignatureVerification[]
  progress?: OfficeSignatureProgress
  error?: { code: string; message: string }
}
export const officeSignatureStore = defineStore('office-signatures', () => {
  const units = ref<Record<string, OfficeSignatureState>>({})
  return { units, clear(unitId?: string) { if (unitId === undefined) units.value = {}; else delete units.value[unitId] } }
})
