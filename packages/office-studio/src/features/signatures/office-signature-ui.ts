import { defineAsyncComponent } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { workbenchMenuRegistryFor } from '../../platform/ribbon/workbench-menu-registry.ts'

const OfficeSignaturePanel = defineAsyncComponent(() => import('./OfficeSignaturePanel.vue'))
/** Shared by both workbenches; the existing overlay owner handles theme, IME,
 * focus restoration, instance isolation and close/unmount disposal. */
export function openOfficeSignaturePanel(studio: OfficeStudio, unitId: string): boolean {
  studio.assertNativeSignatureReadAllowed(unitId)
  workbenchMenuRegistryFor(studio).ui.open('dialog', { id: 'office-signatures', unitId,
    title: '数字签名', width: 720, component: OfficeSignaturePanel, props: { studio, unitId } })
  return true
}
