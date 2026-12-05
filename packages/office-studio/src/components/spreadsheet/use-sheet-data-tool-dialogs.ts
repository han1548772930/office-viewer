import { onScopeDispose, reactive, watch, type Ref } from 'vue'

type DataTool = 'xmlImport' | 'textImport' | 'textToColumns' | 'removeDuplicates' | 'goalSeek' | 'solver' | 'externalLinks' | 'legacyQuery'

/** One workbench owns these dialogs. Each tool excludes only itself, so API
 * openings obey the same mutual exclusion as Ribbon openings in either order. */
export function useSheetDataToolDialogs() {
  const active = reactive(new Set<DataTool>())
  const blocked = (current?: DataTool) => { for (const tool of active) if (tool !== current) return true; return false }
  const bind = (tool: DataTool, request: Readonly<Ref<unknown>>) => {
    const stop = watch(() => !!request.value, open => { if (open) active.add(tool); else active.delete(tool) }, { immediate: true, flush: 'sync' })
    onScopeDispose(() => { stop(); active.delete(tool) })
  }
  return { blocked, bind }
}
