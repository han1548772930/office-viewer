import { computed, getCurrentInstance, inject, onActivated, onDeactivated, onMounted, onUnmounted, provide,
  shallowRef, watch, type CSSProperties, type InjectionKey, type ShallowRef } from 'vue'
import { placeSheetTableFilter, type SheetTableFilterAnchor } from '../../features/sheet-tables/sheet-table-filter-placement.ts'

interface Target { unitId: string; sheetId: string; tableId: string; row: number; column: number }
type Reader = (target: Target) => SheetTableFilterAnchor | undefined
interface AnchorHost { target: ShallowRef<Target | undefined>; read: ShallowRef<Reader | undefined> }
const hostKey: InjectionKey<AnchorHost> = Symbol('sheet-table-filter-anchor')

export function provideSheetTableFilterAnchor() {
  const host: AnchorHost = { target: shallowRef(), read: shallowRef() }
  if (getCurrentInstance()) provide(hostKey, host)
  return host.target
}

export function registerSheetTableFilterAnchor(read: Reader): void {
  const host = inject(hostKey, undefined)
  if (!host) return
  const attach = () => { host.read.value = read }
  const release = () => { if (host.read.value === read) host.read.value = undefined }
  onMounted(attach)
  onActivated(attach)
  onDeactivated(release)
  onUnmounted(release)
}

export function useSheetTableFilterAnchor(panel: () => { unitId: string; sheetId: string; tableId?: string; column?: number; enabled: boolean }) {
  const host = inject(hostKey, undefined), marker = shallowRef<HTMLElement>()
  const dimensions = shallowRef({ width: 0, height: 0, contentHeight: 0 })
  const anchor = computed(() => {
    dimensions.value
    const current = panel(), target = host?.target.value
    if (!current.enabled || !target || current.unitId !== target.unitId || current.sheetId !== target.sheetId
      || current.tableId !== target.tableId || current.column !== target.column) return
    return host?.read.value?.(target)
  })
  watch(marker, (element, _previous, cleanup) => {
    const modal = element?.closest<HTMLElement>('.ant-modal')
    const win = element?.ownerDocument.defaultView
    if (!modal || !win) return
    function measure() {
      if (!modal || !win) return
      dimensions.value = { width: win.innerWidth, height: win.innerHeight, contentHeight: modal.offsetHeight }
    }
    const resize = new ResizeObserver(measure)
    resize.observe(modal)
    win.addEventListener('resize', measure)
    const onScroll = (event: Event) => { if (!(event.target instanceof Node) || !modal.contains(event.target)) measure() }
    win.addEventListener('scroll', onScroll, true)
    measure()
    cleanup(() => {
      resize.disconnect()
      win.removeEventListener('resize', measure)
      win.removeEventListener('scroll', onScroll, true)
    })
  }, { flush: 'post' })
  const style = computed<CSSProperties | undefined>(() => {
    if (!anchor.value || !dimensions.value.width) return
    const position = placeSheetTableFilter(anchor.value, dimensions.value, dimensions.value.contentHeight)
    return { position: 'fixed', margin: 0, paddingBottom: 0, left: `${position.left}px`, top: `${position.top}px`,
      maxWidth: `${position.width}px`, maxHeight: `${position.maxHeight}px`, overflow: 'auto', borderRadius: '10px' }
  })
  return { marker, anchored: computed(() => !!anchor.value), style }
}
