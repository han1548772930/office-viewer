import { computed, getCurrentInstance, inject, onActivated, onDeactivated, onMounted, onUnmounted, provide,
  shallowRef, watch, type CSSProperties, type InjectionKey, type ShallowRef } from 'vue'
import { placeSheetTableFilter, type SheetTableFilterAnchor } from '../../features/sheet-tables/sheet-table-filter-placement.ts'

interface Target { unitId: string; sheetId: string; tableId: string; row: number; column: number }
type Reader = (target: Target) => SheetTableFilterAnchor | undefined
interface AnchorHost { canvas?: () => HTMLElement | undefined; dismissing: boolean; target: ShallowRef<Target | undefined>; read: ShallowRef<Reader | undefined> }
const hostKey: InjectionKey<AnchorHost> = Symbol('sheet-table-filter-anchor')

export function provideSheetTableFilterAnchor() {
  const host: AnchorHost = { dismissing: false, target: shallowRef(), read: shallowRef() }
  if (getCurrentInstance()) provide(hostKey, host)
  return host
}

export function registerSheetTableFilterAnchor(read: Reader, canvas: () => HTMLElement | undefined): void {
  const host = inject(hostKey, undefined)
  if (!host) return
  const attach = () => { host.canvas = canvas; host.read.value = read }
  const release = () => { if (host.read.value === read) { host.canvas = undefined; host.read.value = undefined } }
  onMounted(attach)
  onActivated(attach)
  onDeactivated(release)
  onUnmounted(release)
}

export function useSheetTableFilterAnchor(panel: () => { unitId: string; sheetId: string; tableId?: string; column?: number; enabled: boolean }, dismiss: () => void, locked: () => boolean) {
  const host = inject(hostKey, undefined), marker = shallowRef<HTMLElement>()
  const dimensions = shallowRef({ width: 0, height: 0, contentHeight: 0 })
  const owner = computed(() => {
    const current = panel(), target = host?.target.value
    if (!current.enabled || !target || current.unitId !== target.unitId || current.sheetId !== target.sheetId
      || current.tableId !== target.tableId || current.column !== target.column) return
    return target
  })
  const anchor = computed(() => {
    dimensions.value
    if (owner.value) return host?.read.value?.(owner.value)
  })
  // A request without an initial visible Canvas cell can still use the standalone panel.
  const attached = shallowRef<Target>()
  watch([owner, anchor], ([target, position]) => {
    if (!target || target !== attached.value) attached.value = undefined
    if (target && position) attached.value = target
  }, { immediate: true, flush: 'post' })
  const hidden = computed(() => !!owner.value && attached.value === owner.value && !anchor.value)
  watch([hidden, locked], ([invisible, blocked], _previous, cleanup) => {
    if (!invisible || blocked || !host) return
    const doc = host.canvas?.()?.ownerDocument
    if (!doc) return
    const outside = (event: PointerEvent) => {
      if (!hidden.value || locked()) return
      const target = event.target
      if (target instanceof Element && target.closest('.sheet-table-header-trigger:not(:disabled)') && host.canvas?.()?.contains(target)) return
      host.dismissing = true
      try { dismiss() } finally { host.dismissing = false }
    }
    doc.addEventListener('pointerdown', outside, true)
    cleanup(() => doc.removeEventListener('pointerdown', outside, true))
  }, { flush: 'post' })
  watch([marker, () => !!anchor.value, locked], ([element, anchored, blocked], _previous, cleanup) => {
    if (!element || !anchored || blocked || !host) return
    const modal = element.closest<HTMLElement>('.ant-modal'), wrap = modal?.closest<HTMLElement>('.ant-modal-wrap')
    if (!modal || !wrap) return
    const doc = element.ownerDocument
    const outside = (event: PointerEvent) => {
      if (!anchor.value || locked() || event.composedPath().includes(modal)) return
      const target = event.target
      if (!(target instanceof Element)) return
      if (target.closest('.ant-select-dropdown, .ant-cascader-dropdown, .ant-picker-dropdown, .ant-dropdown, .ant-popover, .ant-modal-root, .ant-drawer')) return
      // The delayed header command owns both changing columns and toggling the current popup.
      const header = target.closest('.sheet-table-header-trigger:not(:disabled)')
      if (header && host.canvas?.()?.contains(header)) return
      host.dismissing = true
      try { dismiss() } finally { host.dismissing = false }
    }
    wrap.classList.add('sheet-table-filter-pass-through')
    doc.addEventListener('pointerdown', outside, true)
    cleanup(() => {
      doc.removeEventListener('pointerdown', outside, true)
      wrap.classList.remove('sheet-table-filter-pass-through')
    })
  }, { flush: 'post' })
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
  return { marker, anchored: computed(() => !!anchor.value || hidden.value), hidden, style }
}
