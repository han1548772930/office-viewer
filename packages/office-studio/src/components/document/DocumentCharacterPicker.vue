<script setup lang="ts">
import { Alert, Button, ConfigProvider, Form, FormItem, Input, Listy, Popover, RadioButton, RadioGroup, Segmented, Select, SpaceCompact, Spin, Tooltip, theme } from 'antdv-next'
import type { ListyProps, ListyRef, SegmentedOptions } from 'antdv-next'
import { Activity, Apple, ChevronDown, Clock, Hash, Leaf, Lightbulb, MapPin, Search, Shuffle, Smile } from 'lucide-vue-next'
import { createPinia, getActivePinia } from 'pinia'
import { computed, h, inject, nextTick, onBeforeUnmount, ref, shallowRef, watch, type CSSProperties } from 'vue'
import { OfficeDirectionKey, OfficeLocaleKey, OfficeTranslatorKey } from '../../i18n/office-i18n'
import { DOCUMENT_EMOJI_CATEGORIES, DOCUMENT_EMOJI_SKIN_TONES, type DocumentCharacterItem, type DocumentCharacterLocale, type DocumentCharacterMode,
  type DocumentCharacterRow, type DocumentEmojiLocaleData, type DocumentEmojiSkinTone, type DocumentEmojiVariant } from '../../features/document/model/document-character-catalog'
import { activeDocumentCharacterSection, createDocumentCharacterRows, documentCharacterNeighbor, documentEmojiFamilyKey, documentEmojiSections,
  documentEmojiVariant, documentLocalizedEmojiTitle, documentSymbolSections, loadDocumentEmojiLocale, randomDocumentEmoji } from '../../features/document/services/document-special-characters'
import { useDocumentCharacterPreferencesStore, type DocumentCharacterPreferencesStore } from '../../features/document/stores/document-character-preferences-store'
import { documentCharacterUiLabels } from './document-character-picker-labels'

export interface DocumentCharacterInsertIntent {
  value: string
  keepOpen: boolean
  /** UI acknowledgment only; the workbench forwards just value to the public content command. */
  onResult?: (accepted: boolean) => void
}
const props = defineProps<{ mode: DocumentCharacterMode; activeEmoji?: string; disabled?: boolean; open?: boolean; preferences?: DocumentCharacterPreferencesStore }>()
const emit = defineEmits<{ insert: [params: DocumentCharacterInsertIntent, options?: { keepOpen?: boolean }] }>()
const inheritedPinia = getActivePinia()
const localPreferences = props.preferences ? undefined : useDocumentCharacterPreferencesStore(inheritedPinia ?? createPinia())
const ownsPreferences = !props.preferences && !inheritedPinia
const preferences = computed(() => props.preferences ?? localPreferences!)
const controlsDisabled = computed(() => props.disabled === true || props.open === false)
watch(preferences, store => store.ensureLoaded(), { immediate: true })
const locale = inject(OfficeLocaleKey, ref<DocumentCharacterLocale>('zh-CN'))
const direction = inject(OfficeDirectionKey, ref<'ltr' | 'rtl'>('ltr'))
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const labels = computed(() => documentCharacterUiLabels(locale.value))
const { token } = theme.useToken()
const columns = ref(10), pickerWidth = ref(420), listHeight = ref(200)
const pickerStyle = computed(() => ({ '--character-text': token.value.colorText, '--character-secondary-text': token.value.colorTextSecondary,
  '--character-disabled-text': token.value.colorTextDisabled, '--character-columns': columns.value,
  '--character-surface': token.value.colorBgElevated, '--character-border': token.value.colorBorderSecondary,
  '--character-hover': token.value.controlItemBgHover, '--character-active': token.value.controlItemBgActive, '--character-primary': token.value.colorPrimary }))
// Listy estimates virtual rows from fontHeight and padding before measuring them.
const controlTheme = computed(() => ({ components: { Listy: { fontHeight: 32, itemPaddingBlock: 0, itemPaddingInline: 0 }, Segmented: { itemSelectedBg: token.value.controlItemBgActive } } }))
const listStyles: ListyProps['styles'] = { item: { padding: 0, borderBottom: 'none' } }
const root = ref<HTMLElement>(), listRef = shallowRef<ListyRef | null>(null)
const query = ref(''), committedQuery = ref(''), searchComposing = ref(false), custom = ref(''), customComposing = ref(false)
const activeSection = ref(props.mode === 'emoji' ? 'recent' : 'mathematics'), focusKey = ref('')
const toneMenuOpen = ref(false), variantMenuKey = ref<string>(), localeData = shallowRef<DocumentEmojiLocaleData>()
const localeLoading = ref(false), localeError = ref(false)
let localeGeneration = 0, navigationGeneration = 0, disposed = false
let focusFrame: number | undefined, focusWindow: Window | undefined
interface CharacterOverlayAnchor { element: HTMLElement; key: string; style: CSSProperties }
const hint = shallowRef<(CharacterOverlayAnchor & { title: string })>(), variantAnchor = shallowRef<CharacterOverlayAnchor>()
let hintTimer: number | undefined, hintWindow: Window | undefined, hintGeneration = 0

function closeHint(): void {
  hintGeneration++
  if (hintTimer !== undefined) hintWindow?.clearTimeout(hintTimer)
  hintTimer = undefined; hintWindow = undefined; hint.value = undefined
}
function characterAnchor(element: HTMLElement, key: string): CharacterOverlayAnchor | undefined {
  const owner = root.value
  if (!owner?.isConnected || !element.isConnected || !owner.contains(element)) return
  const bounds = owner.getBoundingClientRect(), cell = element.getBoundingClientRect()
  // Convert viewport coordinates back into the picker space (also works in scaled embeds).
  const scaleX = owner.offsetWidth ? bounds.width / owner.offsetWidth : 1, scaleY = owner.offsetHeight ? bounds.height / owner.offsetHeight : 1
  if (!scaleX || !scaleY) return
  return { element, key, style: { left: `${(cell.left - bounds.left) / scaleX}px`, top: `${(cell.top - bounds.top) / scaleY}px`,
    width: `${cell.width / scaleX}px`, height: `${cell.height / scaleY}px` } }
}
function showHint(event: Event, item: DocumentCharacterItem, variants = false): void {
  closeHint()
  if (controlsDisabled.value || variantMenuKey.value || toneMenuOpen.value) return
  const element = event.currentTarget as HTMLElement | null, owner = root.value, view = owner?.ownerDocument.defaultView
  if (!element || !owner || !view) return
  const generation = hintGeneration, title = variants ? `${item.title}, ${labels.value.more}` : item.title
  const fromFocus = event.type === 'focus'
  const reveal = () => {
    hintTimer = undefined; hintWindow = undefined
    if (disposed || hintGeneration !== generation || root.value !== owner || controlsDisabled.value || variantMenuKey.value || toneMenuOpen.value) return
    if (element.dataset.characterKey !== item.key && element.dataset.variantsTrigger !== item.key) return
    if (!fromFocus && !element.matches(':hover')) return
    const anchor = characterAnchor(element, item.key)
    if (anchor) hint.value = { ...anchor, title }
  }
  if (fromFocus) reveal()
  else { hintWindow = view; hintTimer = view.setTimeout(reveal, 120) }
}
function leaveHint(event: Event): void {
  // Moving the pointer away does not remove a keyboard user's focused hint.
  if (event.type === 'mouseleave' && event.currentTarget === root.value?.ownerDocument.activeElement) return
  closeHint()
}
function onPickerFocus(event: FocusEvent): void {
  const target = event.target as HTMLElement | null
  if (!target?.dataset.characterKey && !target?.dataset.variantsTrigger) closeHint()
}
function closeCharacterOverlays(): void { closeHint(); variantMenuKey.value = undefined; variantAnchor.value = undefined }
function closeScrolledOverlays(): void {
  // List alignment can dispatch scroll immediately after mouseenter. Let the
  // pending hint recheck the hovered element instead of losing that entry.
  if (hintTimer === undefined) closeHint()
  variantMenuKey.value = undefined; variantAnchor.value = undefined
}

function invalidateNavigation(): number {
  if (focusFrame !== undefined) focusWindow?.cancelAnimationFrame(focusFrame)
  focusFrame = undefined; focusWindow = undefined
  return ++navigationGeneration
}
function focusStillCurrent(owner: HTMLElement, generation: number, origin: Element | null): boolean {
  const active = owner.ownerDocument.activeElement
  return !disposed && root.value === owner && owner.isConnected && generation === navigationGeneration && !controlsDisabled.value
    && (active === origin || active === owner.ownerDocument.body)
}
async function restorePickerTrigger(attribute: 'toneTrigger' | 'variantsTrigger', key: string): Promise<void> {
  const owner = root.value
  if (!owner) return
  const origin = owner.ownerDocument.activeElement, generation = invalidateNavigation()
  await nextTick()
  if (!focusStillCurrent(owner, generation, origin) || toneMenuOpen.value || variantMenuKey.value) return
  const trigger = [...owner.querySelectorAll<HTMLButtonElement>('button')].find(button => button.dataset[attribute] === key)
  trigger?.focus({ preventScroll: true })
}
function closeToneMenu(restoreFocus = false): void {
  toneMenuOpen.value = false
  if (restoreFocus) void restorePickerTrigger('toneTrigger', 'tone')
}
function closeVariantMenu(key: string, restoreFocus = false): void {
  if (variantMenuKey.value !== key) return
  variantMenuKey.value = undefined; variantAnchor.value = undefined
  if (restoreFocus) void restorePickerTrigger('variantsTrigger', key)
}

function text(key: string, fallback: string): string { return translate(`doc.character-picker.${key}`, fallback) }
async function loadLocale(): Promise<void> {
  const generation = ++localeGeneration, nextLocale = locale.value
  localeData.value = undefined; localeError.value = false
  if (props.mode !== 'emoji') { localeLoading.value = false; return }
  localeLoading.value = true
  try {
    const next = await loadDocumentEmojiLocale(nextLocale)
    if (!disposed && generation === localeGeneration && nextLocale === locale.value && props.mode === 'emoji') localeData.value = next
  } catch {
    if (!disposed && generation === localeGeneration) localeError.value = true
  } finally { if (!disposed && generation === localeGeneration) localeLoading.value = false }
}
watch([locale, () => props.mode], () => { invalidateNavigation(); toneMenuOpen.value = false; closeCharacterOverlays(); void loadLocale() }, { immediate: true })
const sections = computed(() => props.mode === 'emoji'
  ? documentEmojiSections(locale.value, preferences.value.recentEmojis, preferences.value.skinTone, committedQuery.value, localeData.value)
  : documentSymbolSections(labels.value.symbolGroups, labels.value.recents, preferences.value.recentSymbols, committedQuery.value))
const rowModel = computed(() => createDocumentCharacterRows(sections.value, `${props.mode}-${locale.value}`, columns.value))
const focusedKey = computed(() => rowModel.value.navigation.items.has(focusKey.value) ? focusKey.value : rowModel.value.navigation.rows[0]?.items[0]?.key)
const variantItem = computed(() => variantMenuKey.value ? rowModel.value.navigation.items.get(variantMenuKey.value)?.item : undefined)
const activeEmoji = computed(() => props.activeEmoji ?? preferences.value.activeEmoji)
const activeFamily = computed(() => activeEmoji.value ? documentEmojiFamilyKey(activeEmoji.value) : undefined)
// Options carry VNodes and must update with locale; snapshots contain only the user's values.
const categoryOptions = computed(() => {
  const icons = { recent: Clock, people: Smile, nature: Leaf, foods: Apple, activity: Activity, places: MapPin, objects: Lightbulb, symbols: Hash }
  const options: SegmentedOptions<string> = ['recent', ...DOCUMENT_EMOJI_CATEGORIES].map(value => {
    const title = value === 'recent' ? labels.value.recents : labels.value[value as (typeof DOCUMENT_EMOJI_CATEGORIES)[number]]
    return { value, label: h('span', { class: 'document-character-picker__sr-only' }, title), icon: h(icons[value as keyof typeof icons], { size: 16, 'aria-hidden': true }),
      tooltip: { title, trigger: ['hover', 'focus'] } }
  })
  return options
})
const symbolCategoryOptions = computed(() => sections.value.filter(section => section.items.length).map(section => ({ value: section.key, label: section.title })))
const emojiCategoryOptions = computed(() => ['recent', ...DOCUMENT_EMOJI_CATEGORIES].map(value => ({ value,
  label: value === 'recent' ? labels.value.recents : labels.value[value as (typeof DOCUMENT_EMOJI_CATEGORIES)[number]] })))
const skinToneOptions = computed(() => DOCUMENT_EMOJI_SKIN_TONES.map(value => {
  const item = documentEmojiVariant(`✋${value}`)
  return { ...item, value, title: documentLocalizedEmojiTitle(item, localeData.value) }
}))
const currentSkinTone = computed(() => skinToneOptions.value.find(item => item.value === preferences.value.skinTone) ?? skinToneOptions.value[0]!)

function commitSearch(): void { if (!searchComposing.value) committedQuery.value = query.value }
watch(query, commitSearch, { flush: 'sync' })
watch(committedQuery, () => {
  const generation = invalidateNavigation()
  focusKey.value = ''; closeCharacterOverlays()
  void nextTick(() => { if (!disposed && generation === navigationGeneration) listRef.value?.scrollTo(0) })
}, { flush: 'sync' })
watch(() => props.mode, () => {
  invalidateNavigation(); query.value = ''; committedQuery.value = ''; custom.value = ''; focusKey.value = ''
  searchComposing.value = false; customComposing.value = false; activeSection.value = props.mode === 'emoji' ? 'recent' : 'mathematics'
  toneMenuOpen.value = false; closeCharacterOverlays()
})
watch(controlsDisabled, disabled => { if (disabled) { toneMenuOpen.value = false; closeCharacterOverlays(); invalidateNavigation() } })
watch(toneMenuOpen, open => { if (open) closeCharacterOverlays() })
watch(rowModel, () => closeCharacterOverlays())
watch(() => rowModel.value.positions, positions => {
  if (!positions.some(position => position.key === activeSection.value) && !committedQuery.value.trim()) activeSection.value = positions[0]?.key ?? ''
})
function isActive(item: DocumentCharacterItem): boolean {
  return props.mode === 'emoji' ? !!activeFamily.value && activeFamily.value === item.familyKey
    : preferences.value.activeSymbol === item.value
}
function insert(value: string, keepOpen = true): void {
  if (controlsDisabled.value || !value.length || customComposing.value || searchComposing.value) return
  const store = preferences.value, mode = props.mode
  emit('insert', { value, keepOpen, onResult: accepted => { if (accepted) store.select(mode, value) } }, { keepOpen })
}
function insertCustom(event?: KeyboardEvent): void {
  if (event?.isComposing || event?.keyCode === 229 || customComposing.value) return
  if (event) { event.preventDefault(); event.stopPropagation() }
  insert(custom.value, false)
}
function insertVariant(value: DocumentEmojiVariant, key: string): void { if (!controlsDisabled.value) { closeVariantMenu(key, true); insert(value.emoji) } }
function insertRandom(): void { if (!controlsDisabled.value) insert(randomDocumentEmoji(Math.random, preferences.value.skinTone).emoji) }
function onToneKeydown(event: KeyboardEvent): void {
  const step = event.key === 'ArrowRight' || event.key === 'ArrowDown' ? 1
    : event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -1 : 0
  if (!step || !toneMenuOpen.value || controlsDisabled.value || event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  const menu = event.currentTarget, input = event.target
  if (!(menu instanceof HTMLElement) || !(input instanceof HTMLInputElement)) return
  const radios = Array.from(menu.querySelectorAll<HTMLInputElement>('input[type="radio"]'))
  const index = radios.indexOf(input)
  if (index < 0 || radios.length !== skinToneOptions.value.length) return
  event.preventDefault(); event.stopPropagation()
  const next = (index + step + radios.length) % radios.length
  preferences.value.setSkinTone(skinToneOptions.value[next]!.value)
  radios[next]!.focus({ preventScroll: true })
}
function setSkinTone(value: DocumentEmojiSkinTone): void { if (!controlsDisabled.value) { preferences.value.setSkinTone(value); closeToneMenu(true); variantMenuKey.value = undefined } }
function openVariants(event: MouseEvent, item: DocumentCharacterItem): void {
  if (controlsDisabled.value) return
  if (variantMenuKey.value === item.key) { closeVariantMenu(item.key); return }
  const anchor = characterAnchor(event.currentTarget as HTMLElement, item.key)
  if (!anchor || !item.variants?.length) return
  closeHint(); toneMenuOpen.value = false; variantAnchor.value = anchor; variantMenuKey.value = item.key
  if (event.detail === 0) {
    const owner = root.value!, origin = owner.ownerDocument.activeElement, generation = invalidateNavigation()
    void nextTick(() => {
      if (focusStillCurrent(owner, generation, origin) && variantMenuKey.value === item.key) variantPopup.value?.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true })
    })
  }
}
function variantTitle(item: DocumentEmojiVariant): string { return documentLocalizedEmojiTitle(item, localeData.value) }
function variantActive(value: string): boolean { return activeEmoji.value === value }
function onScroll(event: Event): void {
  closeScrolledOverlays()
  if (committedQuery.value.trim()) return
  const target = event.currentTarget
  if (target && typeof target === 'object' && 'scrollTop' in target && typeof target.scrollTop === 'number') {
    activeSection.value = activeDocumentCharacterSection(rowModel.value.positions, target.scrollTop) ?? activeSection.value
  }
}
async function navigateSection(value: unknown): Promise<void> {
  if (controlsDisabled.value || typeof value !== 'string') return
  query.value = ''; committedQuery.value = ''; searchComposing.value = false; activeSection.value = value; closeCharacterOverlays()
  const generation = invalidateNavigation()
  await nextTick()
  if (disposed || generation !== navigationGeneration || controlsDisabled.value) return
  const position = rowModel.value.positions.find(item => item.key === value)
  if (position) listRef.value?.scrollTo({ key: position.rowKey, align: 'top' })
}
async function onCharacterKeydown(event: KeyboardEvent, item: DocumentCharacterItem): Promise<void> {
  if (controlsDisabled.value || event.isComposing || event.keyCode === 229) return
  const keyDirections = { ArrowLeft: 'left', ArrowRight: 'right', ArrowUp: 'up', ArrowDown: 'down', Home: 'first', End: 'last' } as const
  const movement = keyDirections[event.key as keyof typeof keyDirections]
  if (!movement) return
  const target = documentCharacterNeighbor(rowModel.value.rows, item.key, movement, direction.value === 'rtl', rowModel.value.navigation)
  if (!target) return
  event.preventDefault(); event.stopPropagation(); focusKey.value = target.item.key
  const owner = root.value
  if (!owner) return
  const origin = owner.ownerDocument.activeElement, generation = invalidateNavigation()
  listRef.value?.scrollTo({ key: target.rowKey, align: 'auto' })
  await focusCharacter(owner, target.item.key, generation, origin)
}
async function focusCharacter(owner: HTMLElement, key: string, generation: number, origin: Element | null, attempts = 2): Promise<void> {
  await nextTick()
  if (!focusStillCurrent(owner, generation, origin) || focusedKey.value !== key) return
  const button = [...owner.querySelectorAll<HTMLButtonElement>('button[data-character-key]')].find(element => element.dataset.characterKey === key)
  if (button) { button.focus({ preventScroll: true }); return }
  // Listy measures and mounts virtual rows after scrolling. Retry for at most
  // two frames; a new query, navigation, locale, focus or owner cancels it.
  const view = owner.ownerDocument.defaultView
  if (!attempts || !view) return
  focusWindow = view
  focusFrame = view.requestAnimationFrame(() => {
    focusFrame = undefined; focusWindow = undefined
    void focusCharacter(owner, key, generation, origin, attempts - 1)
  })
}
watch(root, (owner, _previous, cleanup) => {
  if (!owner) return
  const ownerDocument = owner.ownerDocument, view = ownerDocument.defaultView
  const resize = () => {
    const width = owner.clientWidth
    if (!width) return
    const nextColumns = Math.max(1, Math.min(10, Math.floor((width + 4) / 36)))
    if (pickerWidth.value !== width) closeCharacterOverlays()
    pickerWidth.value = width
    if (columns.value !== nextColumns) { invalidateNavigation(); columns.value = nextColumns }
    const flowChildren = [...owner.children].filter((element): element is HTMLElement => element instanceof ownerDocument.defaultView!.HTMLElement
      && !element.classList.contains('document-character-picker__overlay-anchor'))
    const chrome = flowChildren.reduce((height, element) => height + (element.classList.contains('document-character-picker__list') || element.classList.contains('document-character-picker__empty') ? 0 : element.offsetHeight), 0)
      + Math.max(0, flowChildren.length - 1) * 6
    const popup = owner.closest<HTMLElement>('.ribbon-component-popup'), popupStyle = popup && view?.getComputedStyle(popup)
    const popupLimit = popupStyle ? Number.parseFloat(popupStyle.maxHeight) : Number.NaN
    const padding = popupStyle ? ['paddingTop', 'paddingBottom', 'borderTopWidth', 'borderBottomWidth'].reduce((sum, key) => sum + (Number.parseFloat(popupStyle[key as keyof CSSStyleDeclaration] as string) || 0), 0) : 0
    const limit = Number.isFinite(popupLimit) ? popupLimit - padding : (view?.visualViewport?.height ?? view?.innerHeight ?? 800) - 32
    const nextHeight = Math.max(64, Math.min(200, Math.floor(limit - chrome)))
    if (nextHeight !== listHeight.value) { closeCharacterOverlays(); listHeight.value = nextHeight }
  }
  const observer = view?.ResizeObserver ? new view.ResizeObserver(resize) : undefined
  observer?.observe(owner); resize()
  const outside = (event: Event) => {
    const target = event.target as Node | null
    if (!variantMenuKey.value || !target || variantAnchor.value?.element.contains(target)) return
    const popup = variantPopup.value
    if (!popup?.contains(target)) closeCharacterOverlays()
  }
  const scroll = (event: Event) => {
    const target = event.target as Node | null
    // The variant palette has its own bounded scroll area; scrolling it keeps the palette open.
    if (target && variantPopup.value?.contains(target)) { closeHint(); return }
    closeScrolledOverlays()
  }
  const blur = () => closeCharacterOverlays()
  ownerDocument.addEventListener('pointerdown', outside, true)
  ownerDocument.addEventListener('focusin', outside, true)
  ownerDocument.addEventListener('scroll', scroll, true)
  view?.addEventListener('blur', blur); view?.addEventListener('resize', resize)
  cleanup(() => {
    observer?.disconnect(); ownerDocument.removeEventListener('pointerdown', outside, true); ownerDocument.removeEventListener('focusin', outside, true); ownerDocument.removeEventListener('scroll', scroll, true)
    view?.removeEventListener('blur', blur); view?.removeEventListener('resize', resize); closeCharacterOverlays()
  })
}, { flush: 'post' })
const variantPopup = ref<HTMLElement>()
onBeforeUnmount(() => { disposed = true; localeGeneration++; invalidateNavigation(); closeCharacterOverlays(); if (ownsPreferences) { localPreferences?.releaseStorage(); localPreferences?.$dispose() } })
</script>

<template>
  <ConfigProvider :theme="controlTheme">
    <section ref="root" class="document-character-picker" :style="pickerStyle" :dir="direction" :data-character-mode="mode" :aria-label="labels.list[mode]" @focusin="onPickerFocus" @keydown.esc="closeHint">
      <Form class="document-character-picker__search" :disabled="controlsDisabled" @submit.prevent>
        <FormItem no-style>
          <Input v-model:value="query" :aria-label="labels.search" :placeholder="labels.search" allow-clear :disabled="controlsDisabled"
            @compositionstart="searchComposing = true" @compositionend="searchComposing = false; commitSearch()">
            <template #prefix><Search :size="14" aria-hidden="true" /></template>
            <template #suffix><Spin v-if="localeLoading" size="small" /></template>
          </Input>
        </FormItem>
        <template v-if="mode === 'emoji'">
          <Tooltip :title="labels.random" :trigger="['hover', 'focus']"><Button type="text" class="document-character-picker__utility" :disabled="controlsDisabled" :aria-label="labels.random" @click="insertRandom"><template #icon><Shuffle :size="16" /></template></Button></Tooltip>
          <Popover :open="toneMenuOpen && !controlsDisabled" trigger="click" placement="bottomRight" @open-change="value => { if (!controlsDisabled || !value) toneMenuOpen = value }">
            <Tooltip :title="text('skin-tone', labels.skinTone)" :trigger="['hover', 'focus']"><Button type="text" class="document-character-picker__utility" icon-placement="end" :disabled="controlsDisabled" :aria-label="text('skin-tone', labels.skinTone)" data-tone-trigger="tone">{{ currentSkinTone.emoji }}<template #icon><ChevronDown :size="10" /></template></Button></Tooltip>
            <template #content>
              <Form class="document-character-picker__tone-menu" layout="vertical" :disabled="controlsDisabled" :style="pickerStyle" @submit.prevent @keydown.capture="onToneKeydown" @keydown.esc.stop.prevent="closeToneMenu(true)">
                <FormItem :label="text('skin-tone', labels.skinTone)">
                  <RadioGroup :value="preferences.skinTone" :disabled="controlsDisabled" size="small" @update:value="setSkinTone">
                    <Tooltip v-for="tone in skinToneOptions" :key="tone.value" :title="tone.title" :trigger="['hover', 'focus']"><RadioButton :value="tone.value" :disabled="controlsDisabled"><span>{{ tone.emoji }}</span><span class="document-character-picker__sr-only">{{ tone.title }}</span></RadioButton></Tooltip>
                  </RadioGroup>
                </FormItem>
              </Form>
            </template>
          </Popover>
        </template>
      </Form>
      <Alert v-if="localeError" type="error" show-icon :title="text('load-error', labels.loadError)"><template #action><Button size="small" :disabled="controlsDisabled" @click="loadLocale">{{ text('retry', labels.retry) }}</Button></template></Alert>
      <Listy v-if="rowModel.rows.length" ref="listRef" class="document-character-picker__list" :style="{ height: `${listHeight}px` }" :items="rowModel.rows" row-key="key" :height="listHeight" virtual :row-hoverable="false" :styles="listStyles" :aria-label="labels.list[mode]" @scroll="onScroll">
        <template #itemRender="row: DocumentCharacterRow">
          <div v-if="row.type === 'header'" class="document-character-picker__heading" :data-character-section="row.sectionKey">{{ row.title }}</div>
          <div v-else class="document-character-picker__row">
            <div v-for="item in row.items" :key="item.key" class="document-character-picker__cell">
              <Button type="text" :disabled="controlsDisabled" :aria-label="item.title" :aria-pressed="isActive(item)" :tabindex="focusedKey === item.key ? 0 : -1"
                :data-character-key="item.key" :data-character-value="item.value" :data-emoji-family="item.familyKey" :class="{ 'is-active': isActive(item) }"
                @focus="focusKey = item.key; showHint($event, item)" @blur="leaveHint" @mouseenter="showHint($event, item)" @mouseleave="leaveHint"
                @click="closeHint(); insert(item.value)" @keydown="onCharacterKeydown($event, item)">{{ item.value }}</Button>
              <Button v-if="item.variants?.length" type="text" class="document-character-picker__variants-trigger" :disabled="controlsDisabled"
                :aria-label="`${item.title}, ${labels.more}`" :data-variants-trigger="item.key" aria-haspopup="dialog" :aria-expanded="variantMenuKey === item.key"
                @focus="showHint($event, item, true)" @blur="leaveHint" @mouseenter="showHint($event, item, true)" @mouseleave="leaveHint"
                @click="openVariants($event, item)" @keydown.esc.stop.prevent="closeVariantMenu(item.key, true)"><template #icon><ChevronDown :size="10" /></template></Button>
            </div>
          </div>
        </template>
      </Listy>
      <div v-else class="document-character-picker__empty" :style="{ height: `${listHeight}px` }" role="status">{{ mode === 'emoji' ? labels.noResults : text('no-symbols', labels.noSymbols) }}</div>
      <Tooltip v-if="hint" :open="!controlsDisabled" :title="hint.title" :trigger="[]" placement="top" destroy-on-hidden
        :classes="{ root: 'document-character-picker__shared-hint' }" :styles="{ root: { pointerEvents: 'none' }, container: { pointerEvents: 'none' }, arrow: { pointerEvents: 'none' } }">
        <span class="document-character-picker__overlay-anchor" :style="hint.style" aria-hidden="true" />
      </Tooltip>
      <Popover v-if="variantItem && variantAnchor" :open="!controlsDisabled" :trigger="[]" placement="bottomRight" destroy-on-hidden>
        <span class="document-character-picker__overlay-anchor" :style="variantAnchor.style" aria-hidden="true" />
        <template #content>
          <div ref="variantPopup" class="document-character-picker__variants" :style="pickerStyle" role="dialog" :aria-label="variantItem.title"
            @keydown.esc.stop.prevent="closeVariantMenu(variantItem.key, true)">
            <Tooltip v-for="variant in variantItem.variants" :key="variant.emoji" :title="variantTitle(variant)" :trigger="['hover', 'focus']">
              <Button type="text" :disabled="controlsDisabled" :aria-label="variantTitle(variant)" :aria-pressed="variantActive(variant.emoji)" :data-character-variant="variant.emoji"
                :class="{ 'is-active': variantActive(variant.emoji) }" @click="insertVariant(variant, variantItem.key)">{{ variant.emoji }}</Button>
            </Tooltip>
          </div>
        </template>
      </Popover>
      <Form class="document-character-picker__categories" :disabled="controlsDisabled" @submit.prevent>
        <FormItem no-style>
          <Segmented v-if="mode === 'emoji' && pickerWidth >= 320" :value="committedQuery.trim() ? undefined : activeSection" :options="categoryOptions" block :disabled="controlsDisabled" :aria-label="text('category', labels.category)" @change="navigateSection" />
          <Select v-else :value="committedQuery.trim() ? undefined : activeSection" :options="mode === 'emoji' ? emojiCategoryOptions : symbolCategoryOptions" :disabled="controlsDisabled" :aria-label="text('category', labels.category)" @change="navigateSection" />
        </FormItem>
      </Form>
      <Form class="document-character-picker__custom" layout="vertical" :disabled="controlsDisabled" @submit.prevent>
        <FormItem :label="text('custom-character', labels.custom)">
          <SpaceCompact block>
            <Input v-model:value="custom" :disabled="controlsDisabled" :aria-label="text('custom-character', labels.custom)" :placeholder="text('custom-placeholder', labels.customPlaceholder)"
              @compositionstart="customComposing = true" @compositionend="customComposing = false" @press-enter="insertCustom" />
            <Button type="primary" :disabled="controlsDisabled || !custom.length || customComposing || searchComposing" @click="insertCustom()">{{ text('insert', labels.insert) }}</Button>
          </SpaceCompact>
        </FormItem>
      </Form>
    </section>
  </ConfigProvider>
</template>

<style scoped>
.document-character-picker { position: relative; display: flex; flex-direction: column; gap: 6px; width: 420px; min-width: 0; max-width: min(100%, calc(100vw - 40px)); color: var(--character-text); }
.document-character-picker > * { flex-shrink: 0; }
.document-character-picker__overlay-anchor { position: absolute; pointer-events: none; }
.document-character-picker__search { display: flex; align-items: center; gap: 4px; margin: 0; min-width: 0; }
.document-character-picker__search > :deep(.ant-input-affix-wrapper) { min-width: 0; flex: 1; }
.document-character-picker__utility.ant-btn { display: inline-flex; align-items: center; justify-content: center; flex: none; height: 32px; min-width: 32px; padding-inline: 4px; }
/* Clip virtual filler hit testing as well as painting after a large scroll. */
.document-character-picker__list { min-width: 0; height: 200px; overflow: hidden; clip-path: inset(0); overscroll-behavior: contain; }
.document-character-picker__heading { display: flex; align-items: center; height: 24px; padding-inline: 4px; color: var(--character-secondary-text); font-size: 12px; line-height: 24px; }
.document-character-picker__row { display: grid; grid-template-columns: repeat(var(--character-columns), minmax(0, 1fr)); align-items: center; gap: 4px; height: 32px; }
.document-character-picker__cell { position: relative; display: flex; align-items: center; justify-content: center; min-width: 0; height: 32px; }
.document-character-picker__cell :deep(.ant-btn), .document-character-picker__variants :deep(.ant-btn) { display: inline-flex; align-items: center; justify-content: center; width: 32px; max-width: 100%; height: 32px; padding: 0; border: 0; border-radius: 6px; font: 18px/1 'Segoe UI Emoji', 'Segoe UI Symbol', 'Microsoft YaHei', sans-serif; color: var(--character-text); }
.document-character-picker__cell :deep(.ant-btn:not(:disabled):hover), .document-character-picker__variants :deep(.ant-btn:not(:disabled):hover) { background: var(--character-hover); }
.document-character-picker__cell :deep(.ant-btn.is-active), .document-character-picker__variants :deep(.ant-btn.is-active) { background: var(--character-active); }
.document-character-picker__cell :deep(.ant-btn:disabled), .document-character-picker__variants :deep(.ant-btn:disabled) { color: var(--character-disabled-text); cursor: not-allowed; }
.document-character-picker__cell :deep(.ant-btn:not(:disabled):focus-visible), .document-character-picker__variants :deep(.ant-btn:not(:disabled):focus-visible) { outline: 1px solid var(--character-primary); outline-offset: -1px; }
.document-character-picker__cell :deep(.document-character-picker__variants-trigger.ant-btn) { position: absolute; inset-inline-end: 0; bottom: 0; width: 12px; min-width: 12px; height: 12px; padding: 0; border-radius: 3px; color: var(--character-secondary-text); background: var(--character-surface); }
.document-character-picker__variants { display: grid; width: 212px; max-width: calc(100vw - 48px); grid-template-columns: repeat(auto-fit, 32px); gap: 4px; max-height: min(272px, calc(100dvh - 64px)); overflow-y: auto; overflow-x: hidden; overscroll-behavior: contain; }
.document-character-picker__tone-menu { margin: 0; width: min(216px, calc(100vw - 48px)); }
.document-character-picker__tone-menu :deep(.ant-form-item) { margin-bottom: 0; }
.document-character-picker__tone-menu :deep(.ant-radio-group) { display: flex; flex-wrap: wrap; }
.document-character-picker__tone-menu :deep(.ant-radio-button-wrapper) { display: inline-flex; align-items: center; justify-content: center; }
.document-character-picker__tone-menu :deep(.ant-radio-button-wrapper) { padding-inline: 8px; font-family: 'Segoe UI Emoji', sans-serif; }
.document-character-picker__categories { padding-top: 4px; border-top: 1px solid var(--character-border); margin: 0; }
.document-character-picker__categories :deep(.ant-select) { width: 100%; }
.document-character-picker__categories :deep(.ant-segmented-item-label) { display: flex; align-items: center; justify-content: center; padding-inline: 4px; min-width: 28px; }
.document-character-picker__categories :deep(.ant-segmented-item-icon) { display: flex; align-items: center; margin-inline-end: 0; }
.document-character-picker__custom { margin: 0; }
.document-character-picker__custom :deep(.ant-form-item) { margin-bottom: 0; }
.document-character-picker__custom :deep(.ant-form-item-label) { padding-bottom: 3px; }
.document-character-picker__custom :deep(.ant-form-item-label > label) { font-size: 12px; }
.document-character-picker__custom :deep(.ant-input) { min-width: 0; }
.document-character-picker__empty { display: flex; align-items: center; justify-content: center; height: 200px; color: var(--character-secondary-text); font-size: 14px; }
.document-character-picker__sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; border: 0; }
</style>
