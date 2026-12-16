<script setup lang="ts">
import { computed, inject, nextTick, ref, shallowRef, useId, watch } from 'vue'
import { Alert, Button, Checkbox, ColorPicker, Form, FormItem, Input, InputNumber, Select, Tooltip } from 'antdv-next'
import { ArrowDown, ArrowLeft, ArrowUp, Grid2X2, GripVertical, Plus, Trash2, X } from 'lucide-vue-next'
import type { CellRange, SheetConditionalFormatFormulaAnchor, SheetConditionalFormatRule, SheetConditionalFormatType, SheetConditionalFormatValueConfig } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { conditionalFormatFormulaAnchor, reanchorConditionalFormatRule } from '../../features/conditional-formatting/conditional-format-formulas.ts'
import { conditionalFormatAverageEditorOperator, conditionalFormatAverageRuleOperator, conditionalFormatEditorFormula, conditionalFormatEditorText, conditionalFormatRuleListForScope, mergeConditionalFormatRuleDraft, moveConditionalFormatRuleDraft,
  prependConditionalFormatRuleDraft, removeConditionalFormatRuleDraft, type ConditionalFormatRuleListScope } from '../../features/conditional-formatting/conditional-format-rule-editor.ts'
import { assertSheetConditionalFormatRuleSnapshot, type SheetConditionalFormatSubmitResult } from '../../features/conditional-formatting/conditional-format-command.ts'
import { QUICK_CONDITIONAL_DATA_BAR, type ConditionalFormatPanelInitialType } from '../../features/conditional-formatting/quick-conditional-formatting.ts'
import { conditionalIconPresets } from '../../features/conditional-formatting/conditional-icon-presets.ts'
import { conditionalIconSequence, createConditionalIconConfig, validateConditionalIconConfig, validateConditionalThreshold } from '../../features/conditional-formatting/icon-set-config.ts';
import SheetConditionalFormulaInput from './SheetConditionalFormulaInput.vue'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import type { ConditionalOperandSession } from '../../features/sheet-workbench/sheet-conditional-operand.ts'
import ConditionalIcon from './ConditionalIcon.vue'
import ConditionalThresholdInput from './ConditionalThresholdInput.vue'
import SheetConditionalRangeSelector from './SheetConditionalRangeSelector.vue'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme.ts'
import { parseSheetAddress } from '../../features/sheet-workbench/sheet-workbench.ts'
import type { SheetFormulaReferenceCanvasState } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'

const props = defineProps<{ open: boolean; rules: SheetConditionalFormatRule[]; defaultRange: string; selectionRanges?: readonly CellRange[]; initialType?: ConditionalFormatPanelInitialType;
  disabled?: boolean; canCreate?: boolean; canEditRule?: (rule: SheetConditionalFormatRule) => boolean;
  canApplyRules?: (rules: readonly SheetConditionalFormatRule[]) => boolean;
  submit: (rules: readonly SheetConditionalFormatRule[]) => SheetConditionalFormatSubmitResult }>()
const emit = defineEmits<{ 'update:open': [value: boolean]; closed: []; preview: [ranges: readonly CellRange[]] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const themeStyle = useRibbonTheme()
const controlId = useId()
const defaultStyle = { fill: '#e8ecfc', fontColor: '#2f56ef' }
const defaultScaleColors = { minimum: '#d0d9fb', midpoint: '#7790f3', maximum: '#2e55ef' }
const defaultHighlightOperators = { text: 'containsText', number: 'between', timePeriod: 'yesterday', duplicateValues: '', uniqueValues: '' }
const draftId = ref<string | null>(null)
const editing = ref(false)
const ruleType = ref<SheetConditionalFormatType>('highlightCell')
const highlightSubtype = ref<'text' | 'number' | 'timePeriod' | 'duplicateValues' | 'uniqueValues'>('text')
const iconSet = ref('3Arrows')
const rank = ref(10)
const rankPercent = ref(false)
const showValue = ref(true)
const reverseIcons = ref(false)
type IconConfig = NonNullable<NonNullable<SheetConditionalFormatRule['config']>['icons']>[number]
const iconThresholds = ref<IconConfig[]>(createConditionalIconConfig('3Arrows'))
const minimum = ref<SheetConditionalFormatValueConfig>({ type: 'min' })
const midpoint = ref<SheetConditionalFormatValueConfig>({ type: 'percentile', value: 50 })
const maximum = ref<SheetConditionalFormatValueConfig>({ type: 'max' })
const useMidpoint = ref(false)
const isGradient = ref(false)
const positiveColor = ref<string>(QUICK_CONDITIONAL_DATA_BAR.positiveColor)
const negativeColor = ref<string>(QUICK_CONDITIONAL_DATA_BAR.nativeColor)
const draftRanges = ref('A1')
const sidebar = ref<HTMLElement>()
const rangePickerOpen = ref(false)
const rangePickerGeneration = ref(0)
const rangePicker = ref<InstanceType<typeof SheetConditionalRangeSelector>>()
const draftOrigin = ref<SheetConditionalFormatFormulaAnchor>()
const operator = ref('containsText')
const standardDeviations = ref(0)
const formula1 = ref('')
const formula2 = ref('100')
const fill = ref(defaultStyle.fill)
const fontColor = ref(defaultStyle.fontColor)
const useFill = ref(true)
const useFontColor = ref(true)
const minimumColor = ref(defaultScaleColors.minimum)
const midpointColor = ref(defaultScaleColors.midpoint)
const maximumColor = ref(defaultScaleColors.maximum)
const bold = ref(false)
const italic = ref(false)
const underline = ref(false)
const strike = ref(false)
const stopIfTrue = ref(false)
const error = ref('')
const localRules = ref<SheetConditionalFormatRule[]>([])
const ruleListScope = ref<ConditionalFormatRuleListScope>('worksheet')
const ime = useSheetMenuComposition(), composing = ime.composing
const hoveredId = ref(''), focusedId = ref(''), draggedId = ref(''), dropTargetId = ref('')
const actionsDisabled = computed(() => Boolean(props.disabled || composing.value || rangePickerOpen.value))
const scopedRules = computed(() => conditionalFormatRuleListForScope(localRules.value, ruleListScope.value, props.selectionRanges?.at(-1)))
const visibleRules = computed(() => scopedRules.value.filter(rule => props.canEditRule?.(rule) ?? true))
const editorDisabled = computed(() => Boolean(props.disabled || draftId.value !== null
  && !localRules.value.some(rule => rule.id === draftId.value && (props.canEditRule?.(rule) ?? true))))
const operandSession = shallowRef<ConditionalOperandSession>()
function setOperand(session?: ConditionalOperandSession): void {
  if (session && (!props.open || !editing.value || editorDisabled.value || rangePickerOpen.value || composing.value)) return
  if (session) rangePickerGeneration.value++
  operandSession.value = session
}
watch([() => props.open, editing, editorDisabled, rangePickerOpen, composing, draftId, ruleType, highlightSubtype], () => {
  operandSession.value = undefined
}, { flush: 'sync' })
const canvasPicking = computed(() => rangePickerOpen.value || Boolean(operandSession.value && props.open && editing.value && !editorDisabled.value && !composing.value))
const rangeCanvas = computed<SheetFormulaReferenceCanvasState | undefined>(() => {
  const picker = rangePicker.value, generation = rangePickerGeneration.value
  const session = operandSession.value
  if (session && canvasPicking.value && !rangePickerOpen.value) {
    return { owner: `${controlId}:conditional-operand:${generation}`, guides: session.operand.guides, replacing: session.operand.replacing,
      canSelect: () => canvasPicking.value && operandSession.value === session && session.current() }
  }
  if (!props.open || !rangePickerOpen.value || !picker || editorDisabled.value) return undefined
  return { owner: `${controlId}:conditional-range:${generation}`, guides: picker.guides, replacing: picker.activeRow,
    canSelect: () => props.open && rangePickerOpen.value && rangePickerGeneration.value === generation && !editorDisabled.value && !picker.composing }
})
const canClearList = computed(() => !actionsDisabled.value && !!scopedRules.value.length
  && scopedRules.value.every(rule => props.canEditRule?.(rule) ?? true)
  && candidateAllowed(removeConditionalFormatRuleDraft(localRules.value, scopedRules.value.map(rule => rule.id))))
const movesAllowed = computed(() => new Map(visibleRules.value.map((rule, index) => [rule.id, {
  up: moveAllowed(rule.id, visibleRules.value[index - 1]?.id), down: moveAllowed(rule.id, visibleRules.value[index + 1]?.id),
}] as const)))
const ruleListScopeOptions = computed(() => [
  { value: 'worksheet', label: t('conditional.scope.worksheet', '工作表') },
  { value: 'selection', label: t('conditional.scope.selection', '当前选区') },
])
const previewIcons = computed(() => conditionalIconSequence({ icons: iconThresholds.value, reverse: reverseIcons.value }))
const needsSecondValue = computed(() => operator.value === 'between' || operator.value === 'notBetween')
const operatorOptions = computed(() => [
  ['between', t('conditional.operator.between', '介于')],
  ['notBetween', t('conditional.operator.notBetween', '不介于')],
  ['equal', t('conditional.operator.equal', '等于')],
  ['notEqual', t('conditional.operator.notEqual', '不等于')],
  ['greaterThan', t('conditional.operator.greaterThan', '大于')],
  ['greaterThanOrEqual', t('conditional.operator.greaterThanOrEqual', '大于或等于')],
  ['lessThan', t('conditional.operator.lessThan', '小于')],
  ['lessThanOrEqual', t('conditional.operator.lessThanOrEqual', '小于或等于')],
].map(([value, label]) => ({ value, label })))
const typeOptions = [
  ['highlightCell', '突出显示单元格规则'], ['top10', '排名和平均值规则'], ['dataBar', '数据条规则'],
  ['colorScale', '色阶规则'], ['expression', '公式规则'], ['iconSet', '图标集规则'],
].map(([value, label]) => ({ value, label }))
const iconSetOptions = Object.keys(conditionalIconPresets).map(value => ({ value, label: iconSetLabel(value) }))
const individualIconOptions = [{ value: 'EMPTY_ICON_TYPE:', label: '无图标' }, ...Object.entries(conditionalIconPresets).flatMap(([type, icons]) => icons.map((icon, index) => ({ value: `${type}:${index}`, label: `${iconSetLabel(type)} ${index + 1} ${icon.symbol}` })))]
const visualRule = computed(() => ['dataBar', 'colorScale', 'iconSet'].includes(ruleType.value))
const styleRule = computed(() => ruleType.value === 'highlightCell' || ruleType.value === 'top10' || ruleType.value === 'expression' || ruleType.value === 'office')
const typeNeedsValue = computed(() => ruleType.value === 'expression' || ruleType.value === 'highlightCell' && (highlightSubtype.value === 'number' || highlightSubtype.value === 'text' && !['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors'].includes(operator.value)))
const formulaLabel = computed(() => ruleType.value === 'expression' ? '公式' : highlightSubtype.value === 'number' ? t('conditional.value-formula', '数值或公式') : highlightSubtype.value === 'timePeriod' ? '日期期间' : '匹配内容')
const formulaBasis = computed(() => {
  const hasFormula = ruleType.value === 'expression' || ruleType.value === 'highlightCell' && highlightSubtype.value === 'number'
    && [formula1.value, ...(needsSecondValue.value ? [formula2.value] : [])].some(value => !Number.isFinite(Number(value.trim().replace(/^=/, ''))))
    || visualRule.value && [minimum.value, maximum.value, ...(useMidpoint.value ? [midpoint.value] : []), ...iconThresholds.value.map(icon => icon.value)].some(value => value.type === 'formula')
  if (!hasFormula) return undefined
  try {
    const origin = draftOrigin.value ?? conditionalFormatFormulaAnchor({ ranges: parseRanges(draftRanges.value) })
    return origin ? `公式以 ${formatCell(origin.row, origin.col)} 为基准，其他单元格按相对引用计算。` : undefined
  } catch { return undefined }
})

function resetConditionInputs() {
  const type = ruleType.value, subtype = highlightSubtype.value
  operator.value = type === 'highlightCell' ? defaultHighlightOperators[subtype] : type === 'top10' ? 'isNotBottom' : ''
  formula1.value = type === 'expression' ? '=' : type === 'highlightCell' && subtype === 'number' ? '10' : ''
  formula2.value = '100'
}
watch([ruleType, highlightSubtype], resetConditionInputs, { flush: 'sync' })

watch(() => props.open, open => {
  ime.reset(); hoveredId.value = ''; focusedId.value = ''; clearDrag()
  rangePickerOpen.value = false
  emit('preview', [])
  if (!open) return
  ruleListScope.value = 'worksheet'
  localRules.value = props.rules.map(cloneRule).sort((left, right) => left.priority - right.priority)
  error.value = ''
  if (props.initialType) {
    newRule(props.initialType)
    return
  }
  if (localRules.value.length) {
    selectRule(localRules.value[0]!)
    editing.value = false
    return
  }
  newRule()
  editing.value = false
}, { immediate: true })

function newRule(initialType: ConditionalFormatPanelInitialType = 'create', range = props.defaultRange) {
  editing.value = true
  draftId.value = null
  draftOrigin.value = undefined
  ruleType.value = initialType === 'create' ? 'highlightCell' : initialType
  highlightSubtype.value = 'text'
  resetConditionInputs()
  draftRanges.value = range || 'A1'
  standardDeviations.value = 0
  fill.value = defaultStyle.fill
  fontColor.value = defaultStyle.fontColor
  useFill.value = true
  useFontColor.value = true
  minimumColor.value = defaultScaleColors.minimum
  midpointColor.value = defaultScaleColors.midpoint
  maximumColor.value = defaultScaleColors.maximum
  bold.value = false
  italic.value = false
  underline.value = false
  strike.value = false
  stopIfTrue.value = false
  rank.value = 10
  rankPercent.value = false
  showValue.value = true
  reverseIcons.value = false
  iconSet.value = '3Arrows'
  iconThresholds.value = createConditionalIconConfig(iconSet.value)
  minimum.value = { type: 'min' }
  midpoint.value = { type: 'percentile', value: 50 }
  maximum.value = { type: 'max' }
  useMidpoint.value = false
  isGradient.value = false
  positiveColor.value = QUICK_CONDITIONAL_DATA_BAR.positiveColor
  negativeColor.value = QUICK_CONDITIONAL_DATA_BAR.nativeColor
  error.value = ''
}

function createRule() {
  if (actionsDisabled.value || props.canCreate === false) return
  newRule('create', props.selectionRanges?.map(formatRange).join(';') || props.defaultRange)
}
function editRule(rule: SheetConditionalFormatRule) {
  if (actionsDisabled.value || props.canEditRule?.(rule) === false) return
  clearDrag(); selectRule(rule)
}
function candidateAllowed(rules: readonly SheetConditionalFormatRule[]): boolean {
  return !actionsDisabled.value && (props.canApplyRules?.(rules) ?? true)
}
function permissionError(): void {
  error.value = t('conditional.error.permission', '当前用户没有编辑规则全部应用范围或调整相关优先级的权限。')
}

function selectRule(rule: SheetConditionalFormatRule) {
  editing.value = true
  draftId.value = rule.id
  draftOrigin.value = conditionalFormatFormulaAnchor(rule)
  ruleType.value = rule.type === 'office' ? 'office' : rule.type === 'expression' || rule.subType === 'formula' ? 'expression'
    : rule.type === 'average' || rule.subType === 'average' || rule.type === 'top10' || rule.subType === 'rank' ? 'top10'
      : ['cellIs', 'highlightCell', 'containsText', 'notContainsText', 'beginsWith', 'endsWith', 'duplicateValues', 'uniqueValues', 'timePeriod'].includes(rule.type) ? 'highlightCell' : rule.type
  highlightSubtype.value = rule.subType === 'text' || ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(rule.type) ? 'text'
    : rule.subType === 'timePeriod' || rule.type === 'timePeriod' ? 'timePeriod'
      : rule.subType === 'duplicateValues' || rule.type === 'duplicateValues' ? 'duplicateValues'
        : rule.subType === 'uniqueValues' || rule.type === 'uniqueValues' ? 'uniqueValues' : 'number'
  draftRanges.value = rule.ranges.map(formatRange).join(';')
  operator.value = ['notContainsText', 'beginsWith', 'endsWith'].includes(rule.type) ? rule.type : rule.operator || (highlightSubtype.value === 'text' ? 'containsText' : 'greaterThan')
  formula1.value = highlightSubtype.value === 'text' ? String(rule.value ?? rule.formula1)
    : rule.formula1 || (ruleType.value === 'expression' && typeof rule.value === 'string' ? rule.value : '')
  formula2.value = rule.formula2 ?? '1'
  fill.value = rule.style.fill ?? '#ffffff'
  fontColor.value = rule.style.fontColor ?? '#1f2937'
  useFill.value = rule.style.fill !== undefined
  useFontColor.value = rule.style.fontColor !== undefined
  minimumColor.value = rule.config?.thresholds?.[0]?.color ?? defaultScaleColors.minimum
  midpointColor.value = (rule.config?.thresholds?.length === 3 ? rule.config.thresholds[1]?.color : undefined) ?? defaultScaleColors.midpoint
  maximumColor.value = rule.config?.thresholds?.at(-1)?.color ?? defaultScaleColors.maximum
  bold.value = rule.style.bold ?? false
  italic.value = rule.style.italic ?? false
  underline.value = rule.style.underline ?? false
  strike.value = rule.style.strike ?? false
  stopIfTrue.value = rule.stopIfTrue
  rank.value = Number(rule.value) || 10
  rankPercent.value = rule.isPercent ?? false
  standardDeviations.value = rule.stdDev ?? 0
  if (rule.type === 'top10' || rule.subType === 'rank') operator.value = rule.isBottom ? 'isBottom' : 'isNotBottom'
  if (rule.type === 'average' || rule.subType === 'average') operator.value = conditionalFormatAverageEditorOperator(rule.operator) ?? 'greaterThanAverage'
  showValue.value = rule.config?.isShowValue ?? true
  iconSet.value = rule.config?.iconSet ?? rule.config?.icons?.[0]?.iconType ?? '3Arrows'
  minimum.value = { ...(rule.type === 'colorScale' ? rule.config?.thresholds?.[0]?.value : rule.config?.min) ?? { type: 'min' } }
  maximum.value = { ...(rule.type === 'colorScale' ? rule.config?.thresholds?.at(-1)?.value : rule.config?.max) ?? { type: 'max' } }
  midpoint.value = { ...(rule.config?.thresholds?.length === 3 ? rule.config.thresholds[1]?.value : undefined) ?? { type: 'percentile', value: 50 } }
  useMidpoint.value = rule.config?.thresholds?.length === 3
  isGradient.value = rule.config?.isGradient ?? false
  positiveColor.value = rule.config?.positiveColor ?? QUICK_CONDITIONAL_DATA_BAR.positiveColor
  negativeColor.value = rule.config?.nativeColor ?? QUICK_CONDITIONAL_DATA_BAR.nativeColor
  reverseIcons.value = rule.config?.reverse ?? false
  iconThresholds.value = rule.config?.icons?.map(icon => ({ ...icon, value: { ...icon.value } })) ?? createConditionalIconConfig(iconSet.value)
  error.value = ''
}

function saveDraft(): boolean {
  if (actionsDisabled.value || editorDisabled.value) return false
  try {
    const ranges = parseRanges(draftRanges.value)
    const existingIndex = localRules.value.findIndex(rule => rule.id === draftId.value)
    const previous = existingIndex >= 0 ? localRules.value[existingIndex] : undefined
    const previousStyle = previous?.style ?? {}
    const style = visualRule.value ? previousStyle : {
      fill: useFill.value ? fill.value : undefined,
      fontColor: useFontColor.value ? fontColor.value : undefined,
      bold: bold.value || previousStyle.bold !== undefined ? bold.value : undefined,
      italic: italic.value || previousStyle.italic !== undefined ? italic.value : undefined,
      underline: underline.value || previousStyle.underline !== undefined ? underline.value : undefined,
      strike: strike.value || previousStyle.strike !== undefined ? strike.value : undefined,
    }
    const secondFormula = needsSecondValue.value ? formula2.value : undefined
    const normalizedType = ruleType.value === 'highlightCell'
      ? highlightSubtype.value === 'number' ? 'cellIs' : highlightSubtype.value === 'text' ? operator.value === 'notContainsText' ? 'notContainsText' : operator.value === 'beginsWith' ? 'beginsWith' : operator.value === 'endsWith' ? 'endsWith' : 'containsText' : highlightSubtype.value
      : ruleType.value === 'top10' && conditionalFormatAverageRuleOperator(operator.value) !== undefined ? 'average' : ruleType.value === 'expression' ? 'expression' : ruleType.value
    const normalizedSubType = ruleType.value === 'highlightCell' ? highlightSubtype.value : ruleType.value === 'top10' ? normalizedType === 'average' ? 'average' : 'rank' : ruleType.value === 'expression' ? 'formula' : undefined
    if (normalizedType === 'expression' && !formula1.value.trim().replace(/^=/, '')) throw new TypeError('请输入条件公式。')
    if (normalizedType === 'top10' && (!Number.isInteger(rank.value) || rank.value < 1 || rank.value > (rankPercent.value ? 100 : 1000))) throw new RangeError('排名项数无效。')
    if (ruleType.value === 'iconSet') validateConditionalIconConfig({ icons: iconThresholds.value })
    else if (visualRule.value) {
      const thresholds = [minimum.value, maximum.value, ...(ruleType.value === 'colorScale' && useMidpoint.value ? [midpoint.value] : [])]
      for (const threshold of thresholds) validateConditionalThreshold(threshold, ruleType.value === 'dataBar')
    }
    const id = draftId.value ?? crypto.randomUUID()
    const text = conditionalFormatEditorText(formula1.value, previous)
    const nextRule = reanchorConditionalFormatRule(mergeConditionalFormatRuleDraft(previous, {
      id, type: normalizedType, ranges, operator: ruleType.value === 'office' ? previous?.operator ?? '' : ruleType.value === 'top10'
        ? conditionalFormatAverageRuleOperator(operator.value) ?? 'greaterThan' : operator.value,
      ...(draftOrigin.value ? { formulaAnchor: { ...draftOrigin.value } } : {}),
      subType: normalizedSubType,
      formula1: ruleType.value === 'office' ? previous?.formula1 ?? '' : normalizedSubType === 'text' ? text.formula1
        : normalizedType === 'expression' && previous?.formula1 === '' && typeof previous.value === 'string' ? '' : conditionalFormatEditorFormula(formula1.value, previous?.formula1),
      formula2: ruleType.value === 'office' ? previous?.formula2 : secondFormula === undefined ? undefined : conditionalFormatEditorFormula(secondFormula, previous?.formula2),
      value: ruleType.value === 'office' ? previous?.value : normalizedType === 'top10' ? rank.value : normalizedSubType === 'text' ? text.value
        : normalizedType === 'expression' && typeof previous?.value === 'string' ? conditionalFormatEditorFormula(formula1.value, previous.formula1 || previous.value) : previous?.value,
      isBottom: normalizedType === 'top10' ? operator.value === 'isBottom' : previous?.isBottom,
      isPercent: normalizedType === 'top10' ? rankPercent.value : previous?.isPercent,
      stdDev: normalizedType === 'office' ? previous?.stdDev : normalizedType === 'average' && !['equalAverage', 'notEqualAverage'].includes(operator.value) ? standardDeviations.value : undefined,
      config: ruleType.value === 'dataBar' ? { min: { ...minimum.value }, max: { ...maximum.value }, isGradient: isGradient.value, positiveColor: positiveColor.value, nativeColor: negativeColor.value, isShowValue: showValue.value }
        : ruleType.value === 'colorScale' ? { thresholds: [{ value: { ...minimum.value }, color: minimumColor.value }, ...(useMidpoint.value ? [{ value: { ...midpoint.value }, color: midpointColor.value }] : []), { value: { ...maximum.value }, color: maximumColor.value }] }
          : ruleType.value === 'iconSet' ? { iconSet: iconSet.value, isShowValue: showValue.value, reverse: reverseIcons.value, icons: iconThresholds.value.map(icon => ({ ...icon, value: { ...icon.value } })) }
            : ruleType.value === 'office' ? previous?.config : undefined,
      style, priority: existingIndex < 0 ? localRules.value[0]?.priority ?? 1 : localRules.value[existingIndex]!.priority,
      stopIfTrue: stopIfTrue.value,
    }), ranges)
    assertSheetConditionalFormatRuleSnapshot(nextRule, previous)
    const next = existingIndex < 0 ? prependConditionalFormatRuleDraft(localRules.value, nextRule)
      : localRules.value.map(rule => rule.id === id ? nextRule : rule)
    if (!candidateAllowed(next)) { permissionError(); return false }
    localRules.value = next
    selectRule(localRules.value.find(rule => rule.id === id)!)
    editing.value = false
    error.value = ''
    return true
  } catch (reason) {
    error.value = reason instanceof Error ? reason.message : t('conditional.error.invalid', '条件格式规则无效。')
    return false
  }
}

function removeRule(id: string | readonly string[]) {
  if (actionsDisabled.value) return
  const wasEditing = editing.value
  const removed = new Set(typeof id === 'string' ? [id] : id)
  const nextRules = removeConditionalFormatRuleDraft(localRules.value, id)
  if (localRules.value.some(rule => removed.has(rule.id) && props.canEditRule?.(rule) === false) || !candidateAllowed(nextRules)) { permissionError(); return }
  clearDrag(); localRules.value = nextRules
  if (draftId.value === null || !removed.has(draftId.value)) return
  const next = visibleRules.value[0]
  if (next) {
    selectRule(next)
    editing.value = wasEditing
    return
  }
  newRule()
  editing.value = wasEditing
}

function moveRule(id: string, offset: -1 | 1) {
  const target = visibleRules.value[visibleRules.value.findIndex(rule => rule.id === id) + offset]
  if (!target || !moveAllowed(id, target.id)) return
  localRules.value = moveConditionalFormatRuleDraft(localRules.value, id, offset, target.id)
  error.value = ''
}

function moveAllowed(id: string, targetId: string | undefined): boolean {
  if (!targetId || id === targetId || actionsDisabled.value) return false
  const from = visibleRules.value.findIndex(rule => rule.id === id), to = visibleRules.value.findIndex(rule => rule.id === targetId)
  return from >= 0 && to >= 0 && candidateAllowed(moveConditionalFormatRuleDraft(localRules.value, id, to > from ? 1 : -1, targetId))
}
function clearDrag(): void { draggedId.value = ''; dropTargetId.value = '' }
function startRuleDrag(id: string, event: DragEvent): void {
  const rule = visibleRules.value.find(rule => rule.id === id)
  if (!rule || actionsDisabled.value || props.canEditRule?.(rule) === false) { event.preventDefault(); return }
  draggedId.value = id; dropTargetId.value = ''; hoveredId.value = ''; focusedId.value = ''
  if (event.dataTransfer) { event.dataTransfer.effectAllowed = 'move'; event.dataTransfer.setData('text/plain', id) }
}
function dragRuleOver(id: string, event: DragEvent): void {
  const allowed = moveAllowed(draggedId.value, id)
  dropTargetId.value = allowed ? id : ''
  if (event.dataTransfer) event.dataTransfer.dropEffect = allowed ? 'move' : 'none'
}
function dropRule(id: string): void {
  const from = visibleRules.value.findIndex(rule => rule.id === draggedId.value), to = visibleRules.value.findIndex(rule => rule.id === id)
  if (moveAllowed(draggedId.value, id)) {
    localRules.value = moveConditionalFormatRuleDraft(localRules.value, draggedId.value, to > from ? 1 : -1, id)
    error.value = ''
  }
  clearDrag()
}
function closePanel(): void {
  if (composing.value || rangePickerOpen.value || !props.open) return
  clearDrag()
  emit('preview', [])
  emit('update:open', false)
  emit('closed')
}
function guardCompositionKey(event: KeyboardEvent): void {
  if (ime.blocked(event) && ['Enter', 'Escape'].includes(event.key)) event.stopPropagation()
}
function panelKeydown(event: KeyboardEvent): void {
  event.stopPropagation()
  if (event.key !== 'Escape' || event.defaultPrevented) return
  event.preventDefault()
  if (canvasPicking.value) cancelRangePick()
  else closePanel()
}

function openRangePick(): void {
  if (!props.open || !editing.value || actionsDisabled.value || editorDisabled.value) return
  rangePickerGeneration.value++
  rangePickerOpen.value = true
}
function cancelRangePick(): void {
  if (operandSession.value) { setOperand(); return }
  if (!rangePicker.value?.composing) rangePickerOpen.value = false
}
function acceptPickedRange(value: string): void {
  if (!rangePickerOpen.value || editorDisabled.value || rangePicker.value?.composing) return
  draftRanges.value = value
  cancelRangePick()
}
function pickRange(owner: string, range: GridRange, append = false): void {
  const pick = rangeCanvas.value
  if (!pick || pick.owner !== owner || pick.canSelect?.(range) === false) return
  if (operandSession.value) { operandSession.value.accept(range); return }
  rangePicker.value?.pickRange({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }, append)
}
function afterRangePickerClose(): void {
  void nextTick(() => {
    if (props.open && editing.value && !rangePickerOpen.value && !editorDisabled.value) {
      sidebar.value?.querySelector<HTMLElement>('[data-conditional-range-pick]')?.focus()
    }
  })
}
defineExpose({ rangePickerOpen: canvasPicking, rangeCanvas, pickRange, cancelRangePick })
watch([() => props.open, () => props.disabled, composing, ruleListScope], () => {
  if (!props.open || actionsDisabled.value) clearDrag()
  hoveredId.value = ''; focusedId.value = ''
})
watch([() => props.open, () => props.disabled, composing, editing, draftRanges, hoveredId, focusedId, visibleRules, draggedId], () => {
  if (!props.open || actionsDisabled.value || draggedId.value) { emit('preview', []); return }
  if (editing.value) {
    try { emit('preview', parseRanges(draftRanges.value)) } catch { emit('preview', []) }
    return
  }
  const rule = visibleRules.value.find(rule => rule.id === (hoveredId.value || focusedId.value))
  emit('preview', rule?.ranges ?? [])
}, { immediate: true })

function apply() {
  if (actionsDisabled.value) return
  error.value = ''
  if (editing.value && !saveDraft()) return
  if (!candidateAllowed(localRules.value)) { permissionError(); return }
  try {
    const result = props.submit(localRules.value.map(cloneRule))
    if (!result.accepted) { error.value = result.error; return }
    closePanel()
  } catch (reason) {
    error.value = reason instanceof Error ? reason.message : t('conditional.error.apply', '无法应用条件格式，草稿已保留。')
  }
}

function returnToRules() {
  if (actionsDisabled.value) return
  editing.value = false
  error.value = ''
}

function changeIconSet(value: unknown) {
  iconSet.value = String(value)
  iconThresholds.value = createConditionalIconConfig(iconSet.value)
}
function changeIndividualIcon(icon: IconConfig, value: unknown) {
  const [type, id] = String(value).split(':')
  if (!type || id === undefined) return
  icon.iconType = type
  icon.iconId = id
}

function parseRanges(value: string): CellRange[] {
  const ranges = value.split(/[;,]/).map(token => token.trim()).filter(Boolean).map(token => {
    const range = parseSheetAddress(token, { rowCount: 1_048_576, columnCount: 16_384 })?.range
    if (!range) throw new TypeError(t('conditional.error.range', '范围格式无效。'))
    return { startRow: range.startRow, startCol: range.startColumn, endRow: range.endRow, endCol: range.endColumn }
  })
  if (!ranges.length) throw new TypeError(t('conditional.error.range', '范围格式无效。'))
  return ranges
}

function formatRange(range: CellRange): string {
  const start = formatCell(range.startRow, range.startCol)
  const end = formatCell(range.endRow, range.endCol)
  return start === end ? start : `${start}:${end}`
}

function formatCell(row: number, column: number): string {
  let letters = ''
  for (let value = column + 1; value; value = Math.floor((value - 1) / 26)) letters = String.fromCharCode((value - 1) % 26 + 65) + letters
  return `${letters}${row + 1}`
}

function iconSetLabel(value: string): string {
  return ({ '3Arrows': '三向箭头', '3ArrowsGray': '三向灰箭头', '4Arrows': '四向箭头', '4ArrowsGray': '四向灰箭头', '5Arrows': '五向箭头', '5ArrowsGray': '五向灰箭头', '3Triangles': '三角形', '3TrafficLights1': '交通灯', '3Signs': '标志', '3TrafficLights2': '交通灯 2', '4RedToBlack': '红至黑', '4TrafficLights': '四向交通灯', '3Symbols': '符号', '3Symbols2': '符号 2', '3Flags': '旗帜', '4Rating': '四级评级', '5Rating': '五级评级', '5Quarters': '五级进度', '_5Felling': '五级表情', '5Boxes': '五级方格', '3Stars': '星级', EMPTY_ICON_TYPE: '无图标' } as Record<string, string>)[value] ?? value
}

function cloneRule(rule: SheetConditionalFormatRule): SheetConditionalFormatRule {
  return cloneModel(rule)
}
</script>

<template>
  <aside v-if="open" ref="sidebar" class="conditional-sidebar" :style="themeStyle" :aria-label="t('conditional.title', '条件格式')"
    @compositionstart.capture="ime.start" @compositionend.capture="ime.end" @keydown.capture="guardCompositionKey" @keydown="panelKeydown">
    <header class="conditional-sidebar-header">
      <h2>{{ t('conditional.title', '条件格式') }}</h2>
      <Button v-if="!composing" type="text" size="small" :disabled="rangePickerOpen" :aria-label="t('common.close', '关闭')" @click="closePanel"><X :size="16" /></Button>
    </header>
    <div class="conditional-panel">
      <aside v-if="!editing" class="conditional-rule-list" :aria-label="t('conditional.rules', '规则')">
        <Form layout="vertical" class="conditional-rule-scope" @submit.prevent>
          <FormItem :label="t('conditional.scope.label', '显示规则范围')" :html-for="`${controlId}-scope`">
            <Select :id="`${controlId}-scope`" v-model:value="ruleListScope" :disabled="actionsDisabled" :aria-label="t('conditional.scope.label', '显示规则范围')" :options="ruleListScopeOptions" />
          </FormItem>
        </Form>
        <div class="conditional-rule-actions">
          <Button size="small" type="primary" :disabled="actionsDisabled || canCreate === false" @click="createRule"><Plus :size="14" />{{ t('conditional.add', '新建规则') }}</Button>
          <Button size="small" danger :disabled="!canClearList" @click="removeRule(scopedRules.map(rule => rule.id))"><Trash2 :size="14" />{{ t('conditional.clear-list', '清除列表规则') }}</Button>
        </div>
        <Alert v-if="scopedRules.length > visibleRules.length" type="info" :title="t('conditional.protected-rules', '部分规则受保护，仅显示可编辑的规则。')" show-icon />
        <p v-if="!scopedRules.length" class="conditional-empty">{{ ruleListScope === 'selection' ? t('conditional.empty-selection', '当前选区没有条件格式规则。') : t('conditional.empty', '此工作表还没有条件格式规则。') }}</p>
        <div v-for="rule in visibleRules" :key="rule.id" class="conditional-rule-row" :data-rule-id="rule.id" :class="{ 'conditional-drop-target': dropTargetId === rule.id }"
          @pointerenter="hoveredId = rule.id" @pointerleave="hoveredId = ''" @focusin="focusedId = rule.id" @focusout="focusedId = ''"
          @dragover.prevent="dragRuleOver(rule.id, $event)" @drop.prevent="dropRule(rule.id)">
          <Tooltip :title="t('conditional.drag', '拖动调整规则顺序')"><Button type="text" size="small" :disabled="actionsDisabled" :draggable="!actionsDisabled" :aria-label="t('conditional.drag', '拖动调整规则顺序')" @dragstart="startRuleDrag(rule.id, $event)" @dragend="clearDrag"><GripVertical :size="14" /></Button></Tooltip>
          <Button class="conditional-rule-select" type="text" :disabled="actionsDisabled" :aria-pressed="draftId === rule.id" @click="editRule(rule)">
            <span class="conditional-rule-summary">
              <span><template v-if="rule.type === 'dataBar'">{{ t('conditional.quick.data-bar', '数据条') }}</template>
              <template v-else-if="rule.type === 'iconSet'">{{ t('conditional.quick.icon-set', '图标集') }} · {{ iconSetLabel(rule.config?.iconSet ?? rule.config?.icons?.[0]?.iconType ?? '3Arrows') }}</template>
              <template v-else>{{ t(`conditional.operator.${rule.operator}`, rule.operator) }} {{ rule.formula1 }}<template v-if="rule.formula2"> – {{ rule.formula2 }}</template></template></span>
              <span class="conditional-rule-range">{{ rule.ranges.map(formatRange).join(';') }}</span>
            </span>
          </Button>
          <Tooltip :title="t('conditional.move-up', '上移规则')"><Button type="text" size="small" :disabled="!movesAllowed.get(rule.id)?.up" :aria-label="t('conditional.move-up', '上移规则')" @click="moveRule(rule.id, -1)"><ArrowUp :size="14" /></Button></Tooltip>
          <Tooltip :title="t('conditional.move-down', '下移规则')"><Button type="text" size="small" :disabled="!movesAllowed.get(rule.id)?.down" :aria-label="t('conditional.move-down', '下移规则')" @click="moveRule(rule.id, 1)"><ArrowDown :size="14" /></Button></Tooltip>
          <Tooltip :title="t('conditional.delete', '删除规则')"><Button type="text" size="small" danger :disabled="actionsDisabled" :aria-label="t('conditional.delete', '删除规则')" @click="removeRule(rule.id)"><Trash2 :size="14" /></Button></Tooltip>
        </div>
      </aside>
      <Form v-else layout="vertical" class="conditional-rule-editor" :disabled="editorDisabled || rangePickerOpen" @submit.prevent>
        <Button type="text" class="conditional-back" :disabled="actionsDisabled" @click="returnToRules"><ArrowLeft :size="14" />{{ t('conditional.rules', '规则') }}</Button>
        <FormItem :label="t('conditional.range', '应用范围')" :extra="formulaBasis">
          <Input v-model:value="draftRanges" :readonly="rangePickerOpen" :aria-label="t('conditional.range', '应用范围')">
            <template #suffix>
              <Button data-conditional-range-pick type="text" size="small" :disabled="actionsDisabled || editorDisabled"
                :aria-label="t('sheets-formula-ui.rangeSelector.buttonTooltip', '选择范围')" @click="openRangePick"><Grid2X2 :size="16" /></Button>
            </template>
          </Input>
        </FormItem>
        <FormItem v-if="ruleType !== 'office'" label="规则类型" :html-for="`${controlId}-rule-type`">
          <Select :id="`${controlId}-rule-type`" v-model:value="ruleType" aria-label="规则类型" :options="typeOptions" />
        </FormItem>
        <Alert v-else type="info" title="原有条件规则" description="保留原有条件，可调整应用范围、格式和顺序。" show-icon />
        <FormItem v-if="ruleType === 'highlightCell'" label="条件类型" :html-for="`${controlId}-highlight-subtype`">
          <Select :id="`${controlId}-highlight-subtype`" v-model:value="highlightSubtype" aria-label="条件类型" :options="[{value:'text',label:'文本'},{value:'number',label:'数值'},{value:'timePeriod',label:'日期期间'},{value:'duplicateValues',label:'重复值'},{value:'uniqueValues',label:'唯一值'}]" />
        </FormItem>
        <FormItem v-if="ruleType === 'highlightCell' && highlightSubtype === 'number'" :label="t('conditional.operator', '条件')" :html-for="`${controlId}-number-operator`">
          <Select :id="`${controlId}-number-operator`" v-model:value="operator" :options="operatorOptions" />
        </FormItem>
        <FormItem v-if="ruleType === 'highlightCell' && highlightSubtype === 'text'" label="文本条件" :html-for="`${controlId}-text-operator`">
          <Select :id="`${controlId}-text-operator`" v-model:value="operator" aria-label="文本条件" :options="[{value:'containsText',label:'包含'},{value:'notContainsText',label:'不包含'},{value:'beginsWith',label:'开头为'},{value:'endsWith',label:'结尾为'},{value:'equal',label:'等于'},{value:'notEqual',label:'不等于'},{value:'containsBlanks',label:'包含空白'},{value:'notContainsBlanks',label:'不包含空白'},{value:'containsErrors',label:'包含错误'},{value:'notContainsErrors',label:'不包含错误'}]" />
        </FormItem>
        <FormItem v-if="ruleType === 'top10'" label="排名类型" :html-for="`${controlId}-rank-operator`">
          <Select :id="`${controlId}-rank-operator`" v-model:value="operator" :options="[{value:'isNotBottom',label:'前几项'},{value:'isBottom',label:'后几项'},{value:'greaterThanAverage',label:'高于平均值'},{value:'greaterThanOrEqualAverage',label:'高于或等于平均值'},{value:'lessThanAverage',label:'低于平均值'},{value:'lessThanOrEqualAverage',label:'低于或等于平均值'},{value:'equalAverage',label:'等于平均值'},{value:'notEqualAverage',label:'不等于平均值'}]" />
        </FormItem>
        <div v-if="typeNeedsValue || ruleType === 'highlightCell' && highlightSubtype === 'timePeriod'" class="conditional-values">
          <FormItem :label="formulaLabel" :html-for="`${controlId}-period`">
            <Select :id="`${controlId}-period`" v-if="ruleType === 'highlightCell' && highlightSubtype === 'timePeriod'" v-model:value="operator" :aria-label="formulaLabel" :options="[{value:'yesterday',label:'昨天'},{value:'today',label:'今天'},{value:'tomorrow',label:'明天'},{value:'last7Days',label:'最近 7 天'},{value:'lastWeek',label:'上周'},{value:'thisWeek',label:'本周'},{value:'nextWeek',label:'下周'},{value:'lastMonth',label:'上月'},{value:'thisMonth',label:'本月'},{value:'nextMonth',label:'下月'}]" />
            <SheetConditionalFormulaInput v-else-if="ruleType === 'expression' || highlightSubtype === 'number'" v-model:value="formula1"
              :label="formulaLabel" :disabled="editorDisabled || rangePickerOpen" @operand="setOperand" />
            <Input v-else v-model:value="formula1" :aria-label="formulaLabel" /></FormItem>
          <FormItem v-if="ruleType === 'highlightCell' && highlightSubtype === 'number' && needsSecondValue" :label="t('conditional.second-value-formula', '第二个数值或公式')">
            <SheetConditionalFormulaInput v-model:value="formula2" :label="t('conditional.second-value-formula', '第二个数值或公式')"
              :disabled="editorDisabled || rangePickerOpen" @operand="setOperand" /></FormItem>
        </div>
        <div v-if="ruleType === 'top10' && (operator === 'isNotBottom' || operator === 'isBottom')" class="conditional-values"><FormItem label="项数"><InputNumber v-model:value="rank" :min="1" :max="1000" /></FormItem><FormItem :label="null"><Checkbox v-model:checked="rankPercent">百分比</Checkbox></FormItem></div>
        <FormItem v-if="ruleType === 'top10' && ['greaterThanAverage', 'greaterThanOrEqualAverage', 'lessThanAverage', 'lessThanOrEqualAverage'].includes(operator)" label="标准差倍数" help="0 表示直接比较平均值；1、2、3 表示偏离平均值相应倍数的总体标准差。"><InputNumber v-model:value="standardDeviations" :min="0" :max="4294967295" :precision="0" /></FormItem>
        <div v-if="ruleType === 'dataBar' || ruleType === 'colorScale'" class="conditional-rule-editor">
          <ConditionalThresholdInput @operand="setOperand" v-model:value="minimum" :disabled="editorDisabled" boundary="min" :automatic="ruleType === 'dataBar'" label="最小值" />
          <template v-if="ruleType === 'colorScale'">
            <Checkbox v-model:checked="useMidpoint">使用中间值</Checkbox>
            <ConditionalThresholdInput @operand="setOperand" v-if="useMidpoint" v-model:value="midpoint" :disabled="editorDisabled" label="中间值" />
          </template>
          <ConditionalThresholdInput @operand="setOperand" v-model:value="maximum" :disabled="editorDisabled" boundary="max" :automatic="ruleType === 'dataBar'" label="最大值" />
          <div v-if="ruleType === 'dataBar'" class="conditional-colors"><FormItem label="正值颜色"><ColorPicker v-model:value="positiveColor" value-format="hex" /></FormItem><FormItem label="负值颜色"><ColorPicker v-model:value="negativeColor" value-format="hex" /></FormItem></div>
          <template v-if="ruleType === 'dataBar'"><FormItem :label="null"><Checkbox v-model:checked="isGradient">渐变填充</Checkbox></FormItem><FormItem :label="null"><Checkbox v-model:checked="showValue">显示数值</Checkbox></FormItem></template>
          <div v-else class="conditional-colors"><FormItem label="最小值颜色"><ColorPicker v-model:value="minimumColor" value-format="hex" /></FormItem><FormItem v-if="useMidpoint" label="中间值颜色"><ColorPicker v-model:value="midpointColor" value-format="hex" /></FormItem><FormItem label="最大值颜色"><ColorPicker v-model:value="maximumColor" value-format="hex" /></FormItem></div>
        </div>
        <div v-if="ruleType === 'iconSet'" class="conditional-rule-editor">
          <FormItem label="图标集" :html-for="`${controlId}-icon-set`">
            <Select :id="`${controlId}-icon-set`" :value="iconSet" :options="iconSetOptions" @update:value="changeIconSet" />
          </FormItem>
          <div class="conditional-icon-preview" :aria-label="iconSetLabel(iconSet)"><ConditionalIcon v-for="(icon, index) in previewIcons" :key="index" :icon-type="icon.iconType ?? 'EMPTY_ICON_TYPE'" :icon-id="icon.iconId ?? ''" /></div>
          <div v-for="(threshold, index) in iconThresholds" :key="index" class="conditional-icon-threshold">
            <FormItem :label="`图标 ${index + 1}`" :html-for="`${controlId}-icon-${index}`">
              <Select :id="`${controlId}-icon-${index}`" :value="`${threshold.iconType}:${threshold.iconId}`" :options="individualIconOptions" @update:value="changeIndividualIcon(threshold, $event)" />
            </FormItem>
            <FormItem v-if="index < iconThresholds.length - 1" label="比较" :html-for="`${controlId}-icon-operator-${index}`">
              <Select :id="`${controlId}-icon-operator-${index}`" v-model:value="threshold.operator" :options="[{value:'greaterThanOrEqual',label:'大于或等于'},{value:'greaterThan',label:'大于'}]" />
            </FormItem>
            <ConditionalThresholdInput @operand="setOperand" v-if="index < iconThresholds.length - 1" v-model:value="threshold.value" :disabled="editorDisabled" :label="`阈值 ${index + 1}`" />
            <span v-else class="conditional-hint">其余值使用此图标。</span>
          </div>
          <FormItem :label="null"><Checkbox v-model:checked="showValue">显示数值</Checkbox></FormItem><FormItem :label="null"><Checkbox v-model:checked="reverseIcons">反转图标顺序</Checkbox></FormItem>
        </div>
        <div v-if="styleRule" class="conditional-colors">
          <FormItem :label="null"><Checkbox v-model:checked="useFill">{{ t('conditional.fill', '填充') }}</Checkbox><ColorPicker v-model:value="fill" :disabled="editorDisabled || !useFill" value-format="hex" :aria-label="t('conditional.fill', '填充')" /></FormItem>
          <FormItem :label="null"><Checkbox v-model:checked="useFontColor">{{ t('conditional.font-color', '文字颜色') }}</Checkbox><ColorPicker v-model:value="fontColor" :disabled="editorDisabled || !useFontColor" value-format="hex" :aria-label="t('conditional.font-color', '文字颜色')" /></FormItem>
          <FormItem :label="null"><Checkbox v-model:checked="bold">{{ t('conditional.bold', '加粗') }}</Checkbox></FormItem>
          <FormItem :label="null"><Checkbox v-model:checked="italic">斜体</Checkbox></FormItem><FormItem :label="null"><Checkbox v-model:checked="underline">下划线</Checkbox></FormItem><FormItem :label="null"><Checkbox v-model:checked="strike">删除线</Checkbox></FormItem>
        </div>
        <FormItem v-if="!visualRule" :label="null"><Checkbox v-model:checked="stopIfTrue">{{ t('conditional.stop-if-true', '匹配后停止') }}</Checkbox></FormItem>
        <Button type="primary" :disabled="actionsDisabled || editorDisabled" @click="saveDraft">{{ draftId ? t('conditional.update', '更新规则') : t('conditional.save-rule', '保存规则') }}</Button>
      </Form>
      <Alert v-if="error" type="error" :title="error" show-icon role="alert" />
    </div>
    <footer class="conditional-sidebar-footer">
      <Button :disabled="composing || rangePickerOpen" @click="closePanel">{{ t('common.cancel', '取消') }}</Button>
      <Button type="primary" :disabled="actionsDisabled || editing && editorDisabled || !candidateAllowed(localRules)" @click="apply">{{ t('common.apply', '应用') }}</Button>
    </footer>
  </aside>
  <SheetConditionalRangeSelector ref="rangePicker" :open="rangePickerOpen" :draft="draftRanges"
    :disabled="editorDisabled" :parse-ranges="parseRanges" :format-range="formatRange" @confirm="acceptPickedRange" @cancel="cancelRangePick" @closed="afterRangePickerClose" />
</template>

<style scoped>
.conditional-sidebar { display: flex; flex: 1; flex-direction: column; min-width: 0; min-height: 0; border-inline-start: 1px solid var(--ribbon-border); color: var(--ribbon-text); background: var(--ribbon-background); }
.conditional-sidebar-header, .conditional-sidebar-footer { display: flex; flex: none; align-items: center; gap: 8px; padding: 12px; }
.conditional-sidebar-header { justify-content: space-between; padding-block-end: 8px; }
.conditional-sidebar-header h2 { margin: 0; font-size: 16px; font-weight: 500; }
.conditional-sidebar-footer { justify-content: flex-end; border-block-start: 1px solid var(--ribbon-border); }
.conditional-panel { display: grid; flex: 1; align-content: start; min-height: 0; padding: 0 12px 12px; overflow: auto; }
.conditional-rule-list, .conditional-rule-editor { display: grid; align-content: start; gap: 10px; min-width: 0; }
.conditional-rule-scope :deep(.ant-form-item) { margin-bottom: 0; }
.conditional-rule-actions { display: flex; flex-wrap: wrap; gap: 8px; }
.conditional-empty { margin: 0; padding: 12px 0; color: var(--ribbon-text-secondary); font-size: 12px; }
.conditional-rule-row { display: grid; grid-template-columns: auto minmax(0, 1fr) auto auto auto; gap: 4px; align-items: center; }
.conditional-drop-target { outline: 2px solid var(--ribbon-primary); outline-offset: 2px; }
.conditional-rule-select.ant-btn { min-width: 0; height: auto; justify-content: flex-start; overflow: hidden; padding: 6px 8px; border: 1px solid var(--ribbon-border); background: var(--ribbon-background); color: var(--ribbon-text); text-align: left; text-overflow: ellipsis; white-space: nowrap; }
.conditional-rule-select.ant-btn:not(:disabled):hover { background: var(--ribbon-hover-background); }
.conditional-rule-select.ant-btn[aria-pressed="true"] { border-color: var(--ribbon-primary); background: var(--ribbon-active-background); color: var(--ribbon-primary); }
.conditional-rule-select.ant-btn:focus-visible { outline: 2px solid var(--ribbon-primary); outline-offset: 2px; }
.conditional-rule-summary { display: grid; gap: 3px; min-width: 0; max-width: 100%; overflow: hidden; }
.conditional-rule-summary > span { overflow: hidden; text-overflow: ellipsis; }
.conditional-rule-range { color: var(--ribbon-text-secondary); font-size: 12px; }
.conditional-rule-editor :deep(.ant-form-item) { min-width: 0; margin-bottom: 0; }
.conditional-back { justify-self: start; padding-inline: 0; }
.conditional-values, .conditional-colors { display: flex; flex-wrap: wrap; align-items: end; gap: 10px; }
.conditional-values > :deep(.ant-form-item) { flex: 1; min-width: 0; }
.conditional-colors > :deep(.ant-form-item) { flex: 1; min-width: 0; }
.conditional-colors :deep(.ant-color-picker-trigger) { width: 100%; }
.conditional-icon-preview { display: flex; align-items: center; gap: 4px; min-height: 28px; }
.conditional-icon-swatch { font-size: 11px; color: var(--ribbon-text-secondary); }
.conditional-icon-threshold { display: grid; gap: 8px; padding-block: 10px; border-top: 1px solid var(--ribbon-border); }
.conditional-hint { color: var(--ribbon-text-secondary); font-size: 12px; }
@media (max-width: 620px) { .conditional-panel { grid-template-columns: minmax(0, 1fr); } }
</style>
