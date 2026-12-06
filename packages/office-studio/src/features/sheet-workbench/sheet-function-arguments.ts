import { parseFormula } from '../formula/formula-parser.ts'
import { buildSheetFunctionFormula, type SheetFunctionEntry } from './sheet-function-catalog.ts'
import type { SheetFunctionParameter } from './sheet-function-metadata.ts'
import { sheetExternalFormulaForSyntax, type SheetExternalFormulaLocation } from './sheet-formula-external-reference.ts'

export interface SheetFunctionArgumentSlot { id: string; parameter: SheetFunctionParameter; repeatGroup?: number }
export interface SheetFunctionArgumentLayout { prefix: readonly SheetFunctionParameter[]; repeat: readonly SheetFunctionParameter[]; suffix: readonly SheetFunctionParameter[]; maximumGroups: number }

/** Retains a required final LAMBDA/calculation after optional repeated inputs. */
export function sheetFunctionArgumentLayout(entry: SheetFunctionEntry): SheetFunctionArgumentLayout {
  const start = entry.parameters.findIndex(parameter => parameter.repeat)
  if (start < 0) return { prefix: entry.parameters, repeat: [], suffix: [], maximumGroups: 0 }
  let end = start
  while (end + 1 < entry.parameters.length && entry.parameters[end + 1]!.repeat) end++
  const prefix = entry.parameters.slice(0, start), repeat = entry.parameters.slice(start, end + 1), suffix = entry.parameters.slice(end + 1)
  return { prefix, repeat, suffix, maximumGroups: Math.max(0, Math.floor((entry.maximum - prefix.length - suffix.length) / repeat.length)) }
}
export function sheetFunctionArgumentSlots(entry: SheetFunctionEntry, groupCount: number): SheetFunctionArgumentSlot[] {
  const layout = sheetFunctionArgumentLayout(entry)
  const minimumGroups = layout.repeat.some(parameter => parameter.required) ? 1 : 0
  if (!Number.isSafeInteger(groupCount) || groupCount < minimumGroups || groupCount > layout.maximumGroups) throw new Error('重复参数组数量无效。')
  const slots: SheetFunctionArgumentSlot[] = layout.prefix.map((parameter, index) => ({ id: `prefix:${index}`, parameter }))
  for (let group = 0; group < groupCount; group++) for (let index = 0; index < layout.repeat.length; index++) {
    slots.push({ id: `repeat:${group}:${index}`, parameter: layout.repeat[index]!, repeatGroup: group })
  }
  slots.push(...layout.suffix.map((parameter, index) => ({ id: `suffix:${index}`, parameter })))
  return slots
}

/** Split only outer arguments; preserve quoted sheets, strings, array constants
 * and escaped structured-reference headers without rewriting their source. */
export function splitSheetFunctionArguments(text: string, externalReferences?: readonly SheetExternalFormulaLocation[]): string[] {
  if (!text.trim()) return []
  parseFormula(sheetExternalFormulaForSyntax(`=__ARGUMENTS__(${text})`, externalReferences))
  const result: string[] = []
  let start = 0, parentheses = 0, brackets = 0, braces = 0, quote: '"' | "'" | undefined
  for (let index = 0; index < text.length; index++) {
    const character = text[index]!
    if (quote) {
      if (character === quote) { if (text[index + 1] === quote) index++; else quote = undefined }
      continue
    }
    if (brackets && character === "'") { if (text[index + 1] !== undefined) index++; continue }
    if (character === '"' || character === "'") { quote = character; continue }
    if (character === '(') parentheses++
    else if (character === ')') parentheses--
    else if (character === '[') brackets++
    else if (character === ']') brackets--
    else if (character === '{') braces++
    else if (character === '}') braces--
    else if (character === ',' && !parentheses && !brackets && !braces) { result.push(text.slice(start, index).trim()); start = index + 1 }
  }
  result.push(text.slice(start).trim())
  return result
}

export function sheetFunctionGroupsForArguments(entry: SheetFunctionEntry, count: number): number {
  const layout = sheetFunctionArgumentLayout(entry)
  if (!layout.repeat.length) return 0
  return Math.min(layout.maximumGroups, Math.max(layout.repeat.some(parameter => parameter.required) ? 1 : 0,
    Math.ceil((count - layout.prefix.length - layout.suffix.length) / layout.repeat.length)))
}
/** Preserve slot identity while using the same omitted-group and trailing-empty
 * rules as the formula that will be inserted. Partial drafts are allowed here. */
export function sheetFunctionArgumentValues(slots: readonly SheetFunctionArgumentSlot[],
  values: Readonly<Record<string, string>>): Array<{ id: string; text: string }> {
  const nonemptyGroups = new Set<number>()
  for (const slot of slots) if (slot.repeatGroup !== undefined && values[slot.id]?.trim()) nonemptyGroups.add(slot.repeatGroup)
  const args: Array<{ id: string; text: string }> = []
  for (const slot of slots) {
    if (slot.repeatGroup !== undefined && !nonemptyGroups.has(slot.repeatGroup)) continue
    args.push({ id: slot.id, text: values[slot.id]?.trim() ?? '' })
  }
  while (args.length && !args.at(-1)!.text) args.pop()
  return args
}
export function joinSheetFunctionArguments(entry: SheetFunctionEntry, slots: readonly SheetFunctionArgumentSlot[],
  values: Readonly<Record<string, string>>, externalReferences?: readonly SheetExternalFormulaLocation[]): string {
  for (const slot of slots) if (slot.parameter.required && !values[slot.id]?.trim()) throw new Error(`请输入${slot.parameter.name}。`)
  const text = sheetFunctionArgumentValues(slots, values).map(argument => argument.text).join(',')
  buildSheetFunctionFormula(entry.name, text, externalReferences)
  return text
}
