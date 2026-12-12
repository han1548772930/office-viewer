import type { SheetHyperlinkWorkbook } from './sheet-hyperlink.ts'
import { readFormulaDefinedNames } from '../formula/formula-defined-names.ts'

export type LinkEditorKind = 'link' | 'range' | 'worksheet' | 'definedName'
export interface LinkEditorOption { label: string; value: string }
export function hyperlinkEditorKind(target: string): LinkEditorKind {
  if (!target.startsWith('#')) return 'link'
  const params = new URLSearchParams(target.slice(1))
  if (params.has('unitid')) return 'link' // Preserve cross-workbook URIs verbatim.
  if (params.has('rangeid')) return 'definedName'
  if (params.has('gid') && !params.has('range')) return 'worksheet'
  return 'range'
}
export function hyperlinkRangeTarget(value: string, sheetId: string): string {
  const input = value.trim()
  if (!input || input.startsWith('#')) return input
  return input.includes('!') ? `#${input}` : `#gid=${encodeURIComponent(sheetId)}&range=${encodeURIComponent(input)}`
}
export function hyperlinkEditorOptions(workbook: SheetHyperlinkWorkbook, visible: (sheetId: string) => boolean) {
  const sheets = workbook.sheets.filter(sheet => visible(sheet.id))
  const allowed = new Set(sheets.map(sheet => sheet.id))
  const worksheet = sheets.map(sheet => ({ label: sheet.name, value: `#gid=${encodeURIComponent(sheet.id)}` }))
  let names: ReturnType<typeof readFormulaDefinedNames>
  try { names = readFormulaDefinedNames(workbook) } catch (error) {
    if (error instanceof RangeError) return { worksheet, definedName: [] as LinkEditorOption[] }
    throw error
  }
  const definedName = names.flatMap(name => {
    if (!name.expression || name.record.hidden || name.owner && !allowed.has(name.owner)) return []
    const id = typeof name.record.id === 'string' ? name.record.id : name.name
    return [{ label: name.name, value: `#rangeid=${encodeURIComponent(id)}${name.owner ? `&gid=${encodeURIComponent(name.owner)}` : ''}` }]
  })
  return { worksheet, definedName }
}

/** Keep the stored URI intact until the user edits the human-readable address. */
export function hyperlinkRangeLabel(target: string, sheets: readonly LinkEditorOption[]): string {
  if (hyperlinkEditorKind(target) !== 'range') return target
  if (!target.includes('=')) return target.slice(1)
  const params = new URLSearchParams(target.slice(1)), id = params.get('gid'), range = params.get('range')
  if (!range) return target
  if (!id) return range
  const sheet = sheets.find(item => item.value === `#gid=${encodeURIComponent(id)}`)
  if (!sheet) return target
  const name = /^[a-zA-Z_][a-zA-Z0-9_]*$/.test(sheet.label) ? sheet.label : `'${sheet.label.replaceAll("'", "''")}'`
  return `${name}!${range}`
}
