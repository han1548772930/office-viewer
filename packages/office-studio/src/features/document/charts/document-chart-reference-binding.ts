import type { WorkbookModel } from '../../../domain/model'
import { workbookExternalLinkTarget, workbookLinkQualifier } from '../../../domain/sheet-external-links'
import { readFormulaLexicalTokens } from '../../formula/formula-parser'
import { formatFormulaSheetQualifier, mapFormulaSheetQualifiers, readFormulaReferenceArea, readFormulaSheetQualifier } from '../../formula/formula-reference-areas'

const aggregates = new Set(['SUM', 'AVERAGE', 'AVERAGEA', 'COUNT', 'COUNTA', 'MAX', 'MAXA', 'MIN', 'MINA',
  'PRODUCT', 'STDEV', 'STDEVP', 'STDEV.P', 'STDEV.S', 'STDEVA', 'STDEVPA', 'VAR', 'VARP', 'VAR.P', 'VAR.S', 'VARA', 'VARPA'])

export function workbookName(value: string): string {
  return value.split(/[\\/]/u).at(-1)!.toLowerCase()
}

/** A path is part of the binding. A bare filename is usable only when unique. */
function sourceKey(value: string): string {
  const path = value.replace(/\\/gu, '/').replace(/^file:\/\/\/(?=[a-z]:\/)/iu, '')
  try { return decodeURI(path).toLowerCase() } catch { return path.toLowerCase() }
}

function cachedFileSlot(workbook: WorkbookModel, file: string): number | undefined {
  const key = sourceKey(file)
  let match: number | undefined
  for (const [index, link] of (workbook.externalLinks?.links ?? []).entries()) {
    const target = workbookExternalLinkTarget(link)
    if (!target || link.opaqueXml !== undefined) continue
    const candidate = sourceKey(target)
    if ((key.includes('/') ? candidate : workbookName(candidate)) !== key) continue
    if (match !== undefined) return
    match = index + 1
  }
  return match
}

export function chartCaption(caption: string, book: string) {
  const owner = /^((?:[^[]*[\\/])?)\[([^\]]+)\](.*)$/u.exec(caption)
  const name = owner?.[3] ?? caption
  const external = owner && (owner[1] || owner[2]!.toLowerCase() !== book)
  return { prefix: caption.slice(0, caption.length - name.length), sheets: name.split(':'), external: !!external }
}

function sheetList(workbook: WorkbookModel, caption: string): string[] {
  const slot = workbookLinkQualifier(caption)
  const names = slot ? workbook.externalLinks?.links[slot.slot - 1]?.sheetNames : workbook.sheets.map(sheet => sheet.name)
  const parts = (slot?.sheetName ?? caption).split(':')
  if (!names || parts.length !== 2) throw new RangeError('图表三维引用缺少工作表目录。')
  const indexes = parts.map(part => {
    const target = part.toLowerCase()
    const found = names.findIndex(name => name.toLowerCase() === target)
    if (found < 0 || names.some((name, index) => index !== found && name.toLowerCase() === target)) {
      throw new RangeError('图表三维引用的工作表端点已失效。')
    }
    return found
  })
  const start = Math.min(...indexes), end = Math.max(...indexes)
  return names.slice(start, end + 1).map(name => slot ? '[' + slot.slot + ']' + name : name)
}

/** Only a direct aggregate argument can be expanded into adjacent references.
 * Keep this projection inside the read session. The DOCX stores its 3-D token. */
function expandIntervals(formula: string, workbook: WorkbookModel): string {
  const tokens = readFormulaLexicalTokens(formula)
  const stack: Array<string | undefined> = []
  let output = '', copied = 0, remaining = 32768 - formula.length
  for (const [index, token] of tokens.entries()) {
    const previous = tokens[index - 1], next = tokens[index + 1]
    if (token.kind === 'leftParen') {
      stack.push(previous?.kind === 'identifier' && !previous.sheetName ? previous.text.toUpperCase().replace(/^_XLFN\./u, '') : undefined)
      continue
    }
    if (token.kind === 'rightParen') { stack.pop(); continue }
    if (token.kind !== 'reference' && token.kind !== 'range') continue
    const area = readFormulaReferenceArea(formula, token.position)?.area
    if (!area?.threeDimensional) continue
    if (!area.sheetName || area.endSheetName || !aggregates.has(stack.at(-1) ?? '')
      || previous?.kind !== 'leftParen' && previous?.kind !== 'separator'
      || next?.kind !== 'rightParen' && next?.kind !== 'separator') {
      throw new RangeError('图表三维引用必须作为聚合函数的独立参数。')
    }
    const address = token.text.slice(area.qualifier.length)
    const sheets = sheetList(workbook, area.sheetName)
    if (sheets.length * (address.length + 2) > remaining + token.text.length + 1) throw new RangeError('图表三维引用超出公式预算。')
    const replacement = sheets.map(name => formatFormulaSheetQualifier(name) + address).join(',')
    remaining -= replacement.length - token.text.length
    if (remaining < 0) throw new RangeError('图表三维引用超出公式预算。')
    output += formula.slice(copied, token.position) + replacement
    copied = token.endPosition
  }
  return output + formula.slice(copied)
}

/** Resolve only the selected file and cached links carried by its own model. */
export function chartWorkbookFormula(input: string, fileName: string, workbook: WorkbookModel): string {
  let formula = input.trim().replace(/^=/u, '').trimStart()
  const owner = readFormulaSheetQualifier(formula, 0), source = workbookName(fileName)
  const selected = (file: string) => sourceKey(file) === sourceKey(fileName)
    || !/[\\/]/u.test(file) && workbookName(file) === source
  // A workbook-scoped name may have a path without a bracketed sheet.
  // Resolve that path against the same link slots as ordinary cell ranges.
  if (owner) {
    const qualified = /^((?:[^[]*[\\/])?)\[([^\]]+)\]$/u.exec(owner.sheetName)
    const file = qualified ? qualified[1]! + qualified[2]! : !owner.external
      && (selected(owner.sheetName) || /[\\/]/u.test(owner.sheetName) && /\.xls[xmb]?$/iu.test(owner.sheetName))
      ? owner.sheetName : undefined
    if (file && !workbookLinkQualifier(owner.sheetName)) {
      if (selected(file)) formula = formula.slice(owner.end)
      else {
        const slot = cachedFileSlot(workbook, file)
        if (!slot) throw new RangeError('所选工作簿无法解析原生图表引用。')
        formula = '[' + slot + ']!' + formula.slice(owner.end)
      }
    }
  }
  let interval = false
  formula = mapFormulaSheetQualifiers(formula, qualifier => {
    interval ||= qualifier.threeDimensional
    if (!qualifier.external || workbookLinkQualifier(qualifier.sheetName)) return qualifier.sheetName
    const link = /^((?:[^[]*[\\/])?)\[([^\]]+)\](.*)$/u.exec(qualifier.sheetName)
    if (!link) return null
    const file = link[1]! + link[2]!
    if (selected(file)) return link[3] || null
    const slot = cachedFileSlot(workbook, file)
    return slot ? '[' + slot + ']' + link[3] : null
  })
  return '=' + (interval ? expandIntervals(formula, workbook) : formula)
}
