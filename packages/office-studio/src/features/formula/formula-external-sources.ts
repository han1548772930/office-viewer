import { createBlankSheet, createCell, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { workbookExternalLinkTarget, workbookLinkQualifier, type WorkbookExternalCell, type WorkbookExternalLink, type WorkbookExternalLinks } from '../../domain/sheet-external-links.ts'
import { DateSystem } from '../sheet-workbench/number-format-engine/date-system.ts'
import { excelDateTimePartsToSerial } from '../sheet-workbench/number-format-engine/serial-date.ts'
import { parseFormulaBindingExpression } from './formula-parser.ts'
import type { FormulaNode, FormulaStructuredReferenceNode } from './formula-types.ts'
import { resolveFormulaStructuredRange } from './formula-structured-references.ts'

// These sheets exist only inside the formula resolver: never insert them into a
// model, Canvas, worksheet tabs, collaboration snapshot or formula writeback.
const sources = new WeakMap<WorkbookExternalLinks, Map<string, SpreadsheetSheet | null>>()
const linkedSheetPrefix = '\u0000linked-workbook:'

function readableExternalSheetCache(link: WorkbookExternalLink | undefined, sheetId: number) {
  if (!link?.sheetNames[sheetId] || link.opaqueXml !== undefined) return
  const cache = link.sheets.find(sheet => sheet.sheetId === sheetId)
  return cache && (!cache.refreshError || cache.cells.length) ? cache : undefined
}

/** Check a projected sheet's identity without materializing or reading cached cells. */
export function hasFormulaExternalSheetId(book: WorkbookModel, id: string): boolean {
  if (!id.startsWith(linkedSheetPrefix)) return false
  const match = /^([1-9]\d{0,6}):(0|[1-9]\d{0,4})$/u.exec(id.slice(linkedSheetPrefix.length))
  return !!match && !!readableExternalSheetCache(book.externalLinks?.links[Number(match[1]) - 1], Number(match[2]))
}

// Native externalCell t="d" stores an ISO calendar value, unrelated to the
// browser's locale. Convert only at the calculation boundary, leaving XML and
// lexical precision in the source DTO unchanged.
function externalDateSerial(text: string, date1904: boolean): number | null {
  const parts = /^(\d{4})-(\d{2})-(\d{2})(?:T([01]\d|2[0-3]):([0-5]\d)(?::([0-5]\d)(\.\d+)?)?)?(?:Z|([+-])(0\d|1[0-4]):([0-5]\d))?$/u.exec(text.trim())
  if (!parts || parts[3] === '00' || parts[9] === '14' && parts[10] !== '00') return null
  let year = Number(parts[1]), month = Number(parts[2]), day = Number(parts[3])
  let hours = Number(parts[4] ?? 0), minutes = Number(parts[5] ?? 0)
  const seconds = Number(parts[6] ?? 0), fractionalSecond = Number(parts[7] ?? 0)
  const offset = (parts[8] === '-' ? -1 : 1) * (Number(parts[9] ?? 0) * 60 + Number(parts[10] ?? 0))
  if (offset) {
    // Shift real calendar days before applying Excel's discontinuity at day 60.
    const date = new Date(0)
    date.setUTCFullYear(year, month - 1, day)
    if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null
    date.setUTCHours(hours, minutes - offset, 0, 0)
    year = date.getUTCFullYear(); month = date.getUTCMonth() + 1; day = date.getUTCDate()
    hours = date.getUTCHours(); minutes = date.getUTCMinutes()
  }
  if (year > 9999) return null
  return excelDateTimePartsToSerial({ year, month, day, hours, minutes, seconds, fractionalSecond },
    { dateSystem: date1904 ? DateSystem.Date1904 : DateSystem.Date1900 })
}

function linkedScalar(cell: WorkbookExternalCell, date1904: boolean): { value: import('../../domain/model.ts').CellScalar; type: string } {
  if (cell.value === undefined || cell.value === '' && (cell.kind === 'n' || cell.kind === 'b')) return { value: null, type: 'empty' }
  if (cell.kind === 'd') {
    const value = externalDateSerial(cell.value, date1904)
    return value === null ? { value: '#VALUE!', type: 'error' } : { value, type: 'number' }
  }
  if (cell.kind === 'n') return { value: Number(cell.value), type: 'number' }
  if (cell.kind === 'b') return { value: /^(1|true)$/.test(cell.value.trim()), type: 'boolean' }
  if (cell.kind === 'e' || cell.kind === 's') return { value: cell.kind === 's' ? '#REF!' : cell.value, type: 'error' }
  return { value: cell.value, type: 'string' }
}

/** Lazy sparse projection for existing Engine/Worker reference resolution. */
export function resolveFormulaExternalSheet(book: WorkbookModel, qualifier: string): SpreadsheetSheet | undefined {
  const source = workbookLinkQualifier(qualifier), links = book.externalLinks
  if (!source?.sheetName || !links) return undefined
  const key = `${book.date1904 ? 1904 : 1900}:[${source.slot}]${source.sheetName.toLowerCase()}`
  let memo = sources.get(links)
  if (!memo) { memo = new Map(); sources.set(links, memo) }
  const existing = memo.get(key)
  if (existing !== undefined) return existing ?? undefined
  const link = links.links[source.slot - 1]
  const sheetId = link ? externalCatalog(link).sheets.get(source.sheetName.toLowerCase()) ?? -1 : -1
  const cache = readableExternalSheetCache(link, sheetId)
  if (!link || !cache) { memo.set(key, null); return undefined }
  const label = `[${source.slot}]${link.sheetNames[sheetId]}`
  const sheet = { ...createBlankSheet(label), id: `${linkedSheetPrefix}${source.slot}:${sheetId}`, rowCount: 1_048_576, columnCount: 16_384,
    cells: Object.create(null) as SpreadsheetSheet['cells'] }
  for (const cell of cache.cells) {
    const { value, type } = linkedScalar(cell, book.date1904), model = createCell(cell.row, cell.col, value)
    model.dataType = type
    sheet.cells[model.id] = model
  }
  memo.set(key, sheet)
  return sheet
}

/** Rebind Worker captures by stable catalog slot AND sheet identity. The
 * projected id alone could point at a different sheet after a cache refresh. */
export function resolveCapturedSheet(book: WorkbookModel, id: string, reference: import('./formula-types.ts').FormulaRangeReference): SpreadsheetSheet | undefined {
  const captions = [reference.sheetName, reference.start.sheetName, reference.end.sheetName]
    .filter((name): name is string => name !== undefined)
  if (!id.startsWith(linkedSheetPrefix)) {
    // A projected external range must never fall back to a local worksheet,
    // even when a stale callback still carries a valid local sheet id.
    if (captions.some(name => workbookLinkQualifier(name))) return undefined
    return book.sheets.find(sheet => sheet.id === id)
  }
  if (!hasFormulaExternalSheetId(book, id)) return undefined
  const caption = captions[0]
  if (!caption || captions.some(name => name.toLowerCase() !== caption.toLowerCase())) return undefined
  const sheet = resolveFormulaExternalSheet(book, caption)
  return sheet?.id === id ? sheet : undefined
}

type ExternalName = WorkbookExternalLink['definedNames'][number]
type ExternalTable = NonNullable<WorkbookExternalLink['tables']>[number]
const catalogs = new WeakMap<WorkbookExternalLink, {
  sheets: Map<string, number>; names: Map<string, ExternalName | null>; tables: Map<string, ExternalTable | null>
}>()
const externalKey = (sheet: number | undefined, name: string) => `${sheet ?? '*'}:${name.toLowerCase()}`
function externalCatalog(link: WorkbookExternalLink) {
  let catalog = catalogs.get(link)
  if (catalog) return catalog
  const names = new Map<string, ExternalName | null>()
  for (const item of link.definedNames) {
    const key = externalKey(item.sheetId, item.name)
    names.set(key, names.has(key) ? null : item)
  }
  const sheets = new Map<string, number>()
  link.sheetNames.forEach((name, index) => {
    const key = name.toLowerCase()
    sheets.set(key, sheets.has(key) ? -1 : index)
  })
  const tables = new Map<string, ExternalTable | null>()
  for (const table of link.tables ?? []) {
    const key = table.name.toLowerCase()
    tables.set(key, tables.has(key) ? null : table)
  }
  catalog = { sheets, names, tables }
  catalogs.set(link, catalog)
  return catalog
}

/** Excel's external cache has no table schema. Resolve only explicitly captured tables. */
export function resolveFormulaExternalTable(book: WorkbookModel, scope: string, node: FormulaStructuredReferenceNode): FormulaNode {
  const invalid: FormulaNode = { kind: 'error', code: '#REF!' }
  const source = workbookLinkQualifier(scope), link = source && book.externalLinks?.links[source.slot - 1]
  if (!source || !link || link.opaqueXml !== undefined || !node.tableName) return invalid
  const directory = externalCatalog(link), table = directory.tables.get(node.tableName.toLowerCase())
  if (!table || source.sheetName && directory.sheets.get(source.sheetName.toLowerCase()) !== table.sheetId
    || !readableExternalSheetCache(link, table.sheetId)) return invalid
  const caption = link.sheetNames[table.sheetId]
  if (!caption || directory.sheets.get(caption.toLowerCase()) !== table.sheetId) return invalid
  const sheetName = `[${source.slot}]${caption}`
  const { startRow, endRow, startCol } = table
  const range = resolveFormulaStructuredRange({ sheets: [{ id: sheetName }] }, {
    sheetId: sheetName, showHeaderRow: table.showHeaderRow, showTotalsRow: table.showTotalsRow,
    range: { startRow, endRow, startCol, endCol: startCol + table.columns.length - 1 },
    columns: table.columns.map(name => ({ name })),
  }, node.specifier)
  if (!range) return invalid
  const point = (row: number, column: number) => ({ kind: 'cell' as const, row, column, sheetName, absoluteRow: true, absoluteColumn: true })
  const start = point(range.startRow, range.startCol)
  const bound: FormulaNode = range.startRow === range.endRow && range.startCol === range.endCol
    ? { kind: 'reference', reference: start }
    : { kind: 'range', reference: { kind: 'range', sheetName, start, end: point(range.endRow, range.endCol) } }
  return Object.assign(bound, { externalDeclarationSlot: source.slot })
}

// Compare the immutable declaration catalog across a Worker round trip. This
// is a change detector only. The host still checks every referenced range.
const catalogVersions = new WeakMap<WorkbookExternalLink, string>()
export function externalLambdaCatalog(book: WorkbookModel, scope: string): string | undefined {
  const source = workbookLinkQualifier(scope), link = source && book.externalLinks?.links[source.slot - 1]
  if (!source || !link || link.opaqueXml !== undefined) return
  if (source.sheetName && (externalCatalog(link).sheets.get(source.sheetName.toLowerCase()) ?? -1) < 0) return
  let version = catalogVersions.get(link)
  if (version === undefined) {
    // Length-prefix the individual strings to avoid allocating a second copy
    // of the external book or sending external file paths to custom functions.
    let low = 0x84222325, high = 0xcbf29ce4
    const feed = (byte: number) => {
      low = (low ^ byte) >>> 0
      high = (Math.imul(high, 0x1b3) + Math.floor(low * 0x1b3 / 0x1_0000_0000) + Math.imul(low, 0x100)) >>> 0
      low = Math.imul(low, 0x1b3) >>> 0
    }
    const field = (text: string) => {
      for (let i = 0; i < 32; i += 8) feed((text.length >>> i) & 255)
      for (let i = 0; i < text.length; i++) { const unit = text.charCodeAt(i); feed(unit & 255); feed(unit >>> 8) }
    }
    field(link.relationshipId ?? '')
    field(workbookExternalLinkTarget(link) ?? '')
    field(String(link.sheetNames.length))
    for (const caption of link.sheetNames) field(caption)
    for (const entry of link.definedNames) {
      field(String(entry.sheetId ?? '*')); field(entry.name); field(entry.refersTo ?? '')
    }
    for (const table of link.tables ?? []) {
      field('table'); field(table.name)
      field([table.sheetId, table.startRow, table.startCol, table.endRow, table.showHeaderRow, table.showTotalsRow, table.columns.length].join(','))
      for (const name of table.columns) field(name)
    }
    version = high.toString(16).padStart(8, '0') + low.toString(16).padStart(8, '0')
    catalogVersions.set(link, version)
  }
  return (book.date1904 ? '1904-' : '1900-') + version
}

/** The native directory can include sheets without any cached cells. Resolve
 * captions without projecting those cells or falling back to the caller. */
export function cachedSheetDirectory(book: WorkbookModel, scope: string | undefined) {
  const source = workbookLinkQualifier(scope), link = source && book.externalLinks?.links[source.slot - 1]
  if (!source || !link?.sheetNames.length || link.opaqueXml !== undefined) return
  const { sheets } = externalCatalog(link)
  const indexOf = (caption: string) => sheets.get(caption.toLowerCase()) ?? -1
  const owner = source.sheetName ? indexOf(source.sheetName) : -1
  if (source.sheetName && owner < 0) return
  const prefix = `${linkedSheetPrefix}${source.slot}:`
  return {
    count: link.sheetNames.length, owner, indexOf,
    referenceIndex(sheet: SpreadsheetSheet) {
      const caption = workbookLinkQualifier(sheet.name)
      if (caption?.slot !== source.slot) return -1
      const index = indexOf(caption.sheetName)
      return index >= 0 && sheet.id === `${prefix}${index}` ? index : -1
    },
  }
}

// External caches have no live calculation host. Explicit references and
// closed pure operations are evaluated by the normal engine. Dynamic text
// references use the declaration slot. Arbitrary callbacks and clocks cannot
// be rebound to the calling document.
const cacheFunctions = new Set([
  'DATE', 'YEAR', 'MONTH', 'DAY', 'TIME', 'HOUR', 'MINUTE', 'SECOND', 'DAYS',
  'LET', 'LAMBDA', 'MAP', 'BYROW', 'BYCOL', 'REDUCE', 'SCAN', 'MAKEARRAY', 'SEQUENCE', 'ROW', 'COLUMN',
  'ADDRESS', 'SHEET', 'SHEETS', 'CHOOSE', 'SWITCH', 'IFS',
  'CUBE', 'AREAS', 'INDEX', 'OFFSET', 'INDIRECT', 'ROWS', 'COLUMNS', 'ISREF', 'ISNUMBER', 'ISTEXT', 'ISBLANK', 'ISERROR', 'ISNA',
  'IF', 'IFERROR', 'IFNA', 'AND', 'OR', 'NOT', 'SUM', 'PRODUCT', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'AVERAGE',
  'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'ABS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN',
  'MOD', 'INT', 'LEN', 'LEFT', 'RIGHT', 'MID', 'UPPER', 'LOWER', 'TRIM', 'MATCH', 'TRANSPOSE', 'FILTER', 'UNIQUE',
  'SORT', 'SORTBY', 'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS', 'HSTACK', 'VSTACK', 'EXPAND',
  'TOCOL', 'TOROW', 'WRAPCOLS', 'WRAPROWS', 'XMATCH', 'XLOOKUP', 'LOOKUP', 'HLOOKUP', 'VLOOKUP',
])

/** Compile cached external expressions against one immutable source slot. */
export function resolveFormulaExternalName(book: WorkbookModel, scope: string, name: string): FormulaNode {
  const source = workbookLinkQualifier(scope), link = source && book.externalLinks?.links[source.slot - 1]
  const invalid: FormulaNode = { kind: 'error', code: '#REF!' }, missing: FormulaNode = { kind: 'error', code: '#NAME?' }
  if (!source || !link || link.opaqueXml !== undefined) return invalid
  const { names, sheets } = externalCatalog(link)
  type Task = { node: FormulaNode; owner?: number; locals?: ReadonlySet<string>; assign(node: FormulaNode): void } | { exit: string } | { lambda: 1 | -1 }
  let result: FormulaNode = invalid, work = 0
  const tasks: Task[] = [{ node: { kind: 'name', name, sheetName: source.sheetName || undefined }, assign(value) { result = value } }]
  // Only a reference inside a delayed lambda body can re-enter a declaration.
  // LET bindings evaluated before creating the closure remain eager cycles.
  const active = new Map<string, number>()
  let lambdaDepth = 0
  while (tasks.length) {
    const task = tasks.pop()!
    if ('lambda' in task) { lambdaDepth += task.lambda; continue }
    if ('exit' in task) { active.delete(task.exit); continue }
    if (++work > 65_536) throw new RangeError('外部名称引用展开超出计算预算。')
    const { node, owner, locals, assign } = task
    if (node.kind === 'name') {
      if (!node.sheetName && locals?.has(node.name.toUpperCase())) { assign(node); continue }
      const sheet = node.sheetName === undefined ? owner : sheets.get(node.sheetName.toLowerCase())
      if (node.sheetName !== undefined && (sheet === undefined || sheet < 0 || workbookLinkQualifier(node.sheetName))) return invalid
      const key = externalKey(sheet, node.name)
      const definition = names.has(key) ? names.get(key) : names.get(externalKey(undefined, node.name))
      if (!definition?.refersTo) {
        if (definition === undefined && externalCatalog(link).tables.has(node.name.toLowerCase())) {
          const caption = node.sheetName ?? ''
          assign(resolveFormulaExternalTable(book, `[${source.slot}]${caption}`, { kind: 'structured', tableName: node.name, specifier: '[#Data]' }))
        } else assign(missing)
        continue
      }
      const target = definition.sheetId ?? sheet
      const identity = externalKey(target, definition.name)
      const depth = active.get(identity)
      if (depth !== undefined) {
        if (depth === lambdaDepth) return { kind: 'error', code: '#CIRCULAR!' }
        // Keep recursive declarations finite and serializable. The evaluator
        // expands this edge only if the selected branch actually calls it.
        const edge = { kind: 'name' as const, name: definition.name, externalLambda: true,
          sheetName: `[${source.slot}]${target === undefined ? '' : link.sheetNames[target]}` }
        assign(edge)
        continue
      }
      let parsed: FormulaNode
      try { parsed = parseFormulaBindingExpression(definition.refersTo) } catch { return invalid }
      active.set(identity, lambdaDepth)
      tasks.push({ exit: identity }, { node: parsed, owner: target, assign })
    } else if (node.kind === 'structured') {
      if (workbookLinkQualifier(node.sheetName)) return invalid
      assign(resolveFormulaExternalTable(book, `[${source.slot}]${node.sheetName ?? ''}`, node))
    } else if (node.kind === 'reference' || node.kind === 'range') {
      const qualifier = node.reference.sheetName
      const id = qualifier === undefined ? owner : sheets.get(qualifier.toLowerCase())
      if (id === undefined || !link.sheetNames[id] || workbookLinkQualifier(qualifier)) return invalid
      const sheetName = `[${source.slot}]${link.sheetNames[id]}`
      if (node.kind === 'reference') assign({ ...node, reference: { ...node.reference, sheetName } })
      else assign({ ...node, reference: { ...node.reference, sheetName,
        start: { ...node.reference.start, sheetName }, end: { ...node.reference.end, sheetName } } })
    } else if (node.kind === 'invocation') {
      if (node.arguments.length > 255) return invalid
      const next = { ...node, arguments: [...node.arguments] }; assign(next)
      for (let i = node.arguments.length - 1; i >= 0; i--) {
        tasks.push({ node: node.arguments[i]!, owner, locals, assign(value) { next.arguments[i] = value } })
      }
      tasks.push({ node: node.callee, owner, locals, assign(value) { next.callee = value } })
    } else if (node.kind === 'function') {
      if (node.arguments.length > 255 || node.name === 'CUBE' && !node.arguments.length) return invalid
      if (owner !== undefined && !link.sheetNames[owner]) return invalid
      if (locals?.has(node.name) || !cacheFunctions.has(node.name)) {
        // Resolve only declarations in the cached source. Never call a
        // registered function or local workbook name with the same spelling.
        tasks.push({ owner, locals, assign, node: { kind: 'invocation', arguments: node.arguments,
          callee: { kind: 'name', name: node.name } } })
        continue
      }
      if ((node.name === 'ROW' || node.name === 'COLUMN') && !node.arguments.length) return invalid
      const next = { ...node, externalCache: true, arguments: [...node.arguments],
        ...(locals?.size ? { externalLocals: true } : {}),
        ...(['INDIRECT', 'SHEET', 'SHEETS', 'LAMBDA'].includes(node.name) ? { externalScope: `[${source.slot}]${owner === undefined ? '' : link.sheetNames[owner]}` } : {}) }
      assign(next)
      const last = node.arguments.length - 1
      if (node.name === 'LET' || node.name === 'LAMBDA') {
        const sequential = node.name === 'LET'
        if (last < 0 || sequential && (last < 2 || last % 2 !== 0)) return invalid
        const scope = new Set(locals)
        for (let i = 0; i < last; i += sequential ? 2 : 1) {
          const parameter = node.arguments[i]!
          if (parameter.kind !== 'name' || parameter.sheetName) return missing
          if (sequential) tasks.push({ node: node.arguments[i + 1]!, owner, locals: new Set(scope),
            assign(value) { next.arguments[i + 1] = value } })
          scope.add(parameter.name.toUpperCase())
        }
        if (!sequential) tasks.push({ lambda: -1 })
        tasks.push({ node: node.arguments[last]!, owner, locals: scope, assign(value) { next.arguments[last] = value } })
        if (!sequential) tasks.push({ lambda: 1 })
        continue
      }
      for (let i = last; i >= 0; i--) {
        tasks.push({ node: node.arguments[i]!, owner, locals, assign(value) { next.arguments[i] = value } })
      }
    } else if (node.kind === 'binary') {
      const next = { ...node }; assign(next)
      tasks.push({ node: node.right, owner, locals, assign(value) { next.right = value } },
        { node: node.left, owner, locals, assign(value) { next.left = value } })
    } else if (node.kind === 'unary') {
      const next = { ...node, ...(node.operator === '@' ? { externalIntersection: true } : {}) }; assign(next)
      tasks.push({ node: node.operand, owner, locals, assign(value) { next.operand = value } })
    } else if (node.kind === 'array') {
      const next = { ...node, rows: node.rows.map(row => [...row]) }; assign(next)
      node.rows.forEach((row, r) => row.forEach((child, c) => tasks.push({ node: child, owner, locals, assign(value) { next.rows[r]![c] = value } })))
    } else if (node.kind === 'error' || node.kind === 'literal') assign(node)
    else assign(missing)
  }
  // Even a literal can be the expanded body of a cached declaration inside
  // a local LAMBDA. Mark a fresh root, never the parser's shared node.
  return Object.assign({}, result, { externalDeclarationSlot: source.slot })
}

/** Bind dynamically parsed references in exactly the cached declaration slot.
 * Never resolve an unknown caption or table in the calling workbook. */
export function bindCachedIndirect(book: WorkbookModel, scope: string, node: FormulaNode): FormulaNode {
  const source = workbookLinkQualifier(scope), link = source && book.externalLinks?.links[source.slot - 1]
  const invalid: FormulaNode = { kind: 'error', code: '#REF!' }
  if (!source || !link || link.opaqueXml !== undefined || (source.sheetName && !cachedSheetDirectory(book, scope))) return invalid
  if (node.kind === 'structured') return workbookLinkQualifier(node.sheetName) ? invalid
    : resolveFormulaExternalTable(book, `[${source.slot}]${node.sheetName ?? ''}`, node)
  if (node.kind !== 'reference' && node.kind !== 'range' && node.kind !== 'name') return invalid
  const caption = (node.kind === 'name' ? node.sheetName : node.reference.sheetName) ?? source.sheetName
  if (workbookLinkQualifier(caption)) return invalid
  const id = externalCatalog(link).sheets.get(caption.toLowerCase())
  if (caption && (id === undefined || id < 0)) return invalid
  const sheetName = `[${source.slot}]${caption}`
  if (node.kind === 'name') return resolveFormulaExternalName(book, sheetName, node.name)
  if (!caption) return invalid
  if (node.kind === 'reference') return { ...node, reference: { ...node.reference, sheetName } }
  for (const point of [node.reference.start, node.reference.end]) {
    if (point.sheetName && point.sheetName.toLowerCase() !== caption.toLowerCase()) return invalid
  }
  return { ...node, reference: { ...node.reference, sheetName,
    start: { ...node.reference.start, sheetName }, end: { ...node.reference.end, sheetName } } }
}
