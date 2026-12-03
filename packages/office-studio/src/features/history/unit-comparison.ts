import { documentFromInput, workbookFromInput, type WorkbookInput } from '../../api/model-utils'
import type { DocumentModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { canonicalSyncContent } from '../collaboration/sync-content-model'
import { cloneSyncValue, decodeSyncMutation, type SyncPath, type SyncRecord, type SyncValue } from '../collaboration/office-server-protocol'
import { diffSyncModels } from '../collaboration/sync-mutations'
import { readSyncValue } from '../collaboration/sync-structural-mutations'
import { compareOfficeHistoryText } from './office-history-text'
import { comparisonSequencePairs, increasingSequence } from './comparison-sequence'
import { documentStoredBlockHosts, documentBlockHostId } from '../document/model/document-block-host'
import type { IUnitComparisonAxisAlignment, IUnitComparisonInput, IUnitComparisonItem, IUnitComparisonLeafChange, IUnitComparisonLocation,
  IUnitComparisonParagraphAlignment, IUnitComparisonProductContext, IUnitComparisonQuery, IUnitComparisonResult, IUnitComparisonScope,
  IUnitComparisonScopeReference, IUnitComparisonSummary, UnitComparisonEntityType as EntityType,
  UnitComparisonValueType as ValueType } from './unit-comparison-types'
import { UnitComparisonDiagnosticCode, UnitComparisonEntityType, UnitComparisonReadiness } from './unit-comparison-types'

interface Entity { key: string; id: string; type: EntityType; path: string[]; parent?: string; scope?: IUnitComparisonScopeReference
  position?: number; label?: string; value: SyncRecord; location: IUnitComparisonLocation }
interface AxisRun { origin: string; first: number; length: number; position: number }
interface ProductIndex { entities: Map<string, Entity>; sheets: Map<string, SpreadsheetSheet>; paragraphs: Entity[] }
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const syncObject = (value: SyncValue | undefined): value is SyncRecord => !!value && typeof value === 'object' && !Array.isArray(value)
function omitFields(value: SyncRecord, fields: readonly string[]): SyncRecord {
  const result = { ...value }
  for (const field of fields) delete result[field]
  return result
}
/** Source positions and generated IDs describe reconstruction, not a paragraph
 * edit. Keep unknown authored properties inside the retained source records. */
function semanticMetadata(value: SyncValue): SyncValue {
  if (!syncObject(value)) return value
  const result = { ...value }
  const run = result.univerBodyRunSource
  if (syncObject(run)) {
    const source = omitFields(run, ['runId', 'start', 'end'])
    if (syncObject(source.textRun)) {
      source.textRun = omitFields(source.textRun, ['st', 'ed'])
      if (syncObject(source.textRun.officeStudio)) source.textRun.officeStudio = omitFields(source.textRun.officeStudio, ['runId'])
    }
    result.univerBodyRunSource = source
  }
  const paragraph = result.univerBodyParagraphSource
  if (syncObject(paragraph)) {
    const source = omitFields(paragraph, ['start', 'end', 'spans', 'baselineText'])
    if (syncObject(source.paragraph)) source.paragraph = omitFields(source.paragraph, ['startIndex', 'paragraphId'])
    result.univerBodyParagraphSource = source
  }
  return result
}
function stable(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) throw new TypeError(name + '身份无效。')
  return value
}
function snapshot(raw: unknown, type: 1 | 2, unitId: string): WorkbookModel | DocumentModel {
  if (!object(raw)) throw new TypeError('比较输入必须是已物化的快照。')
  if (raw.kind !== undefined && raw.kind !== (type === 2 ? 'workbook' : 'document')) throw new TypeError('比较快照与产品类型不一致。')
  const input = { ...raw, id: unitId }
  return type === 2 ? workbookFromInput(input as WorkbookInput) : documentFromInput(input)
}
function axisRuns(sheet: SpreadsheetSheet | undefined, axis: 'row' | 'column'): AxisRun[] {
  if (!sheet) return []
  const maximum = axis === 'row' ? 1048576 : 16384, state = sheet.metadata?.officeAxisIdentity
  const source = object(state) ? state[axis] : undefined
  if (source === undefined) return [{ origin: 'original', first: 0, length: maximum, position: 0 }]
  if (!Array.isArray(source) || source.length > 100000) throw new RangeError('工作表行列身份无效。')
  const result: AxisRun[] = []; let position = 0
  for (const raw of source) {
    if (!object(raw) || typeof raw.origin !== 'string' || !raw.origin || typeof raw.first !== 'number' || !Number.isSafeInteger(raw.first) || raw.first < 0
      || typeof raw.length !== 'number' || !Number.isSafeInteger(raw.length) || raw.length < 1 || raw.first + raw.length > maximum || position + raw.length > maximum) throw new RangeError('工作表行列身份区间无效。')
    result.push({ origin: raw.origin, first: raw.first, length: raw.length, position }); position += raw.length
  }
  if (position !== maximum) throw new RangeError('工作表行列身份没有覆盖网格。')
  const origins = new Map<string, AxisRun[]>()
  for (const run of result) { const group = origins.get(run.origin) ?? []; group.push(run); origins.set(run.origin, group) }
  for (const group of origins.values()) {
    group.sort((a, b) => a.first - b.first)
    if (group.some((run, at) => at > 0 && run.first < group[at - 1]!.first + group[at - 1]!.length)) throw new RangeError('工作表行列身份重复。')
  }
  return result
}
function coordinateIdentity(runs: AxisRun[], coordinate: number): string {
  let first = 0, last = runs.length
  while (first < last) { const middle = (first + last) >>> 1; if (runs[middle]!.position <= coordinate) first = middle + 1; else last = middle }
  const run = runs[first - 1]
  if (!run || coordinate < 0 || coordinate >= run.position + run.length) throw new RangeError('单元格身份位置超出网格。')
  return run.origin + ':' + (run.first + coordinate - run.position)
}
function axisAlignment(left: AxisRun[], right: AxisRun[]): IUnitComparisonAxisAlignment[] {
  const result: IUnitComparisonAxisAlignment[] = []
  const align = (source: AxisRun[], destination: AxisRun[], side: 'left' | 'right') => {
    const grouped = new Map<string, AxisRun[]>()
    for (const run of destination) { const values = grouped.get(run.origin) ?? []; values.push(run); grouped.set(run.origin, values) }
    for (const values of grouped.values()) values.sort((a, b) => a.first - b.first)
    for (const run of source) {
      let at = run.first
      const candidates = grouped.get(run.origin) ?? []
      let low = 0, high = candidates.length
      while (low < high) { const middle = (low + high) >>> 1; if (candidates[middle]!.first + candidates[middle]!.length <= run.first) low = middle + 1; else high = middle }
      for (let match = low; match < candidates.length; match++) {
        const other = candidates[match]!
        if (other.first >= run.first + run.length) break
        const start = Math.max(run.first, other.first), end = Math.min(run.first + run.length, other.first + other.length)
        if (start < at) throw new RangeError('工作表行列身份重复。')
        if (start > at) result.push(side === 'left' ? { leftStart: run.position + at - run.first, rightStart: null, count: start - at }
          : { leftStart: null, rightStart: run.position + at - run.first, count: start - at })
        if (side === 'left') result.push({ leftStart: run.position + start - run.first, rightStart: other.position + start - other.first, count: end - start })
        at = end
      }
      if (at < run.first + run.length) result.push(side === 'left' ? { leftStart: run.position + at - run.first, rightStart: null, count: run.first + run.length - at }
        : { leftStart: null, rightStart: run.position + at - run.first, count: run.first + run.length - at })
    }
  }
  align(left, right, 'left'); align(right, left, 'right')
  return result.sort((a, b) => (a.rightStart ?? a.leftStart ?? 0) - (b.rightStart ?? b.leftStart ?? 0))
}
const collectionTypes: Readonly<Record<string, EntityType>> = {
  charts: 'chart', shapes: 'shape', images: 'drawing', tables: 'table', pivotTables: 'pivot', pivotCaches: 'pivot', slicers: 'drawing',
  conditionalFormats: 'condition-format', dataValidationRules: 'data-validation', contentControls: 'custom-range', comments: 'custom-decoration',
  hyperlinks: 'doc-hyperlink', bookmarks: 'custom-range', latex: 'doc-latex', resources: 'unit', rows: 'row-column', cells: 'block-range',
}
function indexProduct(model: WorkbookModel | DocumentModel, publicDocument: boolean): ProductIndex {
  const result: ProductIndex = { entities: new Map(), sheets: new Map(), paragraphs: [] }
  const add = (type: EntityType, id: string, path: string[], value: SyncRecord, parent?: string, position?: number, scope?: IUnitComparisonScopeReference, label?: string,
    target?: IUnitComparisonLocation['target']): Entity => {
    const key = JSON.stringify([type, scope?.stableId ?? '', id]), location = { path, stableId: id, ...(parent ? { parentStableId: parent } : {}), position,
      target: target ?? { kind: 'entity' as const, entityType: type, stableId: id, comparisonStableId: key, ...(parent ? { parentStableId: parent } : {}) } }
    if (result.entities.has(key)) throw new RangeError('比较快照的语义实体身份重复。')
    const entity = { key, id, type, path, value, parent, position, scope, label, location }; result.entities.set(key, entity)
    if (type === 'paragraph') result.paragraphs.push(entity)
    return entity
  }
  const collect = (raw: SyncRecord, type: EntityType, id: string, path: string[], parent?: string, position?: number, scope?: IUnitComparisonScopeReference): void => {
    const value: SyncRecord = {}, label = typeof raw.name === 'string' ? raw.name : typeof raw.title === 'string' ? raw.title : undefined
    for (const [key, field] of Object.entries(raw)) {
      if (key === 'id' || key === 'modified' || key === 'activeSheetId' || key === 'revision' || key === 'rev') continue
      if (type === 'worksheet' && ['zoom', 'rowAutoHeights'].includes(key)) continue
      if (type === 'worksheet' && ['rowHeightSpans', 'columnWidthSpans', 'rowAutoHeightSpans', 'rowHiddenSpans', 'columnHiddenSpans'].includes(key)
        && Array.isArray(field) && field.length === 0) continue
      if (key === 'runs' && Array.isArray(field) && (type === 'paragraph' || type === 'doc-code')) {
        let text = '', offset = 0
        const spans: SyncValue[] = []
        for (const run of field) {
          if (!syncObject(run) || typeof run.text !== 'string') throw new TypeError('比较段落文本无效。')
          const { id: _id, text: runText, ...style } = run
          if (style.metadata !== undefined) style.metadata = semanticMetadata(style.metadata)
          text += runText
          if (Object.keys(style).length) spans.push({ start: offset, end: offset + runText.length, style })
          offset += runText.length
        }
        value.text = text; if (spans.length) value.textStyle = spans; continue
      }
      if ((key === 'blocks' || key === 'children') && Array.isArray(field)) {
        for (const [index, block] of field.entries()) {
          if (!syncObject(block)) throw new TypeError('比较块无效。')
          const blockType: EntityType = typeof block.type === 'string' && /section/i.test(block.type) ? 'section'
            : typeof block.type === 'string' && /table/i.test(block.type) ? 'table' : typeof block.type === 'string' && /column/i.test(block.type) ? 'column-group'
              : typeof block.type === 'string' && /quote/i.test(block.type) ? 'doc-quote' : typeof block.type === 'string' && /callout/i.test(block.type) ? 'doc-callout'
                : typeof block.type === 'string' && /code/i.test(block.type) ? 'doc-code' : Array.isArray(block.runs) ? 'paragraph' : 'custom-block'
          const nativeId = typeof block.id === 'string' ? block.id : String(index)
          const blockId = publicDocument && blockType === 'paragraph' ? path.join('/') + ':paragraph:' + index : nativeId
          collect(block, blockType, blockId, [...path, key, nativeId], id, index, scope)
        }
        continue
      }
      const resourceType = collectionTypes[key]
      if (resourceType && Array.isArray(field)) {
        for (const [index, child] of field.entries()) {
          if (!syncObject(child)) { value[key] = field; break }
          const childId = typeof child.id === 'string' ? child.id : typeof child.name === 'string' ? child.name : id + ':' + key + ':' + index
          const hostId = typeof child.sheetId === 'string' ? child.sheetId : syncObject(child.anchor) && typeof child.anchor.subUnitId === 'string' ? child.anchor.subUnitId : undefined
          const childScope = model.kind === 'workbook' && hostId ? { entityType: 'worksheet' as const, stableId: hostId } : scope
          collect(child, model.kind === 'document' && resourceType === 'chart' ? 'doc-chart' : resourceType, childId, [...path, key, childId], hostId ?? id, index, childScope)
        }
        continue
      }
      if (syncObject(field) && (key === 'table' || key === 'metadata' && syncObject(field.table))) {
        const detached = { ...field }
        if (key === 'table') collect(detached, 'doc-table-resource', id + ':table', [...path, key], id, undefined, scope)
        else {
          const table = detached.table; delete detached.table
          if (syncObject(table)) collect(table, 'doc-table-resource', id + ':table', [...path, key, 'table'], id, undefined, scope)
          value[key] = detached
        }
        continue
      }
      value[key] = key === 'metadata' ? semanticMetadata(field) : field
    }
    add(type, id, path, value, parent, position, scope, label)
  }
  const content = canonicalSyncContent(model.kind === 'workbook' ? { ...model, sheets: [] } : model)
  if (model.kind === 'workbook') {
    const { sheets: _sheets, ...root } = content
    collect(root, 'workbook', model.id!, [])
    for (const [position, sheet] of model.sheets.entries()) {
      result.sheets.set(sheet.id, sheet)
      const rowRuns = axisRuns(sheet, 'row'), columnRuns = axisRuns(sheet, 'column'), raw = canonicalSyncContent(sheet as unknown as SyncRecord)
      const { cells: _cells, ...properties } = raw, scope = { entityType: 'worksheet' as const, stableId: sheet.id }
      if (syncObject(properties.metadata)) { properties.metadata = { ...properties.metadata }; delete properties.metadata.officeAxisIdentity }
      collect(properties, 'worksheet', sheet.id, ['sheets', sheet.id], model.id, position, scope)
      const cellKeys = new Set<string>()
      for (const [address, cell] of Object.entries(sheet.cells)) {
        const id = JSON.stringify([sheet.id, coordinateIdentity(rowRuns, cell.row), coordinateIdentity(columnRuns, cell.col)])
        if (cellKeys.has(id)) throw new RangeError('比较单元格身份重复。'); cellKeys.add(id)
        const value = cloneSyncValue(cell) as SyncRecord
        for (const key of ['id', 'row', 'col', 'display', 'styleMaterialized']) delete value[key]
        add('cell', id, ['sheets', sheet.id, 'cells', address], value, sheet.id, cell.row * 16384 + cell.col, scope, address,
          { kind: 'sheet-range', entityType: 'cell', stableId: id, comparisonStableId: JSON.stringify(['cell', sheet.id, id]), parentStableId: sheet.id,
            range: { startRow: cell.row, endRow: cell.row, startColumn: cell.col, endColumn: cell.col } })
      }
      for (const axis of ['row', 'column'] as const) {
        const runs = axis === 'row' ? rowRuns : columnRuns
        add('row-column', sheet.id + ':' + axis, ['sheets', sheet.id, axis + 'Identity'], { runs: runs.map(({ position: _position, ...run }) => run) }, sheet.id, undefined, scope,
          axis, { kind: 'sheet-axis', entityType: 'row-column', stableId: sheet.id + ':' + axis, comparisonStableId: sheet.id + ':' + axis, parentStableId: sheet.id,
            axis, start: 0, end: axis === 'row' ? (sheet.rowCount ?? 1_048_576) - 1 : (sheet.columnCount ?? 16_384) - 1 })
      }
    }
  } else {
    const { sectionHeaderFooters: _stories, footnotes: _footnotes, endnotes: _endnotes, ...root } = content
    collect(root, 'unit', model.id!, [])
    for (const entry of documentStoredBlockHosts(model)) {
      const id = documentBlockHostId(entry.host), type: EntityType = entry.host.kind === 'story' ? /footer/i.test(entry.host.story) ? 'footer' : 'header' : 'custom-block'
      collect({ blocks: cloneSyncValue(entry.blocks) }, type, id, ['segments', id], model.id)
    }
    for (const kind of ['footnotes', 'endnotes'] as const) for (const [id, note] of Object.entries(model[kind] ?? {})) {
      const value = cloneSyncValue(note) as SyncRecord; if (syncObject(value.content)) { value.content = { ...value.content }; delete value.content.blocks }
      collect(value, 'custom-block', kind + ':' + id + ':resource', [kind, id], model.id)
    }
  }
  return result
}
function valueType(path: readonly string[], before: unknown, after: unknown): ValueType {
  const name = path.join('.').toLowerCase(), value = after === undefined ? before : after
  if (/formula/.test(name)) return 'formula'
  if (/color|fill/.test(name)) return 'color'
  if (/style|font|border|format/.test(name)) return 'style'
  if (/geometry|size|width|height|rotate/.test(name)) return 'geometry'
  if (/position|anchor|offset/.test(name)) return 'position'
  if (/reference|hyperlink|source/.test(name)) return 'reference'
  return value === null ? 'null' : Array.isArray(value) ? 'array' : typeof value === 'string' ? 'text'
    : typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : value && typeof value === 'object' ? 'object' : 'unknown'
}
function textSegments(before: string, after: string) {
  const difference = compareOfficeHistoryText(before, after)
  return { left: difference.before, right: difference.after }
}
function leafChanges(left: Entity | undefined, right: Entity | undefined): IUnitComparisonLeafChange[] {
  const before = { ...(left?.value ?? {}) }, after = { ...(right?.value ?? {}) }
  if (left?.type === 'cell' && right?.type === 'cell' && typeof before.formula === 'string' && typeof after.formula === 'string') {
    for (const key of ['value', 'cachedDataType', 'dataType']) { delete before[key]; delete after[key] }
  }
  const mutations = diffSyncModels({ id: 'entity', kind: 'comparison', value: before }, { id: 'entity', kind: 'comparison', value: after })
  return mutations.map(mutation => {
    const wrappedPath: SyncPath = mutation.kind === 'insert' && syncObject(mutation.value) && typeof mutation.value.id === 'string'
      ? [...mutation.path, { kind: 'id', value: mutation.value.id }] : mutation.kind === 'move' ? [...mutation.path, { kind: 'id', value: mutation.id }] : mutation.path
    const path = wrappedPath.slice(1)
    const old = readSyncValue(before, mutation.kind === 'move' && mutation.fromPath ? [...mutation.fromPath.slice(1), { kind: 'id', value: mutation.id }] : path), next = readSyncValue(after, path)
    const publicPath = path.map(segment => String(segment.value)), type = valueType(publicPath, old, next)
    return { path: publicPath, kind: old === undefined ? 'insert' as const : next === undefined ? 'delete' as const : 'update' as const,
      valueType: type, ...(old === undefined ? {} : { before: old }), ...(next === undefined ? {} : { after: next }),
      ...(typeof old === 'string' && typeof next === 'string' ? { segments: textSegments(old, next) } : {}) }
  })
}
function summary(items: readonly IUnitComparisonItem[]): IUnitComparisonSummary {
  const byEntityType: Partial<Record<EntityType, number>> = {}, result = { total: items.length, insert: 0, delete: 0, update: 0, moved: 0, byEntityType }
  for (const item of items) { result[item.kind]++; if (item.moved) result.moved++; byEntityType[item.entityType] = (byEntityType[item.entityType] ?? 0) + 1 }
  return result
}
function pageValue(value: number | undefined, fallback: number, capped = false): number {
  const result = value ?? fallback
  if (!Number.isSafeInteger(result) || result < 0) throw new RangeError('比较分页参数无效。')
  return capped ? Math.min(1000, result) : result
}

function alignPublicParagraphs(left: ProductIndex, right: ProductIndex): void {
  const groups = (index: ProductIndex) => {
    const result = new Map<string, Entity[]>()
    for (const entity of index.paragraphs) { const id = JSON.stringify(entity.path.slice(0,-2)), list = result.get(id) ?? []; list.push(entity); result.set(id,list) }
    return result
  }
  const a = groups(left), b = groups(right)
  for (const [group, previous] of a) {
    const next = b.get(group) ?? [], pairs = comparisonSequencePairs(previous.map(entity => String(entity.value.text ?? '')), next.map(entity => String(entity.value.text ?? '')))
    const paired: Array<[number,number]> = [], boundaries: Array<[number,number]> = [[-1,-1],...pairs,[previous.length,next.length]]
    for (let index = 1; index < boundaries.length; index++) {
      const start = boundaries[index - 1]!, end = boundaries[index]!, count = Math.min(end[0] - start[0] - 1,end[1] - start[1] - 1)
      for (let offset = 1; offset <= count; offset++) paired.push([start[0] + offset,start[1] + offset])
      if (end[0] < previous.length) paired.push(end)
    }
    const assignments = new Map(paired.map(([old,current]) => [next[current]!,previous[old]!]))
    // Remove keys together before reassigning, so insertions cannot collide
    // with later positional IDs that have just been paired to earlier ones.
    for (const entity of next) right.entities.delete(entity.key)
    for (const entity of next) {
      const old = assignments.get(entity)
      entity.id = old?.id ?? 'right:' + entity.id
      entity.key = JSON.stringify([entity.type,entity.scope?.stableId ?? '',entity.id])
      if (entity.location.target) entity.location = { ...entity.location, target: { ...entity.location.target, comparisonStableId: entity.key } }
      right.entities.set(entity.key,entity)
    }
  }
}
function reorderedEntities(left: ProductIndex, right: ProductIndex, explicitMoves: ReadonlySet<string>): Set<string> {
  const groups = new Map<string, Entity[]>(), moved = new Set<string>()
  for (const entity of left.entities.values()) {
    const next = right.entities.get(entity.key)
    if (!next) continue
    if (entity.parent !== next.parent) { moved.add(entity.key); continue }
    if (entity.position === undefined || next.position === undefined) continue
    const group = JSON.stringify([entity.type,entity.parent,entity.type === 'worksheet' ? undefined : entity.scope]), values = groups.get(group) ?? []
    values.push(entity); groups.set(group,values)
  }
  for (const entities of groups.values()) {
    entities.sort((a,b) => a.position! - b.position!)
    const positions = entities.map(entity => right.entities.get(entity.key)!.position!), suffixMinimum = new Float64Array(positions.length)
    let minimum = Infinity
    for (let at = positions.length - 1; at >= 0; at--) { suffixMinimum[at] = minimum; minimum = Math.min(minimum, positions[at]!) }
    let maximum = -Infinity
    for (let at = 0; at < entities.length; at++) {
      const entity = entities[at]!, position = positions[at]!
      if (explicitMoves.has(entity.id) && (position < maximum || position > suffixMinimum[at]!)) moved.add(entity.key)
      maximum = Math.max(maximum, position)
    }
    const remaining = entities.filter(entity => !moved.has(entity.key)), retained = new Set(increasingSequence(remaining.map(entity => right.entities.get(entity.key)!.position!)))
    for (let at = 0; at < remaining.length; at++) if (!retained.has(at)) moved.add(remaining[at]!.key)
  }
  return moved
}
function comparisonHistory(model: WorkbookModel | DocumentModel, changesets: readonly unknown[] | undefined, unsupported: Set<string>, moves: Set<string>): void {
  if (changesets === undefined) return
  if (!Array.isArray(changesets) || changesets.length > 100_000) throw new RangeError('比较历史超过预算或结构无效。')
  const restoreAxisSheets = new Set(model.kind === 'workbook' ? model.sheets.filter(sheet => !sheet.metadata?.officeAxisIdentity).map(sheet => sheet.id) : [])
  let count = 0
  for (const changeset of changesets) {
    if (!object(changeset) || !Array.isArray(changeset.mutations)) { unsupported.add(object(changeset) && typeof changeset.id === 'string' ? changeset.id : 'unknown-changeset'); continue }
    for (const raw of changeset.mutations) {
      if (++count > 1_000_000) throw new RangeError('比较历史 mutation 超过预算。')
      try {
        const mutation = decodeSyncMutation(raw)
        if (mutation.kind === 'move') moves.add(mutation.id)
        if (model.kind === 'workbook' && mutation.kind === 'set' && mutation.path.length === 4
          && mutation.path[0]?.kind === 'key' && mutation.path[0].value === 'sheets'
          && mutation.path[1]?.kind === 'id' && mutation.path[2]?.kind === 'key' && mutation.path[2].value === 'metadata'
          && mutation.path[3]?.kind === 'key' && mutation.path[3].value === 'officeAxisIdentity') {
          const sheet = model.sheets.find(sheet => sheet.id === mutation.path[1]!.value)
          if (sheet && restoreAxisSheets.has(sheet.id)) {
            const candidate = { ...sheet, metadata: { ...sheet.metadata, officeAxisIdentity: cloneSyncValue(mutation.value) } }
            axisRuns(candidate, 'row'); axisRuns(candidate, 'column'); sheet.metadata = candidate.metadata
          }
        }
      } catch { unsupported.add(object(raw) && typeof raw.id === 'string' ? stable(raw.id,'mutation') : 'unknown-mutation') }
    }
  }
}

/** Prepared values are detached once. Repeated queries only filter/project
 * these rows; they never repeat normalization, semantic diff or alignment. */
export function prepareOfficeUnitComparison(input: Omit<IUnitComparisonInput, 'query'>): { query(query?: IUnitComparisonQuery): IUnitComparisonResult } {
  stable(input.comparisonId, '比较'); stable(input.unitId, '文档')
  if (![1, 2].includes(input.type) || !['snapshot', 'history'].includes(input.fidelity)) throw new TypeError('比较产品或保真类型无效。')
  if (input.commonBaseRevision !== undefined && (!Number.isSafeInteger(input.commonBaseRevision) || input.commonBaseRevision < 0)) throw new RangeError('共同版本无效。')
  if (input.stale !== undefined && typeof input.stale !== 'boolean') throw new TypeError('比较过期状态无效。')
  const left = snapshot(input.leftData, input.type, input.unitId), right = snapshot(input.rightData, input.type, input.unitId)
  const unsupported = new Set<string>(), explicitMoves = new Set<string>()
  if (input.fidelity === 'history') { comparisonHistory(left,input.leftChangesets,unsupported,explicitMoves); comparisonHistory(right,input.rightChangesets,unsupported,explicitMoves) }
  const plainPublicDocument = input.type === 1 && object(input.leftData) && object(input.rightData) && !input.leftData.blocks && !input.rightData.blocks
    && !input.leftData.officeStudio && !input.rightData.officeStudio
  const a = indexProduct(left, plainPublicDocument), b = indexProduct(right, plainPublicDocument)
  if (plainPublicDocument) alignPublicParagraphs(a,b)
  const keys = [...new Set([...a.entities.keys(), ...b.entities.keys()])], movedKeys = reorderedEntities(a,b,explicitMoves)
  const items: IUnitComparisonItem[] = [], paragraphs: IUnitComparisonParagraphAlignment[] = []
  for (const key of keys) {
    const old = a.entities.get(key), next = b.entities.get(key), entity = next ?? old!
    const moved = !!old && !!next && movedKeys.has(key)
    if (entity.type === 'paragraph') paragraphs.push({ stableId: entity.id, segmentPath: entity.path.slice(0, -2), leftPosition: old?.position ?? null, rightPosition: next?.position ?? null,
      leftNativeStableId: plainPublicDocument ? null : old?.location.stableId ?? null, rightNativeStableId: plainPublicDocument ? null : next?.location.stableId ?? null, presence: old && next ? 'paired' : old ? 'left' : 'right' })
    const changes = leafChanges(old, next)
    if (!changes.length && !moved && old && next) continue
    items.push({ id: input.comparisonId + ':' + key, stableId: entity.id, parentStableId: entity.parent, scope: entity.scope,
      kind: !old ? 'insert' : !next ? 'delete' : 'update', entityType: entity.type, path: entity.path, displayName: entity.label, moved, changes,
      locations: { left: old?.location ?? null, right: next?.location ?? null }, values: { left: old?.value, right: next?.value } })
  }
  const scopes: IUnitComparisonScope[] = []
  for (const sheetId of new Set([...a.sheets.keys(), ...b.sheets.keys()])) {
    const old = a.entities.get(JSON.stringify(['worksheet', sheetId, sheetId])), next = b.entities.get(JSON.stringify(['worksheet', sheetId, sheetId]))
    scopes.push({ entityType: 'worksheet', stableId: sheetId, displayName: b.sheets.get(sheetId)?.name ?? a.sheets.get(sheetId)!.name,
      kind: !old ? 'insert' : !next ? 'delete' : 'update', changeCount: items.filter(item => item.scope?.stableId === sheetId).length,
      moved: !!old && !!next && movedKeys.has(old.key), locations: { left: old?.location ?? null, right: next?.location ?? null } })
  }
  const ambiguous = input.type === 2 && [...a.sheets].some(([id, old]) => {
    const next = b.sheets.get(id)
    return next && !old.metadata?.officeAxisIdentity && !next.metadata?.officeAxisIdentity && (old.rowCount !== next.rowCount || old.columnCount !== next.columnCount)
  })
  const codes = ambiguous || input.type === 2 && unsupported.size ? [input.fidelity === 'history' ? UnitComparisonDiagnosticCode.SHEET_STRUCTURAL_HISTORY_FALLBACK : UnitComparisonDiagnosticCode.SHEET_SNAPSHOT_AXIS_IDENTITY_AMBIGUOUS] : []
  const productContext: IUnitComparisonProductContext = input.type === 2 ? { type: 2, sheets: scopes.map(scope => ({ sheetId: scope.stableId, name: scope.displayName,
    changeCount: scope.changeCount, rows: axisAlignment(axisRuns(a.sheets.get(scope.stableId), 'row'), axisRuns(b.sheets.get(scope.stableId), 'row')),
    columns: axisAlignment(axisRuns(a.sheets.get(scope.stableId), 'column'), axisRuns(b.sheets.get(scope.stableId), 'column')) })) } : { type: 1, paragraphAlignment: paragraphs }
  const metadata = { comparisonId: input.comparisonId, unitId: input.unitId, unitName: input.unitName, type: input.type, fidelity: input.fidelity,
    commonBaseRevision: input.commonBaseRevision, stale: input.stale ?? false }, totals = summary(items)
  const supported = [...new Set([...a.entities.values(),...b.entities.values()].map(entity => entity.type))].sort()
  const searchable = new Map(items.map(item => [item.id,JSON.stringify([item.stableId,item.displayName,item.path,item.changes]).toLowerCase()]))
  return { query(query: IUnitComparisonQuery = {}): IUnitComparisonResult {
    const offset = pageValue(query.offset, 0), limit = pageValue(query.limit, 100, true), contextOffset = pageValue(query.contextOffset, 0), contextLimit = pageValue(query.contextLimit, 1000, true)
    const detail = query.detail ?? 'changes'
    if (!['summary', 'changes', 'full'].includes(detail) || query.search !== undefined && (typeof query.search !== 'string' || query.search.length > 4096)
      || query.kinds !== undefined && (!Array.isArray(query.kinds) || query.kinds.some(kind => !['insert','delete','update'].includes(kind)))
      || query.entityTypes !== undefined && (!Array.isArray(query.entityTypes) || query.entityTypes.some(type => !Object.values(UnitComparisonEntityType).includes(type)))
      || query.parentStableId !== undefined && (typeof query.parentStableId !== 'string' || !query.parentStableId)
      || query.scope !== undefined && (!query.scope || !Object.values(UnitComparisonEntityType).includes(query.scope.entityType) || typeof query.scope.stableId !== 'string' || !query.scope.stableId)) throw new TypeError('比较查询无效。')
    const search = query.search?.trim().toLowerCase() ?? ''
    const matched = items.filter(item => (!query.kinds || query.kinds.includes(item.kind)) && (!query.entityTypes || query.entityTypes.includes(item.entityType))
      && (!query.parentStableId || item.parentStableId === query.parentStableId)
      && (!query.scope || item.scope?.entityType === query.scope.entityType && item.scope?.stableId === query.scope.stableId)
      && (!search || searchable.get(item.id)!.includes(search)))
    const projected = matched.slice(offset, offset + limit).map(item => {
      const { values, ...base } = item
      return { ...base, changes: detail === 'summary' ? [] : item.changes, ...(detail === 'full' ? { values } : {}) }
    })
    const context = productContext.type === 1 ? { ...productContext, paragraphAlignment: productContext.paragraphAlignment.slice(contextOffset, contextOffset + contextLimit),
      paragraphAlignmentPage: { offset: contextOffset, limit: contextLimit, matched: productContext.paragraphAlignment.length, hasMore: contextOffset + contextLimit < productContext.paragraphAlignment.length } }
      : { ...productContext, sheets: productContext.sheets.filter(sheet => !query.scope || sheet.sheetId === query.scope.stableId) }
    return cloneModel({ schemaVersion: 1, comparisonId: metadata.comparisonId, unit: { unitId: metadata.unitId, type: metadata.type, name: metadata.unitName },
      fidelity: metadata.fidelity, commonBaseRevision: metadata.commonBaseRevision, stale: metadata.stale, detail, summary: totals,
      coverage: { supportedEntityTypes: supported }, scopes, page: { offset, limit, matched: matched.length, hasMore: offset + limit < matched.length }, items: projected,
      diagnostics: { readiness: codes.length || unsupported.size ? UnitComparisonReadiness.DEGRADED : UnitComparisonReadiness.READY, unsupportedMutationIds: [...unsupported].sort(), codes }, productContext: context })
  } }
}
