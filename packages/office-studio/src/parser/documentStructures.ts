import { DocBlockType, DocHostKind, documentNotesByKind } from '../domain/document-kinds'
import type { DocumentBlock, DocumentContentControl, DocumentModel, DocumentColumnGroup, DocumentCalloutConfig, DocumentCodeConfig } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { documentStoredBlockHosts } from '../features/document/model/document-block-host'
import { findDocumentBlock, runText, tableForBlock, textTargets, runsForTarget } from '../features/document/model/document-model'
import { documentBlockChildContainers, validateDocumentStructuredBlock } from '../features/document/model/document-structural-blocks'
import { reconcileDocumentBlockContentControlRanges } from '../features/document/model/content-control-block-range'
import { projectDocumentStoryBlocks } from '../features/document/model/document-story-blocks'
import { documentNoteDecorationContent, setDocumentNoteDecorationContent } from '../features/document/model/document-note-decoration-host'
import { array, record } from './validation'
import { captureDocumentStructureLocks } from './documentStructureLocks'
import { captureDocumentCodeTabSource } from '../features/document/code-blocks/document-code-tabs'
import { documentBookmarkMetadata } from '../features/document/model/document-bookmark-anchors'

type Kind = 'columns' | 'quote' | 'callout' | 'code'
const kinds: readonly string[] = ['columns', 'quote', 'callout', 'code']
const TAG = 'office-structure:v1:'
export interface DocumentStructureHydration {
  version: 1
  restored: Array<{ blockId: string; kind: Kind }>
  retained: Array<{ blockId: string; reason: string }>
}

function authorValue(raw: unknown, kind: Kind): Omit<DocumentBlock, 'runs' | 'children'> {
  const source = record(raw)
  if (source.type !== kind || typeof source.id !== 'string' || !source.id.trim() || typeof source.level !== 'number' || !Number.isFinite(source.level)
    || source.level < 0 || source.level > 8 || source.runs !== undefined || source.children !== undefined
    || source.style !== undefined && (!source.style || typeof source.style !== 'object' || Array.isArray(source.style))
    || source.metadata !== undefined && (!source.metadata || typeof source.metadata !== 'object' || Array.isArray(source.metadata))) throw new TypeError('DOCX 结构容器属性协议无效。')
  const style = record(source.style)
  for (const [key, value] of Object.entries(style)) {
    if (['align', 'spacingRule'].includes(key)) {
      if (typeof value !== 'string' || !(key === 'align' ? ['left', 'center', 'right', 'justify'] : ['auto', 'atLeast', 'exact']).includes(value)) throw new TypeError('DOCX 结构容器段落枚举无效。')
    } else if (['wordWrap', 'snapToGrid', 'keepLines', 'keepNext', 'widowControl', 'pageBreakBefore'].includes(key)) {
      if (typeof value !== 'boolean') throw new TypeError('DOCX 结构容器段落开关无效。')
    } else if (typeof value !== 'number' || !Number.isFinite(value) || Math.abs(value) > 1e6) throw new TypeError('DOCX 结构容器段落尺寸无效。')
  }
  // The boundary validates primitives above; the reconstructed live child tree
  // is checked with the existing complete structure validator before publish.
  return cloneModel(source) as Omit<DocumentBlock, 'runs' | 'children'>
}

function authorSnapshot(block: DocumentBlock): Record<string, unknown> {
  const { children: _children, runs: _runs, columns, metadata, ...source } = block
  const { officeStructureNative: _native, officeStructureBoundary: _boundary, ...properties } = metadata
  return cloneModel({ ...source, metadata: properties, ...(columns ? { columns: { ...columns,
    columns: columns.columns.map(({ blocks: _blocks, ...column }) => column) } } : {}) })
}

function nativeSkeleton(table: NonNullable<ReturnType<typeof tableForBlock>>): Record<string, unknown> {
  const { rows, ...properties } = table
  return { ...cloneModel(properties), rows: rows.map(({ cells, ...row }) => ({ ...cloneModel(row), cells: cells.map(({ blocks: _blocks, ...cell }) => {
    const properties = cloneModel(cell)
    // A layout table can only be hydrated when it has no vertical merging.
    // Never retain authored child content in this property-only provenance.
    delete properties.style.nativeContinuationContent
    return properties
  }) })) }
}

function cleanBoundary(control: DocumentContentControl): Record<string, unknown> {
  const boundary = cloneModel(control)
  if (boundary.metadata) delete boundary.metadata.officeStructure
  const { blockId: _blockId, blockRange: _blockRange, startOffset: _start, endOffset: _end, value: _value, parentId: _parent, ...properties } = boundary
  return properties
}

function protectedDecoration(model: DocumentModel, ids: ReadonlySet<string>, owner: string): boolean {
  return (model.contentControls ?? []).some(control => control.id !== owner && (!control.blockRange && !control.tableRowRange && ids.has(control.blockId)
    || control.blockRange?.blockIds.some(id => ids.has(id))))
    || Object.values(model.comments ?? {}).some(comment => comment.anchor.some(anchor => ids.has(anchor.blockId)))
    || documentBookmarkMetadata(model.metadata).some(bookmark => ids.has(bookmark.start.blockId) || ids.has(bookmark.end.blockId))
}

function decorationText(blocks: readonly DocumentBlock[]): string | undefined {
  if (blocks.some(block => block.type !== DocBlockType.Paragraph || block.metadata.documentTextFields !== undefined || block.metadata.latexFormulaBlock
    || array(record(record(block.metadata.source).details).bookmarks).length
    || block.runs.some(run => run.metadata?.note || run.metadata?.noteReference || run.metadata?.noteBodyMarker || run.metadata?.latexFormula
      || run.metadata?.image || run.metadata?.link || record(run.metadata?.source).link))) return undefined
  return blocks.map(block => runText(block.runs)).join('\n')
}

function updateNativeAppearance(block: DocumentBlock, table: NonNullable<ReturnType<typeof tableForBlock>>, previous: Record<string, unknown>): void {
  const cells = table.rows.flatMap(row => row.cells), style = table.style ?? {}, baselineCells = array(previous.cells).map(record), baselineStyle = record(previous.style)
  const same = (left: unknown, right: unknown) => JSON.stringify(left) === JSON.stringify(right)
  if (block.type === DocBlockType.Columns && block.columns) {
    const config = block.columns, oldWidths = array(previous.columnWidths), stacked = previous.mode === 'stacked'
    if (cells.some((cell, index) => !same(cell.style.margin, baselineCells[index]?.margin))) {
      const first = cells[0]!.style.margin, last = cells.at(-1)!.style.margin
      if (first && last) {
        config.horizontalPadding = Math.max(0, (first.left + last.right) / 2)
        const gaps = cells.slice(0, -1).map((cell, index) => stacked ? (cell.style.margin?.bottom ?? 0) + (cells[index + 1]!.style.margin?.top ?? 0)
          : (cell.style.margin?.right ?? 0) + (cells[index + 1]!.style.margin?.left ?? 0) - 2 * config.horizontalPadding!)
        config.gap = Math.max(0, gaps.reduce((sum, gap) => sum + gap, 0) / gaps.length)
      }
    }
    const row = table.rows[0]!, beforeRows = array(previous.rows).map(record), beforeRow = beforeRows[0] ?? record(previous.row)
    if (row.heightRule === 'atLeast' && row.height !== undefined && row.height !== beforeRow.height) config.minHeight = Math.max(0, row.height - (stacked ? cells[0]!.style.margin?.bottom ?? 0 : 0))
    if (!stacked && !same(table.columnWidths, oldWidths) && table.columnWidths?.length === cells.length) {
      const widths = table.columnWidths.map((width, index) => Math.max(0, width - config.gap / 2 * (Number(index > 0) + Number(index + 1 < cells.length))))
      const oldTotal = config.columns.reduce((sum, column) => sum + column.widthRatio, 0), total = widths.reduce((sum, width) => sum + width, 0)
      if (total > 0 && widths.every(width => width > 0)) config.columns.forEach((column, index) => { column.widthRatio = widths[index]! / total * oldTotal })
    }
  } else if (block.type === DocBlockType.Callout && block.callout) {
    const config = block.callout
    if (!same(style.fill, baselineStyle.fill) && style.fill) config.backgroundColor = style.fill
    const border = style.borders?.left, before = record(record(baselineStyle.borders).left)
    if (border && !same({ width: border.width, color: border.color, style: border.style }, { width: before.width, color: before.color, style: before.style })) {
      config.borderWidth = border.width; config.borderColor = border.color; config.borderOpacity = 1
      config.borderStyle = border.style === 'dot' ? 'dotted' : border.style === 'dash' ? 'dashed' : 'solid'
    }
    if (cells.some((cell, index) => !same(cell.style.margin, baselineCells[index]?.margin))) {
      const first = cells[0]!.style.margin, last = cells.at(-1)!.style.margin
      if (first && last) { config.paddingTop = first.top; config.paddingLeft = first.left; config.paddingBottom = last.bottom; config.paddingRight = last.right }
    }
  } else if (block.type === DocBlockType.Quote) {
    const border = style.borders?.left
    if (border && !same(border.color, record(record(baselineStyle.borders).left).color)) block.metadata.quoteStyle = { ...record(block.metadata.quoteStyle), lineColor: border.color }
  }
}

/** Restore only a source descriptor whose native SDT properties still match.
 * Word text/table edits are read from the live model; this never restores a
 * body or runs array from JSON. Changed unsupported native geometry stays an
 * ordinary editable table and retains its source SDT instead of losing content. */
export function normalizeDocumentStructures(model: DocumentModel): DocumentStructureHydration | undefined {
  const controls = model.contentControls ?? [], candidates = new Map<string, DocumentContentControl>()
  const result: DocumentStructureHydration = { version: 1, restored: [], retained: [] }
  for (const control of controls) {
    if (!control.tag?.startsWith(TAG)) continue
    const source = record(control.metadata?.officeStructure), kind = control.tag.slice(TAG.length)
    if (!kinds.includes(kind)) continue
    const ids = control.blockRange?.blockIds
    if (source.version !== 1 || source.kind !== kind || !ids || ids.length !== 1) {
      result.retained.push({ blockId: control.blockId, reason: '容器属性来源缺失、已被 Word 改变或不再包裹一个完整布局表格；保留当前原生表格与内容控件。' }); continue
    }
    if (candidates.has(ids[0]!)) throw new RangeError('DOCX 多个容器属性来源同时拥有同一布局表格。')
    candidates.set(ids[0]!, control)
  }
  if (!candidates.size && !result.retained.length) return undefined
  const removed = new Set<string>()
  const visit = (blocks: DocumentBlock[], depth: number, lockOwnedParagraphs: ReadonlySet<string> = new Set()) => {
    if (depth > 64) throw new RangeError('DOCX 结构容器超过 64 层。')
    for (let index = 0; index < blocks.length; index++) {
      const proxy = blocks[index]!
      for (const children of documentBlockChildContainers(proxy)) visit(children, depth + 1, lockOwnedParagraphs)
      const control = candidates.get(proxy.id)
      if (!control) continue
      candidates.delete(proxy.id)
      const source = record(control.metadata?.officeStructure), kind = source.kind as Kind, table = tableForBlock(proxy)
      const retain = (reason: string) => result.retained.push({ blockId: proxy.id, reason })
      if (control.lock && control.lock !== 'unlocked') {
        retain('原生容器边界拥有内容控件锁；保留普通表格与真实控件，以继续执行其内容及外壳锁。'); continue
      }
      const presentation = record(source.presentation), stacked = kind === 'columns' && presentation.mode === 'stacked'
      if (!table || (stacked ? table.rows.length !== array(record(record(source.block).columns).columns).length
        || table.rows.some(row => row.cells.length !== 1) : table.rows.length !== 1)
        || table.rows.some(row => row.cells.some(cell => cell.rowSpan !== 1 || cell.colSpan !== 1))) {
        retain('布局表格已增加行、合并或改变拓扑；保留当前可编辑原生表格，不用旧容器覆盖 Word 编辑。'); continue
      }
      if (controls.some(value => value.id !== control.id && value.tableRowRange?.tableId === proxy.id)) {
        retain('此原生布局行被用户内容控件拥有；保留行语义及完整控件。'); continue
      }
      const author = authorValue(source.block, kind), cells = table.rows.flatMap(row => row.cells)
      const root: DocumentBlock = { ...author, id: proxy.id, type: kind, runs: [], style: { ...author.style }, metadata: { ...author.metadata } }
      const decorations: DocumentBlock[] = []
      if (kind === 'columns') {
        const config = record(author.columns), columns = array(config.columns).map(record)
        if (cells.length < 2 || cells.length > 5) { retain('独立栏数量超出 2–5；保留当前原生表格。'); continue }
        root.columns = { ...config, columns: cells.map((cell, at) => ({ ...columns[at], id: typeof columns[at]?.id === 'string' ? columns[at]!.id : `${root.id}-column-${at}`,
          widthRatio: typeof columns[at]?.widthRatio === 'number' ? columns[at]!.widthRatio : 1, blocks: cell.blocks })) } as DocumentColumnGroup
      } else if (kind === 'callout') {
        root.callout = cloneModel(author.callout) as DocumentCalloutConfig
        const icon = root.callout?.showIcon === true
        if (cells.length !== (icon ? 2 : 1)) { retain('Callout 图标/内容单元格数量已改变；保留当前原生表格。'); continue }
        if (icon) {
          const text = decorationText(cells[0]!.blocks)
          if (text === undefined || text.length > 256 || cells[0]!.blocks.length !== 1) { retain('Word 图标单元格已包含额外正文或对象；保留其完整内容。'); continue }
          root.callout.icon = text; decorations.push(...cells[0]!.blocks)
        }
        root.children = cells.at(-1)!.blocks
      } else if (kind === 'code') {
        root.code = cloneModel(author.code) as DocumentCodeConfig
        const numbers = root.code?.showLineNumbers === true
        if (cells.length !== (numbers ? 2 : 1)) { retain('Code 行号/正文单元格数量已改变；保留当前原生表格。'); continue }
        if (numbers) {
          const expected = cells.at(-1)!.blocks.map((_block, at) => String(at + 1)).join('\n')
          if (decorationText(cells[0]!.blocks) !== expected) { retain('Word 行号栏有用户编辑；保留当前表格，避免删除这些文字。'); continue }
          decorations.push(...cells[0]!.blocks)
        }
        root.children = cells.at(-1)!.blocks
        const defaultStop = record(model.metadata?.source).defaultTabStopTwips
        const capture = (blocks: DocumentBlock[], config: DocumentCodeConfig, depth = 0) => {
          if (depth > 64) throw new RangeError('代码 Tab 来源嵌套超过 64 层。')
          for (const block of blocks) {
            const children = documentBlockChildContainers(block), current = block.code ?? config
            if (children.length) for (const contents of children) capture(contents, current, depth + 1)
            else captureDocumentCodeTabSource(block, current, typeof defaultStop === 'number' ? defaultStop : 720)
          }
        }
        capture(root.children, root.code)
      } else {
        if (cells.length !== 1) { retain('Quote 原生内容单元格已改变；保留当前表格。'); continue }
        root.children = cells[0]!.blocks
      }
      if (protectedDecoration(model, new Set(decorations.map(block => block.id)), control.id)) { retain('图标/行号被用户控件或批注引用；保留原生内容与锚点。'); continue }
      if (decorations.some(block => lockOwnedParagraphs.has(block.id))) { retain('图标/行号自身拥有内容锁端点；保留原生内容及锁，避免丢失其位置。'); continue }
      updateNativeAppearance(root, table, presentation)
      validateDocumentStructuredBlock(root)
      root.metadata.officeStructureBoundary = cleanBoundary(control)
      if (presentation.hostWidth !== undefined && (typeof presentation.hostWidth !== 'number' || !Number.isFinite(presentation.hostWidth) || presentation.hostWidth <= 0)) throw new RangeError('DOCX 结构来源宿主宽度无效。')
      root.metadata.officeStructureNative = { version: 1, table: nativeSkeleton(table), author: authorSnapshot(root),
        ...(presentation.hostWidth !== undefined ? { hostWidth: presentation.hostWidth } : {}) }
      blocks[index] = root; removed.add(control.id); result.restored.push({ blockId: root.id, kind })
    }
  }
  visit(model.blocks, 0)
  const hosts = documentStoredBlockHosts(model)
  for (const { host, blocks } of hosts) {
    const content = host.kind === DocHostKind.Story ? model.sectionHeaderFooters?.[host.sectionId]?.storyContent?.[host.story]
      : host.kind === DocHostKind.Note ? documentNotesByKind(model, host.noteKind)?.[host.noteId]?.content : documentNoteDecorationContent(model, host)
    const locks = content && captureDocumentStructureLocks(content, host.kind === DocHostKind.Story)
    visit(blocks, 0, locks?.ownedParagraphs)
    if (locks && content) locks.rebase(content)
  }
  for (const [id] of candidates) result.retained.push({ blockId: id, reason: '容器来源没有唯一当前原生宿主，保持原生内容控件来源。' })
  const byId = new Map(controls.map(control => [control.id, control]))
  model.contentControls = controls.filter(control => !removed.has(control.id))
  for (const control of model.contentControls) {
    const visited = new Set<string>()
    while (control.parentId && removed.has(control.parentId)) {
      if (visited.has(control.parentId)) throw new RangeError('DOCX 容器边界存在循环父级。')
      visited.add(control.parentId); control.parentId = byId.get(control.parentId)?.parentId
    }
  }
  for (const blocks of [model.blocks, ...hosts.map(host => host.blocks)]) reconcileDocumentBlockContentControlRanges({ ...model, blocks,
    contentControls: model.contentControls.filter(control => control.blockRange && findDocumentBlock({ blocks }, control.blockRange.blockIds[0]!)) })
  for (const { host } of hosts) {
    if (host.kind === DocHostKind.Story) {
      const section = model.sectionHeaderFooters?.[host.sectionId], content = section?.storyContent?.[host.story]
      if (!section || !content) continue
      const projection = projectDocumentStoryBlocks(content)
      section[host.story] = projection.text; section.storyContent![host.story] = projection.content
      section.pageFields = [...(section.pageFields ?? []).filter(field => field.story !== host.story), ...projection.pageFields.map(field => ({ ...field, story: host.story }))]
    } else if (host.kind === DocHostKind.Note) {
      const note = documentNotesByKind(model, host.noteKind)?.[host.noteId]
      if (note?.content) { const projection = projectDocumentStoryBlocks(note.content, 'display'); note.content = projection.content; note.text = runText(projection.content.runs) }
    } else {
      const content = documentNoteDecorationContent(model, host)
      if (content) setDocumentNoteDecorationContent(model, host, projectDocumentStoryBlocks(content, 'display').content)
    }
  }
  model.wordCount = textTargets(model).reduce((count, target) => count + runText(runsForTarget(model, target)).replace(/\s/g, '').length, 0)
  return result
}
