import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, DocumentParagraphStyle } from '../../../domain/model'
import type { DocumentCell, DocumentTable } from '../model/document-model'
import { documentTableRowProperties } from '../model/document-table-style'
import { normalizeDocumentCompatibility } from '../model/document-compatibility'
import { documentDefaultStyle } from '../model/document-default-style'
import { DOCUMENT_PARAGRAPH_BORDER_FIELDS, documentParagraphBorderForField } from '../model/document-horizontal-line'
import { documentParagraphPagination, documentUsesTraditionalPagination } from '../model/document-paragraph-pagination'
import { documentEffectiveSectionSetup, documentSectionSetup } from './document-settings'
import { DEFAULT_DOCUMENT_SECTION_ID } from './section-header-footer'
import { documentComparisonNoteBodyMarkers } from './document-review-comparison-note-source'

const publicParagraphProperties = new Set([
  'startIndex', 'paragraphId', 'paragraphStyle', 'headingCollapsed', 'bullet', 'officeStudio',
])
const publicParagraphStyleProperties = new Set([
  'horizontalAlign', 'direction', 'indentStart', 'indentEnd', 'indentFirstLine', 'hanging', 'spaceAbove', 'spaceBelow',
  'spacingRule', 'lineSpacing', 'wordWrap', 'snapToGrid', 'keepLines', 'keepNext', 'widowControl', 'pageBreakBefore',
  'beforeAutoSpacing', 'afterAutoSpacing', 'contextualSpacing', 'outlineLevel', 'namedStyleType', 'paragraphMarkTextStyle',
  ...DOCUMENT_PARAGRAPH_BORDER_FIELDS,
])

export function comparisonRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}

function without(value: unknown, known: ReadonlySet<string>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(comparisonRecord(value)).filter(([key, entry]) => entry !== undefined && !known.has(key)))
}

function compareParagraphStyle(style: DocumentParagraphStyle, model?: DocumentModel): unknown {
  const { indent, indentStart, indentEnd, indentFirstLine, hanging, spacingRule, direction, ...rest } = style
  return { ...rest, indentStart: indentStart ?? indent, indentEnd: indentEnd ?? 0,
    indentFirstLine: indentFirstLine ?? 0, hanging: hanging ?? 0, spacingRule: spacingRule ?? 'auto', direction: direction ?? 'auto',
    wordWrap: style.wordWrap ?? false, ...documentParagraphPagination(style, model) }
}

/** File-open supplies parser provenance; Facade import also supplies public
 * stream offsets, resolved style baselines and generated formatting defaults.
 * Match current properties and preserve opaque attributes when comparing. */
export function documentComparisonParagraphProperties(model: DocumentModel, block: DocumentBlock): unknown {
  const { source, sourceRefs: _refs, html: _html, table: _table, style, numbering: _numbering, listLabel: _label, namedStyleType,
    univerBodyParagraphSource, univerBodyTableSource, univerParagraphPaginationResolution: _pagination, univerBodyParagraphMarkTextStyle,
    officeNoteBodyMarkers: _markers, ...metadata } = block.metadata
  const details = comparisonRecord(comparisonRecord(source).details)
  const publicSource = comparisonRecord(univerBodyParagraphSource), paragraph = comparisonRecord(publicSource.paragraph)
  const paragraphStyle = comparisonRecord(paragraph.paragraphStyle)
  const mark = comparisonRecord(univerBodyParagraphMarkTextStyle ?? paragraphStyle.paragraphMarkTextStyle)
  const expectedName = block.type === DocBlockType.Heading && block.level <= 5 ? `heading${block.level}` : 'normal'
  return { type: block.type, level: block.level, style: compareParagraphStyle(block.style, model),
    namedStyleType: namedStyleType === expectedName ? undefined : namedStyleType,
    nativeStyle: style ?? {}, nativeProperties: details.sourceFormat,
    nativeMark: details.paragraphMarkSourceFormat, paragraphMark: mark,
    terminated: publicSource.terminated !== false,
    publicTable: without(univerBodyTableSource, publicTableDescriptor),
    publicProperties: without(paragraph, publicParagraphProperties), publicStyle: without(paragraphStyle, publicParagraphStyleProperties),
    borders: DOCUMENT_PARAGRAPH_BORDER_FIELDS.map(field => documentParagraphBorderForField(block, field)), metadata,
    noteBodyMarkers: documentComparisonNoteBodyMarkers(block) }
}

const publicTableDescriptor = new Set(['tableId', 'startIndex', 'endIndex', 'officeStudio'])
const publicTableProperties = new Set(['tableId', 'tableRows', 'tableColumns', 'officeStudio', 'backgroundColor', 'align', 'indent',
  'layout', 'size', 'cellMargin', 'borderDefaults'])
const publicTableRow = new Set(['tableCells', 'officeStudio', 'trHeight', 'cantSplit', 'repeatHeaderRow'])
const publicTableCell = new Set(['rowSpan', 'columnSpan', 'officeStudio', 'backgroundColor', 'margin', 'vAlign',
  'borderTop', 'borderRight', 'borderBottom', 'borderLeft'])
const publicBorder = new Set(['color', 'width', 'dashStyle'])
const publicColumn = new Set(['size'])
const publicCellSectionIdentity = new Set(['startIndex', 'sectionId'])

function opaqueBorders(source: unknown): Record<string, unknown> {
  return Object.fromEntries(Object.entries(comparisonRecord(source)).flatMap(([side, value]) => {
    const extra = without(value, publicBorder)
    return Object.keys(extra).length ? [[side, extra]] : []
  }))
}

export function documentComparisonTableProperties(table: DocumentTable): unknown {
  const { rows: _rows, style, columnWidths, headerRowCount, ...properties } = table
  const { univerBodyTableSource, fill, background, align, indent, layout, borders, ...base } = style ?? {}
  const publicSource = comparisonRecord(univerBodyTableSource)
  const columns = Array.isArray(publicSource.tableColumns) ? publicSource.tableColumns.flatMap((column, index) => {
    const extra = without(column, publicColumn)
    return Object.keys(extra).length ? [[index, extra]] : []
  }) : []
  return { ...properties, columnWidths: columnWidths ?? [], headerRowCount: headerRowCount ?? 0,
    // The domain model and public snapshot use fixed layout when unspecified.
    // Parser input may omit the value while a Facade import makes it explicit.
    style: { ...base, fill: fill ?? background, align: align ?? 'left', indent: indent ?? 0, layout: layout ?? 'fixed', borders: borders ?? {} },
    publicProperties: without(publicSource, publicTableProperties), publicBorders: opaqueBorders(publicSource.borderDefaults), publicColumns: columns }
}

export function documentComparisonTableRowProperties(table: DocumentTable, index: number): unknown {
  const { id: _id, cells: _cells, height: _height, heightRule: _rule, allowSplit: _split, style, ...other } = table.rows[index]!
  const { univerBodyRowSource, ...base } = style ?? {}
  return { ...other, ...documentTableRowProperties(table, index), style: base, publicProperties: without(univerBodyRowSource, publicTableRow) }
}

export function documentComparisonTableCellProperties(cell: DocumentCell): unknown {
  const { id: _id, columnIndex: _column, blocks: _blocks, style, ...other } = cell
  const { univerBodyCellSource, univerBodyCellSectionSource, fill, background, verticalAlign, borders, ...base } = style
  const publicSource = comparisonRecord(univerBodyCellSource)
  return { ...other, style: { ...base, fill: fill ?? background, verticalAlign: verticalAlign ?? 'top', borders: borders ?? {} },
    // Export assigns a section identity to every cell. Its location and ID
    // are provenance; retain every authored/opaque section property in parity.
    publicSection: without(univerBodyCellSectionSource, publicCellSectionIdentity),
    publicProperties: without(publicSource, publicTableCell), publicBorders: opaqueBorders({ top: publicSource.borderTop,
      right: publicSource.borderRight, bottom: publicSource.borderBottom, left: publicSource.borderLeft }) }
}

export function documentComparisonPageProperties(model: DocumentModel): unknown {
  const defaults = documentDefaultStyle(model)
  const office = comparisonRecord(comparisonRecord(model.metadata?.source).officeSource)
  const section = documentSectionSetup(model, DEFAULT_DOCUMENT_SECTION_ID)
  const { sectionId: _sectionId, columnGap: _columnGap, pageNumberStart, ...layout } = documentEffectiveSectionSetup(model, DEFAULT_DOCUMENT_SECTION_ID)
  return { text: { ...defaults.text, color: defaults.text.color.toUpperCase(), verticalAlign: defaults.text.verticalAlign ?? 'baseline' },
    paragraph: compareParagraphStyle(defaults.paragraph),
    styles: comparisonRecord(office.styles).xml, theme: comparisonRecord(office.theme).xml,
    ...layout, pageNumberStart: pageNumberStart ?? 1, sectionStart: section.sectionStart ?? 'nextPage',
    columnSource: section.columnSource, noteProperties: section.noteProperties ?? {}, suppressEndnotes: section.suppressEndnotes ?? false,
    noteSettings: comparisonNoteSettings(model), compatibility: normalizeDocumentCompatibility(model.metadata?.documentCompatibility),
    flavor: documentUsesTraditionalPagination(model) ? 1 : model.metadata?.documentFlavor }
}

/** The host comparison owns separator text and its inline/paragraph revisions.
 * Comparing its derived literal cache as a page setting would reject every
 * real edit before that content reaches its command/model pipeline. Keep all
 * numbering, layout and opaque non-content properties in this comparison. */
function comparisonNoteSettings(model: DocumentModel): unknown {
  return Object.fromEntries(Object.entries(model.noteSettings ?? {}).map(([kind, value]) => {
    const { separator: _separator, continuationSeparator: _continuationSeparator, continuationNotice: _continuationNotice, metadata, ...properties } = value
    const { officeDormantNoteDecorations, ...opaque } = metadata ?? {}
    const dormant = comparisonRecord(officeDormantNoteDecorations), { contents: _contents, ...dormantProperties } = dormant
    return [kind, { ...properties, ...(metadata ? { metadata: { ...opaque,
      ...(officeDormantNoteDecorations !== undefined ? { officeDormantNoteDecorations: dormantProperties } : {}) } } : {}) }]
  }))
}
