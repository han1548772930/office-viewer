import type { DocumentBlockType, DocumentContentControlType, DocumentModel } from './model'

/** Stored segment addresses and input sessions share the 'story' spelling but have different payloads. */
export const DocHostKind = { Story: 'story', Note: 'note', NoteDecoration: 'noteDecoration' } as const
export const DocInputKind = { Body: 'body', Story: 'story' } as const

export const DocNoteKind = { Footnote: 'footnote', Endnote: 'endnote' } as const
export type DocumentNoteKind = typeof DocNoteKind[keyof typeof DocNoteKind]
export const DOCUMENT_NOTE_KINDS = [DocNoteKind.Footnote, DocNoteKind.Endnote] as const

export function isDocumentNoteKind(value: unknown): value is DocumentNoteKind {
  return value === DocNoteKind.Footnote || value === DocNoteKind.Endnote
}

/** Native files may reuse one ID in both collections. Never search across kinds. */
export function documentNotesByKind(model: Pick<DocumentModel, 'footnotes' | 'endnotes'>, kind: DocumentNoteKind) {
  return kind === DocNoteKind.Footnote ? model.footnotes : model.endnotes
}

export const DocRevisionKind = { Insertion: 'insertion', Deletion: 'deletion' } as const
export type DocumentRevisionKind = typeof DocRevisionKind[keyof typeof DocRevisionKind]

export function isDocumentRevisionKind(value: unknown): value is DocumentRevisionKind {
  return value === DocRevisionKind.Insertion || value === DocRevisionKind.Deletion
}

export const DocBlockType = {
  Paragraph: 'paragraph', Heading: 'heading', Bullet: 'bullet', Numbered: 'numbered', Checklist: 'checklist',
  Quote: 'quote', Callout: 'callout', Code: 'code', Columns: 'columns',
  Divider: 'divider', Table: 'table', Image: 'image',
  PageBreak: 'pageBreak', ColumnBreak: 'columnBreak', SectionBreak: 'sectionBreak',
} as const satisfies { [T in DocumentBlockType as Capitalize<T>]: T }

export const DocControlType = {
  RichText: 'richText', Text: 'text', Checkbox: 'checkbox', Date: 'date', DropDownList: 'dropDownList',
  ComboBox: 'comboBox', Picture: 'picture', Group: 'group', RepeatingSection: 'repeatingSection',
  RepeatingSectionItem: 'repeatingSectionItem', DocPartObj: 'docPartObj',
} as const satisfies { [T in DocumentContentControlType as Capitalize<T>]: T }

export const DocColumnType = { Text: 'text', Number: 'number', Date: 'date', Checkbox: 'checkbox', Dropdown: 'dropdown' } as const
export type DocumentTableColumnType = typeof DocColumnType[keyof typeof DocColumnType]

export function isDocumentTableColumnType(value: unknown): value is DocumentTableColumnType {
  return value === DocColumnType.Text || value === DocColumnType.Number || value === DocColumnType.Date
    || value === DocColumnType.Checkbox || value === DocColumnType.Dropdown
}

export const DocDrawingKind = { Image: 'image', Shape: 'shape', Chart: 'chart', Group: 'group' } as const
export const DocWrapStyle = {
  Inline: 'inline', BehindText: 'behindText', InFrontOfText: 'inFrontOfText',
  WrapSquare: 'wrapSquare', WrapTopAndBottom: 'wrapTopAndBottom',
} as const
