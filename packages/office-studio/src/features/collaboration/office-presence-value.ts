import type { CellRange } from '../../domain/model'
import type { DocumentInputLocation } from '../document/model/document-input-session'
import type { DocumentPoint } from '../document/model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../document/model/document-block-host'
import { DOCUMENT_STORY_KEYS, type DocumentStoryKey } from '../document/model/document-story'
import { OfficeServerError, syncIdentity, syncInteger, syncRecord, syncString } from './office-server-protocol'

export type OfficePresencePosition =
  | { kind: 'sheet'; sheetId: string; range: CellRange }
  | { kind: 'document'; location: DocumentInputLocation }

export interface OfficePresenceValue {
  version: 1
  revision: number
  position?: OfficePresencePosition
}

export interface OfficePresenceMember {
  unitId: string
  userId: string
  displayName: string
  clientId: string
  expiresAt: number
  value?: OfficePresenceValue
}

export interface OfficePresencePage {
  serverTime: number
  members: OfficePresenceMember[]
}

const storyKeys = new Set<string>(DOCUMENT_STORY_KEYS)

function storyKey(value: unknown): DocumentStoryKey {
  const key = syncString(value)
  if (!storyKeys.has(key)) throw new OfficeServerError('PROTOCOL_INVALID', '协作光标的文档内容区无效。')
  return key as DocumentStoryKey
}

function nonnegative(value: unknown, max: number): number {
  const index = syncInteger(value, '协作光标位置')
  if (index > max) throw new OfficeServerError('PROTOCOL_INVALID', '协作光标位置越界。')
  return index
}

function point(value: unknown): DocumentPoint {
  syncRecord(value, '文档光标')
  return {
    blockId: syncIdentity(value.blockId),
    offset: syncInteger(value.offset, '字符位置'),
    ...(value.row === undefined ? {} : { row: nonnegative(value.row, 1_048_575) }),
    ...(value.col === undefined ? {} : { col: nonnegative(value.col, 16_383) }),
    ...(value.cellBlockId === undefined ? {} : { cellBlockId: syncIdentity(value.cellBlockId) }),
    ...(value.bidiAffinity === 'leading' || value.bidiAffinity === 'trailing' ? { bidiAffinity: value.bidiAffinity } : {}),
  }
}

function blockHost(value: unknown): DocumentAuxiliaryBlockHost | undefined {
  if (value === undefined) return undefined
  syncRecord(value, '协作光标的内容区')
  if (value.kind === 'story') return { kind: 'story', sectionId: syncIdentity(value.sectionId), story: storyKey(value.story) }
  const noteKind = value.noteKind
  if (noteKind === 'footnote' || noteKind === 'endnote') {
    if (value.kind === 'note') return { kind: 'note', noteKind, noteId: syncIdentity(value.noteId) }
    const decoration = value.decoration
    if (value.kind === 'noteDecoration' && (decoration === 'separator' || decoration === 'continuationSeparator' || decoration === 'continuationNotice')) {
      return { kind: 'noteDecoration', noteKind, decoration,
        ...(value.dormantIndex === undefined ? {} : { dormantIndex: syncInteger(value.dormantIndex) }) }
    }
  }
  throw new OfficeServerError('PROTOCOL_INVALID', '协作光标的文档内容区无效。')
}

function location(value: unknown): DocumentInputLocation {
  syncRecord(value, '协作输入位置')
  if (value.kind === 'story') {
    syncRecord(value.range, '页眉页脚光标')
    const { sectionId, story, start, end } = value.range
    return { kind: 'story', range: { sectionId: syncIdentity(sectionId), story: storyKey(story),
      start: syncInteger(start, '字符位置'), end: syncInteger(end, '字符位置') } }
  }
  if (value.kind === 'body') {
    syncRecord(value.selection, '文档选区')
    const host = blockHost(value.host)
    return { kind: 'body', selection: { anchor: point(value.selection.anchor), focus: point(value.selection.focus) },
      ...(host ? { host, ...(value.stored === true ? { stored: true as const } : {}) } : {}) }
  }
  throw new OfficeServerError('PROTOCOL_INVALID', '协作输入位置无效。')
}

function position(value: unknown): OfficePresencePosition {
  syncRecord(value, '协作选区')
  if (value.kind === 'document') return { kind: 'document', location: location(value.location) }
  if (value.kind === 'sheet') {
    syncRecord(value.range, '工作表选区')
    const range = {
      startRow: nonnegative(value.range.startRow, 1_048_575), endRow: nonnegative(value.range.endRow, 1_048_575),
      startCol: nonnegative(value.range.startCol, 16_383), endCol: nonnegative(value.range.endCol, 16_383),
    }
    if (range.startRow <= range.endRow && range.startCol <= range.endCol) return { kind: 'sheet', sheetId: syncIdentity(value.sheetId), range }
  }
  throw new OfficeServerError('PROTOCOL_INVALID', '协作选区无效。')
}

/** Keep presence interoperable with clients that only publish an online state. */
export function decodeOfficePresenceValue(value: unknown): OfficePresenceValue | undefined {
  try {
    syncRecord(value, '协作在线状态')
    if (value.version !== 1) return undefined
    return { version: 1, revision: syncInteger(value.revision),
      ...(value.position === undefined ? {} : { position: position(value.position) }) }
  } catch (error) {
    if (error instanceof OfficeServerError && error.code === 'PROTOCOL_INVALID') return undefined
    throw error
  }
}

export function decodeOfficePresenceMember(value: unknown, unitId: string): OfficePresenceMember {
  syncRecord(value, '协作成员')
  if (value.unitId !== unitId) throw new OfficeServerError('PROTOCOL_INVALID', '协作成员不属于当前文档。')
  const userId = syncIdentity(value.userId)
  return {
    unitId, userId, displayName: value.displayName === undefined ? userId : syncString(value.displayName, '用户名称'),
    clientId: syncIdentity(value.clientId), expiresAt: syncInteger(value.expiresAt, '到期时间'),
    value: decodeOfficePresenceValue(value.value),
  }
}
