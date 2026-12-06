import { OfficeServerError, syncIdentity, syncInteger, syncProtocol, syncRecord, syncString } from './office-server-protocol.ts'

export interface OfficeChatMessage {
  unitId: string; sequence: number; requestId: string; userId: string; displayName: string; text: string; timestamp: number
}
export interface OfficeChatPage {
  protocolVersion: 1; unitId: string; messages: OfficeChatMessage[]; nextSequence: number; hasMore: boolean
}
export interface OfficeChatWrite { requestId: string; text: string }
export function assertOfficeChatWrite(value: OfficeChatWrite): void {
  syncIdentity(value.requestId)
  if (typeof value.text !== 'string' || !value.text.trim() || value.text.length > 32_768
    || /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(value.text)) {
    throw new OfficeServerError('CHAT_INVALID_TEXT', '聊天内容不能为空，且须为不超过 32768 个字符的有效文字。')
  }
}
export function decodeOfficeChatPage(value: unknown, unitId: string): OfficeChatPage {
  syncRecord(value); syncProtocol(value)
  if (value.unitId !== unitId || !Array.isArray(value.messages) || value.messages.length > 200 || typeof value.hasMore !== 'boolean')
    throw new OfficeServerError('PROTOCOL_INVALID', '聊天结果的文档或分页信息无效。')
  let previous = 0
  const messages = value.messages.map(raw => {
    syncRecord(raw)
    if (typeof raw.text !== 'string') throw new OfficeServerError('PROTOCOL_INVALID', '聊天内容必须是文字。')
    // Message chunks can consist only of whitespace and may contain line breaks.
    // Identity-string validation would corrupt multiline user submissions.
    const sequence = syncInteger(raw.sequence), text = raw.text, timestamp = syncInteger(raw.timestamp)
    if (raw.unitId !== unitId || sequence <= previous || previous > 0 && sequence !== previous + 1 || sequence > 100_000
      || !text.length || text.length > 2048 || timestamp > 8_640_000_000_000_000
      || /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(text))
      throw new OfficeServerError('PROTOCOL_INVALID', '聊天消息的顺序、文档或长度无效。')
    previous = sequence
    return { unitId, sequence, requestId: syncIdentity(raw.requestId), userId: syncIdentity(raw.userId), displayName: syncString(raw.displayName), text, timestamp }
  })
  const nextSequence = syncInteger(value.nextSequence)
  if (nextSequence > 100_000 || messages.length && nextSequence !== previous || value.hasMore && !messages.length)
    throw new OfficeServerError('PROTOCOL_INVALID', '聊天分页游标无效。')
  return { protocolVersion: 1, unitId, messages, nextSequence, hasMore: value.hasMore }
}
