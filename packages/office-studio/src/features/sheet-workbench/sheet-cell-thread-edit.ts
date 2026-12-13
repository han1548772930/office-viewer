import type { WorkbookModel } from '../../domain/model.ts'
import { assertWorkbookCellThreadBudget, newSheetThreadId, normalizeSheetCellThreads, normalizeSheetThreadId, retainSheetThreadMentions,
  sheetThreadMessages, type SheetCellThread, type SheetCellThreadMention, type SheetCellThreadMessage,
  type SheetCellThreadPerson } from '../../domain/sheet-cell-threads.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'

export type SheetCellThreadChange = ({ kind: 'create' | 'reply'; text: string; mentions?: SheetCellThreadMention[] })
  | { kind: 'edit'; messageId: string; text: string; mentions?: SheetCellThreadMention[] }
  | { kind: 'remove'; messageId: string }
  | { kind: 'resolve'; resolved: boolean }

const LOCAL_PROVIDER = 'OfficeViewer'
export function canEditSheetThreadMessage(message: SheetCellThreadMessage, userId: string): boolean {
  return message.author.providerId === LOCAL_PROVIDER && message.author.userId === userId
}

function authorFor(workbook: WorkbookModel, userId: string, target?: SheetCellThread): SheetCellThreadPerson {
  for (const sheet of workbook.sheets) for (const thread of sheet.cellThreads ?? []) for (const message of sheetThreadMessages(thread)) {
    if (canEditSheetThreadMessage(message, userId)) return message.author
  }
  // A mention can carry the native GUID of a first-time respondent. Only reuse
  // it within this thread and when every field agrees with the local identity.
  let candidate: SheetCellThreadPerson | undefined
  if (target) for (const message of sheetThreadMessages(target)) for (const { person } of message.mentions ?? []) {
    if (person.providerId !== LOCAL_PROVIDER || person.userId !== userId) continue
    if (person.displayName !== userId || (candidate && person.id !== candidate.id)) {
      return { id: newSheetThreadId(), providerId: LOCAL_PROVIDER, userId, displayName: userId }
    }
    candidate = person
  }
  return candidate ?? { id: newSheetThreadId(), providerId: LOCAL_PROVIDER, userId, displayName: userId }
}

/** One content transaction; never mutates the cell's formula, value or rich text. */
export function applySheetCellThreadChange(workbook: WorkbookModel, sheetId: string, row: number, col: number,
  userId: string, change: SheetCellThreadChange): boolean {
  const sheet = workbook.sheets.find(item => item.id === sheetId)
  if (!sheet) throw new Error('单元格评论的工作表已关闭。')
  if (!change || typeof change !== 'object') throw new TypeError('缺少评论操作。')
  const list = sheet.cellThreads ?? []
  const prior = list.find(item => item.row === row && item.col === col)
  let next: SheetCellThread | undefined = prior
  const compose = (text: string, mentions?: SheetCellThreadMention[]): SheetCellThreadMessage => {
    if (typeof text !== 'string' || !text.trim()) throw new TypeError('请输入评论文字。')
    return { id: newSheetThreadId(), author: authorFor(workbook, userId, prior), date: new Date().toISOString(), text,
      ...(mentions?.length ? { mentions } : {}) }
  }
  if (change.kind === 'create') {
    if (prior || sheet.cellNotes?.some(note => note.row === row && note.col === col)) throw new Error('该单元格已有评论或旧式批注。')
    next = { row, col, resolved: false, root: compose(change.text, change.mentions) }
  } else {
    if (!prior) throw new Error('线程评论已移除。')
    if (change.kind === 'reply') {
      if (prior.resolved) throw new Error('请先重新打开已解决的评论。')
      next = { ...prior, replies: [...(prior.replies ?? []), compose(change.text, change.mentions)] }
    } else if (change.kind === 'resolve') {
      if (typeof change.resolved !== 'boolean') throw new TypeError('评论状态无效。')
      next = { ...prior, resolved: change.resolved }
    } else if (change.kind === 'remove' || change.kind === 'edit') {
      const id = normalizeSheetThreadId(change.messageId), message = sheetThreadMessages(prior).find(item => item.id === id)
      if (!message) throw new Error('线程评论消息已更改。')
      if (change.kind === 'remove') next = id === prior.root.id ? undefined : { ...prior, replies: prior.replies?.filter(item => item.id !== id) }
      else {
        if (prior.resolved || !canEditSheetThreadMessage(message, userId)) throw new Error('只能编辑自己撰写且未解决的评论。')
        if (typeof change.text !== 'string' || !change.text.trim()) throw new TypeError('请输入评论文字。')
        const mentions = change.mentions ?? retainSheetThreadMentions(message.text, change.text, message.mentions)
        const { mentions: _mentions, ...content } = message
        const replacement = { ...content, text: change.text, ...(mentions?.length ? { mentions } : {}) }
        next = id === prior.root.id ? { ...prior, root: replacement }
          : { ...prior, replies: prior.replies?.map(item => item.id === id ? replacement : item) }
      }
    } else throw new TypeError('未知的单元格评论操作。')
  }
  if (equivalentModelData(prior, next)) return false
  const updated = list.filter(item => item !== prior)
  if (next) updated.push(next)
  const records = normalizeSheetCellThreads(updated)
  assertWorkbookCellThreadBudget(workbook.sheets.map(item => item === sheet ? { ...sheet, cellThreads: records } : item), workbook.metadata?.nativeThreadPeople)
  sheet.cellThreads = records
  return true
}
