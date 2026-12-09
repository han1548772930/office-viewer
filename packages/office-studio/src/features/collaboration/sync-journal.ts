import { cloneSyncValue, decodeSyncMutation, decodeSyncRequest, decodeSyncSnapshot, OfficeServerError, syncInteger, syncRecord, syncString,
  type SyncMutation, type SyncRecord, type SyncRequest, type SyncSnapshot } from './office-server-protocol'
import { decodeSyncLinkedRequest, type SyncLinkedRequest } from './sync-linked-protocol'

export interface SyncLinkedPending { clientId: string; unitIds: string[]; request?: SyncLinkedRequest }
export interface SyncPendingChange { transactionId: string; mutations: SyncMutation[]; request?: SyncRequest; linked?: SyncLinkedPending; label?: string }
export interface SyncRecovery { recoveryId: string; timestamp: number; confirmed: SyncSnapshot; pending: SyncPendingChange[]; local: SyncRecord }
export interface SyncJournalRecord { version: 1; server: string; userId: string; unitId: string; clientId: string; confirmed: SyncSnapshot; pending: SyncPendingChange[]; recoveries?: SyncRecovery[] }
export interface SyncJournal {
  acquire?(server: string, userId: string, unitId: string): Promise<() => void>
  read(server: string, userId: string, unitId: string): Promise<SyncJournalRecord | undefined>
  write(record: SyncJournalRecord): Promise<void>
  /** Linked edits must persist every participant before any can be sent. */
  writeBatch?(records: readonly SyncJournalRecord[]): Promise<void>
  readResource?(server: string, userId: string, unitId: string, resourceId: string): Promise<Blob | undefined>
  writeResource?(server: string, userId: string, unitId: string, resourceId: string, blob: Blob): Promise<void>
  remove(server: string, userId: string, unitId: string): Promise<void>
  dispose(): void
}
export function decodeSyncJournal(value: unknown): SyncJournalRecord {
  syncRecord(value, '离线日志')
  if (value.version !== 1 || !Array.isArray(value.pending) || value.pending.length > 10_000) throw new OfficeServerError('OFFLINE_INVALID', '离线日志版本或队列无效。')
  const seen = new Set<string>()
  const pending = value.pending.map(item => {
    syncRecord(item); const transactionId = syncString(item.transactionId)
    if (seen.has(transactionId) || !Array.isArray(item.mutations)) throw new OfficeServerError('OFFLINE_INVALID', '离线日志事务重复或缺少变更。')
    seen.add(transactionId)
    const request = item.request === undefined ? undefined : decodeSyncRequest(item.request)
    if (request && request.transactionId !== transactionId) throw new OfficeServerError('OFFLINE_INVALID', '离线日志请求身份不匹配。')
    let linked: SyncLinkedPending | undefined
    if (item.linked !== undefined) {
      syncRecord(item.linked)
      if (request || !Array.isArray(item.linked.unitIds) || item.linked.unitIds.length < 2 || item.linked.unitIds.length > 100) throw new OfficeServerError('OFFLINE_INVALID', '联合日志成员无效或混入单独请求。')
      const unitIds = item.linked.unitIds.map(id => syncString(id)), clientId = syncString(item.linked.clientId)
      if (new Set(unitIds).size !== unitIds.length || !unitIds.includes(syncString(value.unitId))) throw new OfficeServerError('OFFLINE_INVALID', '联合日志缺少当前文档或包含重复成员。')
      const joint = item.linked.request === undefined ? undefined : decodeSyncLinkedRequest(item.linked.request)
      if (joint && (joint.clientId !== clientId || joint.transactionId !== transactionId || joint.participants.length !== unitIds.length
        || joint.participants.some((member, index) => member.unitId !== unitIds[index])
        || joint.participants.find(member => member.unitId === value.unitId)?.clientId !== value.clientId)) throw new OfficeServerError('OFFLINE_INVALID', '联合日志请求与成员身份不同。')
      linked = { clientId, unitIds, ...(joint ? { request: joint } : {}) }
    }
    if (item.label !== undefined && typeof item.label !== 'string') throw new OfficeServerError('OFFLINE_INVALID', '离线日志标签无效。')
    return { transactionId, mutations: item.mutations.map(decodeSyncMutation), ...(request ? { request } : {}), ...(linked ? { linked } : {}), ...(item.label === undefined ? {} : { label: item.label }) }
  })
  const confirmed = decodeSyncSnapshot(value.confirmed), unitId = syncString(value.unitId), clientId = syncString(value.clientId)
  if (confirmed.unitId !== unitId || pending.some(item => item.request && item.request.clientId !== clientId)) throw new OfficeServerError('OFFLINE_INVALID', '离线日志文档或客户端身份不匹配。')
  const result: SyncJournalRecord = { version: 1, server: syncString(value.server, '服务器'), userId: syncString(value.userId), unitId, clientId, confirmed, pending }
  if (value.recoveries !== undefined) {
    if (!Array.isArray(value.recoveries) || value.recoveries.length > 100) throw new OfficeServerError('RESOURCE_LIMIT', '本地冲突恢复记录超过预算。')
    const recoveryIds = new Set<string>()
    result.recoveries = value.recoveries.map(recovery => {
      syncRecord(recovery, '冲突恢复记录')
      const recoveryId = syncString(recovery.recoveryId), local = cloneSyncValue(recovery.local); syncRecord(local)
      if (recoveryIds.has(recoveryId) || local.id !== unitId) throw new OfficeServerError('OFFLINE_INVALID', '冲突恢复记录的身份无效。')
      recoveryIds.add(recoveryId)
      const record = decodeSyncJournal({ ...result, recoveries: undefined, confirmed: recovery.confirmed, pending: recovery.pending })
      return { recoveryId, timestamp: syncInteger(recovery.timestamp), confirmed: record.confirmed, pending: record.pending, local }
    })
  }
  return result
}
/** IndexedDB acknowledgement waits for transaction.complete, not request.success. */
export class IndexedDbSyncJournal implements SyncJournal {
  private connection?: Promise<IDBDatabase>
  private disposed = false
  private readonly releases = new Set<() => void>()
  private readonly databaseName: string;
  private readonly factory: IDBFactory | undefined;
  constructor(databaseName = 'office-studio-sync-v1', factory: IDBFactory | undefined = globalThis.indexedDB) {
    this.databaseName = databaseName; this.factory = factory;
    }
  private open(): Promise<IDBDatabase> {
    if (this.disposed) return Promise.reject(new OfficeServerError('DISPOSED', '离线日志已释放。'))
    if (!this.factory) return Promise.reject(new OfficeServerError('OFFLINE_UNAVAILABLE', '当前环境没有持久离线日志，请提供 SyncJournal。'))
    return this.connection ??= new Promise<IDBDatabase>((resolve, reject) => {
      const request = this.factory!.open(this.databaseName, 1); let settled = false
      request.onupgradeneeded = () => { if (!request.result.objectStoreNames.contains('units')) request.result.createObjectStore('units') }
      request.onblocked = () => { settled = true; reject(new OfficeServerError('OFFLINE_BLOCKED', '其他工作台阻塞了离线日志升级。')) }
      request.onerror = () => { settled = true; reject(new OfficeServerError('OFFLINE_UNAVAILABLE', request.error?.message ?? '无法打开离线日志。')) }
      request.onsuccess = () => {
        const database = request.result
        if (settled || this.disposed) { database.close(); if (!settled) reject(new OfficeServerError('DISPOSED', '离线日志已释放。')); return }
        database.onversionchange = () => { database.close(); this.connection = undefined }
        resolve(database)
      }
    }).catch(error => { this.connection = undefined; throw error })
  }
  private key(server: string, userId: string, unitId: string): string { return JSON.stringify([server, userId, unitId]) }
  async acquire(server: string, userId: string, unitId: string): Promise<() => void> {
    if (this.disposed) throw new OfficeServerError('DISPOSED', '离线日志已释放。')
    const locks = globalThis.navigator?.locks
    if (!locks) throw new OfficeServerError('OFFLINE_LOCK_UNAVAILABLE', '持久同步需要浏览器的 Web Locks，或宿主提供独占 SyncJournal。')
    return new Promise((resolve, reject) => {
      void locks.request('office-sync:' + this.databaseName + ':' + this.key(server, userId, unitId), { ifAvailable: true }, async lock => {
        if (!lock) { reject(new OfficeServerError('OFFLINE_IN_USE', '该身份的离线队列正在另一个工作台中同步。')); return }
        if (this.disposed) { reject(new OfficeServerError('DISPOSED', '离线日志已释放。')); return }
        await new Promise<void>(unlock => {
          const release = () => { this.releases.delete(release); unlock() }
          this.releases.add(release); resolve(release)
        })
      }).catch(reject)
    })
  }
  private async transact<T>(mode: IDBTransactionMode, operate: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
    const database = await this.open()
    if (this.disposed) throw new OfficeServerError('DISPOSED', '离线日志已释放。')
    return new Promise<T>((resolve, reject) => {
      const transaction = database.transaction('units', mode), store = transaction.objectStore('units')
      let result: T, request: IDBRequest<T>
      try { request = operate(store) } catch (error) { transaction.abort(); reject(error); return }
      request.onsuccess = () => { result = request.result }
      transaction.oncomplete = () => resolve(result)
      transaction.onabort = () => reject(new OfficeServerError('OFFLINE_WRITE_FAILED', transaction.error?.message ?? request.error?.message ?? '离线日志事务失败。'))
      transaction.onerror = () => { /* Abort is the single settled failure path. */ }
    })
  }
  async read(server: string, userId: string, unitId: string): Promise<SyncJournalRecord | undefined> {
    const value: unknown = await this.transact('readonly', store => store.get(this.key(server, userId, unitId)))
    if (value === undefined) return undefined
    const record = decodeSyncJournal(value)
    if (record.server !== server || record.userId !== userId || record.unitId !== unitId) throw new OfficeServerError('OFFLINE_IDENTITY', '离线日志属于其他身份或文档。')
    return record
  }
  async write(record: SyncJournalRecord): Promise<void> {
    const valid = decodeSyncJournal(cloneSyncValue(record, 256 * 1024 * 1024))
    await this.transact('readwrite', store => store.put(valid, this.key(valid.server, valid.userId, valid.unitId)))
  }
  async readResource(server: string, userId: string, unitId: string, resourceId: string): Promise<Blob | undefined> {
    const value: unknown = await this.transact('readonly', store => store.get(JSON.stringify([server, userId, unitId, resourceId])))
    if (value !== undefined && !(value instanceof Blob)) throw new OfficeServerError('OFFLINE_INVALID', '离线资源的内容无效。')
    return value
  }
  async writeResource(server: string, userId: string, unitId: string, resourceId: string, blob: Blob): Promise<void> {
    await this.transact('readwrite', store => store.put(blob, JSON.stringify([server, userId, unitId, resourceId])))
  }
  async writeBatch(records: readonly SyncJournalRecord[]): Promise<void> {
    if (!Array.isArray(records) || records.length < 2 || records.length > 100) throw new OfficeServerError('OFFLINE_INVALID', '联合日志需要 2 至 100 个文档。')
    const valid = records.map(record => decodeSyncJournal(cloneSyncValue(record, 256 * 1024 * 1024))), first = valid[0]!
    if (valid.some(record => record.server !== first.server || record.userId !== first.userId)
      || new Set(valid.map(record => record.unitId)).size !== valid.length) throw new OfficeServerError('OFFLINE_IDENTITY', '联合日志必须属于同一服务器和用户，并包含不同文档。')
    const database = await this.open()
    if (this.disposed) throw new OfficeServerError('DISPOSED', '离线日志已释放。')
    await new Promise<void>((resolve, reject) => {
      const transaction = database.transaction('units', 'readwrite'), store = transaction.objectStore('units')
      transaction.oncomplete = () => resolve()
      transaction.onabort = () => reject(new OfficeServerError('OFFLINE_WRITE_FAILED', transaction.error?.message ?? '联合离线日志事务失败。'))
      transaction.onerror = () => { /* The entire group completes or aborts. */ }
      try { for (const record of valid) store.put(record, this.key(record.server, record.userId, record.unitId)) }
      catch (error) { transaction.abort(); reject(error) }
    })
  }
  async remove(server: string, userId: string, unitId: string): Promise<void> { await this.transact('readwrite', store => store.delete(this.key(server, userId, unitId))) }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const release of this.releases) release(); void this.connection?.then(database => database.close(), () => undefined) }
}
