import { OFFICE_SERVER_PROTOCOL, OfficeServerError, decodeSyncChangeset, decodeSyncRequest, syncIdentity, syncProtocol, syncRecord,
  type SyncChangeset, type SyncRequest } from './office-server-protocol.ts'

export interface SyncLinkedParticipant extends Pick<SyncRequest, 'clientId' | 'baseServerRevision' | 'mutations' | 'label'> { unitId: string }
export interface SyncLinkedRequest {
  protocolVersion: 1; clientId: string; transactionId: string; participants: SyncLinkedParticipant[]
}
export interface SyncLinkedChangeset {
  protocolVersion: 1; clientId: string; transactionId: string; changesets: SyncChangeset[]
}

export function decodeSyncLinkedRequest(value: unknown): SyncLinkedRequest {
  syncRecord(value); syncProtocol(value)
  const clientId = syncIdentity(value.clientId), transactionId = syncIdentity(value.transactionId)
  if (!Array.isArray(value.participants) || value.participants.length < 2 || value.participants.length > 100) {
    throw new OfficeServerError('PROTOCOL_INVALID', '联合事务需要 2 至 100 个不同文档。')
  }
  const seen = new Set<string>()
  const participants = value.participants.map(input => {
    syncRecord(input)
    const unitId = syncIdentity(input.unitId)
    if (seen.has(unitId)) throw new OfficeServerError('PROTOCOL_INVALID', '联合事务不能重复文档。')
    seen.add(unitId)
    const request = decodeSyncRequest({ protocolVersion: OFFICE_SERVER_PROTOCOL, clientId: input.clientId, transactionId,
      baseServerRevision: input.baseServerRevision, mutations: input.mutations, ...(input.label === undefined ? {} : { label: input.label }) })
    // A participant may become unchanged after rebase or grouped recovery;
    // its revision still belongs to the same atomic confirmation boundary.
    return { unitId, clientId: request.clientId, baseServerRevision: request.baseServerRevision, mutations: request.mutations,
      ...(request.label === undefined ? {} : { label: request.label }) }
  })
  return { protocolVersion: OFFICE_SERVER_PROTOCOL, clientId, transactionId, participants }
}

/** A successful HTTP request is insufficient: every requested owner and its
 * immutable identity must have exactly one durable confirmation. */
export function decodeSyncLinkedChangeset(value: unknown, request: SyncLinkedRequest): SyncLinkedChangeset {
  syncRecord(value); syncProtocol(value)
  if (value.clientId !== request.clientId || value.transactionId !== request.transactionId || !Array.isArray(value.changesets)
    || value.changesets.length !== request.participants.length) throw new OfficeServerError('ACK_IDENTITY', '联合事务确认身份或文档数量不匹配。', 409)
  let userId: string | undefined
  const changesets = value.changesets.map((input, index) => {
    const change = decodeSyncChangeset(input), participant = request.participants[index]!
    userId ??= change.userId
    if (change.unitId !== participant.unitId || change.clientId !== participant.clientId || change.transactionId !== request.transactionId
      || change.userId !== userId || change.baseServerRevision < participant.baseServerRevision
      || change.serverRevision !== change.baseServerRevision + 1) throw new OfficeServerError('ACK_IDENTITY', '联合事务的参与文档确认不匹配。', 409)
    return change
  })
  return { protocolVersion: OFFICE_SERVER_PROTOCOL, clientId: request.clientId, transactionId: request.transactionId, changesets }
}
