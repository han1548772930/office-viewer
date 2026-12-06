import type { OfficeStudio } from '../../api/office-studio.ts'
import type { SyncRecord } from './office-server-protocol.ts'

// An internal synchronous permit issued by the authenticated session adapter.
// It is bound to the exact input object, not a public option callers can forge.
// Pending edits are validated against the confirmed server model before entry.
const confirmed = new WeakMap<OfficeStudio, Set<SyncRecord>>()
export function withConfirmedSyncPublication<T>(studio: OfficeStudio, model: SyncRecord, publish: () => T): T {
  const inputs = confirmed.get(studio) ?? new Set<SyncRecord>()
  confirmed.set(studio, inputs); inputs.add(model)
  try { return publish() }
  finally { inputs.delete(model); if (!inputs.size) confirmed.delete(studio) }
}
export function isConfirmedSyncPublication(studio: OfficeStudio, model: SyncRecord): boolean {
  return confirmed.get(studio)?.has(model) === true
}
