import type { PdfSnapshot } from '../../api/pdf-facade.ts'
import { cloneSyncValue, type SyncRecord } from './office-server-protocol.ts'
import { officePdfAuthorFields, officePdfSnapshotPage } from './pdf-server-document.ts'
import { applySyncMutations, diffSyncModels, rebaseSyncMutations } from './sync-mutations.ts'

function historyModel(snapshot: PdfSnapshot): SyncRecord {
  return cloneSyncValue({ ...officePdfAuthorFields(snapshot), imageAssets: snapshot.imageAssets?.map(({ id, format }) => ({ id, format })) ?? [] }) as SyncRecord
}

/** Carry local undo/redo over confirmed edits to the same native source. Native
 * source operations and overlapping edits end the replayable portion. */
export function rebasePdfHistorySnapshots(current: PdfSnapshot, incoming: PdfSnapshot, history: readonly PdfSnapshot[]): PdfSnapshot[] {
  if (!history.length || current.source !== incoming.source) return []
  const restored: PdfSnapshot[] = []
  const assets = new Map([...(current.imageAssets ?? []), ...(incoming.imageAssets ?? [])].map(asset => [asset.id, asset]))
  let before = historyModel(current), after = historyModel(incoming)
  for (let index = history.length - 1; index >= 0; index--) {
    const entry = history[index]!
    if (entry.source !== current.source) break
    for (const asset of entry.imageAssets ?? []) if (!assets.has(asset.id)) assets.set(asset.id, asset)
    try {
      const authored = historyModel(entry)
      const inverse = diffSyncModels(before, authored)
      const remote = diffSyncModels(before, after)
      const replay = rebaseSyncMutations(inverse, remote,
        { clientId: 'local-history', transactionId: String(index) }, { clientId: 'confirmed', transactionId: 'server' })
      before = authored
      if (!replay.length) break
      after = applySyncMutations(after, replay)
      if (!Array.isArray(after.pages) || !Array.isArray(after.imageAssets)) break
      const imageAssets = after.imageAssets.map(entry => {
        if (!entry || typeof entry !== 'object' || Array.isArray(entry) || typeof entry.id !== 'string') throw new TypeError('Invalid rebased PDF image.')
        const asset = assets.get(entry.id)
        if (!asset || asset.format !== entry.format) throw new TypeError('Missing rebased PDF image.')
        return asset
      })
      restored.push({ ...incoming, pages: after.pages.map(officePdfSnapshotPage), imageAssets })
    } catch {
      // Keeping this snapshot would undo someone else's confirmed change.
      break
    }
  }
  return restored.reverse()
}
