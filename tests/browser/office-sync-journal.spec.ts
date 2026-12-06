import { fileURLToPath } from 'node:url'
import { expect, test } from '@playwright/test'
import type { SyncJournalRecord } from '../../packages/office-studio/src/features/collaboration/sync-journal'

type JournalModule = typeof import('../../packages/office-studio/src/features/collaboration/sync-journal')
const sourcePath = fileURLToPath(new URL('../../packages/office-studio/src/features/collaboration/sync-journal.ts', import.meta.url))
const modulePath = '/@fs' + (sourcePath.startsWith('/') ? '' : '/') + sourcePath.replaceAll('\\', '/')

// Deferred browser draft: uses a real IDB transaction, including a failed put
// after the first participant's request has already been queued.
test('joint journal commits together and aborts every record on a later put failure', async ({ page }) => {
  await page.goto('/')
  const result = await page.evaluate(async modulePath => {
    const { IndexedDbSyncJournal } = await import(modulePath) as JournalModule
    const name = 'office-linked-journal-test-' + crypto.randomUUID(), server = 'https://sync.example.test', userId = 'owner'
    let journal = new IndexedDbSyncJournal(name)
    const record = (unitId: string, revision: number): SyncJournalRecord => ({
      version: 1, server, userId, unitId, clientId: unitId + '-client', pending: [],
      confirmed: { protocolVersion: 1, unitId, revision, timestamp: revision,
        model: { id: unitId, kind: 'workbook', name: String(revision), sheets: [] } },
    })
    const originalPut = IDBObjectStore.prototype.put
    try {
      await journal.writeBatch([record('source', 0), record('target', 0)])
      let count = 0, rejected = false
      IDBObjectStore.prototype.put = function (value: unknown, key?: IDBValidKey): IDBRequest<IDBValidKey> {
        if (++count === 2) throw new Error('injected later put failure')
        return originalPut.call(this, value, key)
      }
      try { await journal.writeBatch([record('source', 1), record('target', 1)]) } catch { rejected = true }
      finally { IDBObjectStore.prototype.put = originalPut }
      const aborted = await Promise.all(['source', 'target'].map(async id => (await journal.read(server, userId, id))!.confirmed.revision))
      await journal.writeBatch([record('source', 2), record('target', 2)])
      journal.dispose(); await Promise.resolve()
      journal = new IndexedDbSyncJournal(name)
      const restarted = await Promise.all(['source', 'target'].map(async id => (await journal.read(server, userId, id))!.confirmed.revision))
      return { rejected, aborted, restarted }
    } finally {
      IDBObjectStore.prototype.put = originalPut; journal.dispose(); await Promise.resolve()
      await new Promise<void>((resolve, reject) => {
        const removal = indexedDB.deleteDatabase(name)
        removal.onsuccess = () => resolve(); removal.onerror = () => reject(removal.error)
        removal.onblocked = () => reject(new Error('journal leaked an open IDB connection'))
      })
    }
  }, modulePath)
  expect(result).toEqual({ rejected: true, aborted: [0, 0], restarted: [2, 2] })
})
