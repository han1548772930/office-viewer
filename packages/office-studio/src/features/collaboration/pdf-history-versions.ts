import type { SyncVersion } from './office-server-protocol.ts'

type PdfHistoryItem =
  | { readonly kind: 'day'; readonly key: string; readonly timestamp: number | null }
  | { readonly kind: 'version'; readonly key: string; readonly version: SyncVersion }

export function pdfHistoryItems(versions: readonly SyncVersion[]): readonly PdfHistoryItem[] {
  const items: PdfHistoryItem[] = []
  let previousDay: string | undefined
  for (const version of versions) {
    const date = new Date(version.timestamp)
    const valid = Number.isFinite(date.getTime())
    const day = valid ? `${date.getFullYear()}-${date.getMonth()}-${date.getDate()}` : ''
    if (day !== previousDay) {
      items.push({ kind: 'day', key: `day-${version.revision}`, timestamp: valid ? version.timestamp : null })
      previousDay = day
    }
    items.push({ kind: 'version', key: `version-${version.revision}`, version })
  }
  return items
}
