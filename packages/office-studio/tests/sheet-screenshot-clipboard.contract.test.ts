import { afterEach, expect, test, vi } from 'vitest'
import { writeSheetScreenshotClipboard } from '../src/features/sheet-print/sheet-print-screenshot'

class TestClipboardItem {
  readonly values: Record<string, Blob | Promise<Blob>>
  constructor(values: Record<string, Blob | Promise<Blob>>) { this.values = values }
}
afterEach(() => { vi.unstubAllGlobals() })

test('clipboard write starts in the gesture while its PNG preparation is pending', async () => {
  let resolveSource!: (source: string) => void
  const source = new Promise<string>(resolve => { resolveSource = resolve }), blobs: Blob[] = []
  const write = vi.fn(async (items: TestClipboardItem[]) => { blobs.push(await items[0]!.values['image/png']!) })
  vi.stubGlobal('ClipboardItem', TestClipboardItem); vi.stubGlobal('navigator', { clipboard: { write } })
  const result = writeSheetScreenshotClipboard(source, () => true)
  expect(write).toHaveBeenCalledOnce(); expect(blobs).toHaveLength(0)
  resolveSource('data:image/png;base64,AQID')
  await expect(result).resolves.toBe(true)
  expect(blobs[0]!.type).toBe('image/png'); expect(blobs[0]!.size).toBe(3)
})

test('a revoked owner rejects a pending PNG before the clipboard consumes it', async () => {
  let resolveSource!: (source: string) => void, allowed = true
  const source = new Promise<string>(resolve => { resolveSource = resolve })
  const write = vi.fn(async (items: TestClipboardItem[]) => { await items[0]!.values['image/png'] })
  vi.stubGlobal('ClipboardItem', TestClipboardItem); vi.stubGlobal('navigator', { clipboard: { write } })
  const result = writeSheetScreenshotClipboard(source, () => allowed), rejection = expect(result).rejects.toMatchObject({ code: 'SHEET_PRINT_STALE' })
  allowed = false; resolveSource('data:image/png;base64,AQID')
  await rejection
})
