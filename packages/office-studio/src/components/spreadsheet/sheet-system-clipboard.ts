import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { sheetImageClipboardPngBlob, type SheetImageClipboardEncodingOptions } from '../../features/sheet-images/sheet-image-system-clipboard.ts'

export interface SheetSystemClipboardContent {
  text?: string
  html?: string
  files?: readonly File[]
}

export interface SheetSystemClipboard {
  /** Optional adapter-specific probe. Merely having a clipboard object does not establish a reader. */
  canRead?(): boolean
  read(): Promise<SheetSystemClipboardContent | undefined>
  write(content: { plain: string; html: string; image?: SheetImageResource }, options?: SheetImageClipboardEncodingOptions): Promise<boolean>
  /** Keep native user activation while Worker-generated text/HTML is pending. */
  writePending?(content: Promise<{ plain: string; html: string }>, options?: SheetImageClipboardEncodingOptions): Promise<boolean>
}

/** Browser I/O stays outside the model planner. Undefined means no reader, rather than an empty clipboard. */
export const sheetSystemClipboard: SheetSystemClipboard = {
  async writePending(content, options = {}) {
    // A browser may reject write() before consuming either MIME promise. Keep
    // both promises observed while preserving their rejection for ClipboardItem.
    void content.catch(() => {})
    const current = () => !options.signal?.aborted && options.current?.() !== false
    const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard
    if (!current()) return false
    if (typeof clipboard?.write === 'function' && typeof ClipboardItem !== 'undefined') {
      const blob = (type: 'text/plain' | 'text/html') => content.then(value => {
        if (!current()) throw new DOMException('剪贴板任务已取消。', 'AbortError')
        return new Blob([type === 'text/plain' ? value.plain : value.html], { type })
      })
      const plain = blob('text/plain'), html = blob('text/html')
      void plain.catch(() => {}); void html.catch(() => {})
      try {
        await clipboard.write([new ClipboardItem({ 'text/plain': plain, 'text/html': html })])
        return current()
      } catch (error) {
        if (!current()) return false
        if (typeof clipboard.writeText !== 'function') throw error
        const value = await content
        if (!current()) return false
        await clipboard.writeText(value.plain)
        return current()
      }
    }
    const value = await content
    return current() ? sheetSystemClipboard.write(value, options) : false
  },
  canRead() {
    const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard
    return typeof clipboard?.read === 'function' || typeof clipboard?.readText === 'function'
  },
  async read() {
    const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard
    if (typeof clipboard?.read === 'function') {
      try {
        const items = await clipboard.read()
        const item = items.find(candidate => candidate.types.includes('text/plain') || candidate.types.includes('text/html'))
        // An actual empty/media-only clipboard must not silently paste an older internal cache.
        if (!item) {
          const files: File[] = []
          for (const candidate of items) {
            const mimeType = candidate.types.find(type => type.startsWith('image/'))
            if (mimeType) files.push(new File([await candidate.getType(mimeType)], `clipboard-image-${files.length + 1}`, { type: mimeType }))
          }
          return { text: '', html: '', ...(files.length ? { files } : {}) }
        }
        const [text, html] = await Promise.all([
          item.types.includes('text/plain') ? item.getType('text/plain').then(blob => blob.text()) : undefined,
          item.types.includes('text/html') ? item.getType('text/html').then(blob => blob.text()) : undefined,
        ])
        const files: File[] = []
        if (!text && !html) for (const candidate of items) {
          const mimeType = candidate.types.find(type => type.startsWith('image/'))
          if (mimeType) files.push(new File([await candidate.getType(mimeType)], `clipboard-image-${files.length + 1}`, { type: mimeType }))
        }
        return { ...(text === undefined ? {} : { text }), ...(html === undefined ? {} : { html }), ...(files.length ? { files } : {}) }
      } catch (error) {
        if (typeof clipboard.readText !== 'function') throw error
      }
    }
    if (typeof clipboard?.readText === 'function') return { text: await clipboard.readText() }
    return undefined
  },
  async write(content, options = {}) {
    const current = () => !options.signal?.aborted && options.current?.() !== false
    if (!current()) return false
    const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard
    if (typeof clipboard?.write === 'function' && typeof ClipboardItem !== 'undefined') {
      try {
        await clipboard.write([new ClipboardItem({
          'text/plain': new Blob([content.plain], { type: 'text/plain' }),
          'text/html': new Blob([content.html], { type: 'text/html' }),
          ...(content.image ? { 'image/png': sheetImageClipboardPngBlob(content.image, options) } : {}),
        })])
        return current()
      } catch (error) {
        if (!current()) return false
        if (typeof clipboard.writeText !== 'function') throw error
      }
    }
    if (current() && typeof clipboard?.writeText === 'function') { await clipboard.writeText(content.plain); return current() }
    return false
  },
}

export function sheetSystemClipboardAvailable(adapter: SheetSystemClipboard = sheetSystemClipboard): boolean {
  return typeof adapter.read === 'function' && (adapter.canRead === undefined || typeof adapter.canRead === 'function' && adapter.canRead())
}
