import { assertSheetClipboardBytes, assertSheetClipboardSnapshot } from './sheet-clipboard-data.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import { assertSheetRangeWork } from './sheet-range-execution.ts'

/** These bounds protect the external JSON decoder, independently of measured task thresholds. */
const MAX_JSON_DEPTH = 128
const MAX_JSON_VALUES = 4_000_000

function assertPortableSnapshot(value: unknown): asserts value is SheetClipboardSnapshot {
  const pending: Array<{ value: unknown; depth: number }> = [{ value, depth: 0 }]
  let visited = 0
  while (pending.length) {
    const current = pending.pop()!
    assertSheetRangeWork(++visited, MAX_JSON_VALUES, '剪贴板作者数据超出结构预算。')
    if (current.depth > MAX_JSON_DEPTH) throw new RangeError('剪贴板作者数据超过最大嵌套深度。')
    if (typeof current.value === 'number' && !Number.isFinite(current.value)) throw new TypeError('剪贴板作者数据包含非有限数值。')
    if (current.value !== null && typeof current.value === 'object') {
      for (const child of Object.values(current.value)) pending.push({ value: child, depth: current.depth + 1 })
    }
  }
  // The existing complete snapshot validator checks required fields, cells, coordinates,
  // source location, style region, media geometry and all resource bindings before use.
  const snapshot = value as SheetClipboardSnapshot
  assertSheetClipboardSnapshot(snapshot)
  for (const cell of Object.values(snapshot.cells)) {
    if (cell.richText != null && (!Array.isArray(cell.richText) || cell.richText.some(run => !run || typeof run !== 'object'
      || Array.isArray(run) || typeof run.text !== 'string'))) throw new TypeError('剪贴板富文本运行无效。')
    if (cell.hyperlink != null && typeof cell.hyperlink !== 'string') throw new TypeError('剪贴板单元格链接无效。')
  }
}

/** HTML and plain text remain interoperable; this additional attribute preserves our author data across editor instances. */
export function serializePortableSheetClipboard(snapshot: SheetClipboardSnapshot): string {
  const { externalFormulaLinks: _instanceOnly, portable: _decoded, ...portable } = snapshot
  assertPortableSnapshot(portable)
  const serialized = JSON.stringify(portable)
  assertSheetClipboardBytes(serialized)
  return serialized
}

export function parsePortableSheetClipboard(serialized: string, clipboardId: string | null): SheetClipboardSnapshot {
  assertSheetClipboardBytes(serialized)
  let parsed: unknown
  try { parsed = JSON.parse(serialized) }
  catch (error) { throw new TypeError('剪贴板作者数据无法读取。', { cause: error }) }
  // Link paths and caches may only come from a real copy owned by this application instance.
  if (parsed && typeof parsed === 'object' && Object.hasOwn(parsed, 'externalFormulaLinks')) delete (parsed as Partial<SheetClipboardSnapshot>).externalFormulaLinks
  assertPortableSnapshot(parsed)
  if (clipboardId === null || parsed.id !== clipboardId) throw new TypeError('剪贴板标识与作者数据不一致。')
  // JSON.parse created an independent owner; no live store or source document is retained.
  return { ...parsed, portable: true }
}
