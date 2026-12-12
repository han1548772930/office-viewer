export type PdfElementLayer = 'content' | 'annotation'
export interface PdfElementSlot { readonly layer: PdfElementLayer; readonly id: string }
type Entry = { readonly id: string }

// Keep IDs in the existing layer collections. A stack only describes how to
// merge them, so duplicate names across collections remain unambiguous.
export function validPdfElementStack(stack: unknown, content: number, annotations: number): stack is string {
  if (typeof stack !== 'string' || stack.length !== content + annotations || /[^CA]/.test(stack)) return false
  let count = 0
  for (const slot of stack) if (slot === 'C') count++
  return count === content
}

export function pdfElementSlots(stack: string | undefined, content: readonly Entry[], annotations: readonly Entry[]): PdfElementSlot[] {
  const pattern = validPdfElementStack(stack, content.length, annotations.length)
    ? stack : 'C'.repeat(content.length) + 'A'.repeat(annotations.length)
  let c = 0, a = 0
  return Array.from(pattern, slot => slot === 'C' ? { layer: 'content', id: content[c++]!.id }
    : { layer: 'annotation', id: annotations[a++]!.id })
}

export function pdfElementStack(slots: readonly PdfElementSlot[]): string | undefined {
  const stack = slots.map(slot => slot.layer === 'content' ? 'C' : 'A').join('')
  return stack.includes('AC') ? stack : undefined
}

interface LayerSnapshot {
  readonly elementStack?: string
  readonly content: readonly Entry[]
  readonly annotation: readonly Entry[]
}

/** A single-layer insertion or deletion (including its inverse in history)
 * must preserve the entire interleaving of all surviving identities. */
export function pdfStackProjectionOwner(before: LayerSnapshot, after: LayerSnapshot): PdfElementLayer | undefined {
  const deltaC = after.content.length - before.content.length
  const deltaA = after.annotation.length - before.annotation.length
  if (!!deltaC === !!deltaA) return undefined
  for (const state of [before, after]) {
    if (state.elementStack !== undefined && !validPdfElementStack(state.elementStack, state.content.length, state.annotation.length)) return undefined
    for (const entries of [state.content, state.annotation]) {
      if (entries.some(entry => !entry.id) || new Set(entries.map(entry => entry.id)).size !== entries.length) return undefined
    }
  }
  const owner = deltaC ? 'content' : 'annotation'
  const [short, long] = deltaC + deltaA > 0 ? [before, after] : [after, before]
  const retained = new Set(short[owner].map(item => item.id))
  const slots = pdfElementSlots(short.elementStack, short.content, short.annotation)
  let cursor = 0
  for (const { layer, id } of pdfElementSlots(long.elementStack, long.content, long.annotation)) {
    if (layer === owner && !retained.has(id)) continue
    const next = slots[cursor++]
    if (!next || layer !== next.layer || id !== next.id) return undefined
  }
  return cursor === slots.length ? owner : undefined
}

/** Delete the corresponding slots, keeping peers in place. Insert before the
 * next same-layer sibling, or at the front if the new element is appended. */
export function projectPdfElementStack(previous: readonly PdfElementSlot[], content: readonly Entry[], annotations: readonly Entry[]): string | undefined {
  const next = { content: new Map(content.map(({ id }, i) => [id, i])), annotation: new Map(annotations.map(({ id }, i) => [id, i])) }
  const retained = previous.filter(({ layer, id }) => next[layer].has(id))
  const result: PdfElementSlot[] = []
  const cursor = { content: 0, annotation: 0 }
  const present = { content: new Set<string>(), annotation: new Set<string>() }
  for (const { layer, id } of retained) present[layer].add(id)
  for (const item of retained) {
    const { layer } = item, list = layer === 'content' ? content : annotations
    while (cursor[layer] < list.length && !present[layer].has(list[cursor[layer]]!.id)) {
      result.push({ layer, id: list[cursor[layer]++]!.id })
    }
    cursor[layer]++
    result.push(item)
  }
  for (const layer of ['content', 'annotation'] as const) {
    const list = layer === 'content' ? content : annotations
    for (const { id } of list.slice(cursor[layer])) result.push({ layer, id })
  }
  return pdfElementStack(result)
}

/** Compare only the two hits returned by the geometry-specific hit tests.
 * Use the original arrays so hidden peers still occupy their saved slots. */
export function pdfAnnotationAboveContent(stack: string, objects: readonly Entry[], annotations: readonly Entry[],
  object: Entry, annotation: Entry): boolean {
  if (!validPdfElementStack(stack, objects.length, annotations.length)) return true
  let c = objects.findIndex(item => item.id === object.id)
  let a = annotations.findIndex(item => item.id === annotation.id)
  if (c < 0 || a < 0) return a >= 0
  for (const slot of stack) {
    if (slot === 'C' && c-- === 0) return true
    if (slot === 'A' && a-- === 0) return false
  }
  return true
}
