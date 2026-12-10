/** Transient tree expansion never becomes a PDF bookmark edit. */
interface Bookmark { id: string; parentId: string | null; expanded: boolean }
export function pdfOutlineAncestors(nodes: ReadonlyMap<string, Bookmark>, id?: string): string[] {
  const path: string[] = [], visited = new Set([id])
  let parent = id && nodes.get(id)?.parentId
  while (parent && nodes.has(parent) && !visited.has(parent)) {
    path.push(parent); visited.add(parent); parent = nodes.get(parent)?.parentId
  }
  return path
}

export function pdfOutlineExpanded(entries: readonly Bookmark[], overrides: ReadonlyMap<string, boolean>): string[] {
  return entries.filter(entry => overrides.get(entry.id) ?? entry.expanded).map(entry => entry.id)
}
