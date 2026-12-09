import type { PdfAnnotation } from './pdf-annotation-model.ts'

export interface PdfPanelAnnotation extends PdfAnnotation { readonly pageId: string; readonly pageNumber: number }
export interface PdfCommentThread { readonly key: string; readonly root: PdfPanelAnnotation; readonly replies: readonly PdfPanelAnnotation[] }

/** Keeps replies with their root across filtering and pagination, scoped by page. */
export function pdfCommentThreads(annotations: readonly PdfPanelAnnotation[]): readonly PdfCommentThread[] {
  const key = (item: PdfPanelAnnotation, id = item.id) => JSON.stringify([item.pageId, id])
  const byId = new Map(annotations.map(item => [key(item), item]))
  const roots = new Map<string, string>(), groups = new Map<string, { key: string; root: PdfPanelAnnotation; replies: PdfPanelAnnotation[] }>()
  for (const annotation of annotations) {
    let item = annotation
    const path: string[] = [], seen = new Set<string>()
    while (!roots.has(key(item)) && item.parentId && byId.has(key(item, item.parentId))) {
      if (seen.has(key(item))) break
      seen.add(key(item)); path.push(key(item))
      item = byId.get(key(item, item.parentId))!
    }
    const rootKey = roots.get(key(item)) ?? key(item), root = byId.get(rootKey)!
    roots.set(key(item), rootKey)
    for (const id of path) roots.set(id, rootKey)
    const thread = groups.get(rootKey) ?? { key: rootKey, root, replies: [] }
    if (annotation !== root) thread.replies.push(annotation)
    groups.set(rootKey, thread)
  }
  const threads = Array.from(groups.values())
  return [...threads.filter(thread => !thread.root.resolved), ...threads.filter(thread => thread.root.resolved)]
}
