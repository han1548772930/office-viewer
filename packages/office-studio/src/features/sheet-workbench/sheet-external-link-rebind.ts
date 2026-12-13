import type { WorkbookModel } from '../../domain/model.ts'
import { normalizeWorkbookExternalLinks, workbookExternalLinkTarget, WORKBOOK_EXTERNAL_LINK_LIMIT,
  type WorkbookExternalLink, type WorkbookExternalLinks } from '../../domain/sheet-external-links.ts'
import { canNativeWorkbookStructure } from '../sheet-protection/workbook-native-capabilities.ts'

/** Native external-reference numbers belong to their workbook. Cell and chart
 * copies share this catalog binding; a matching destination number alone never
 * identifies the source. No address is fetched while preparing the catalog. */
export function rebindExternalWorkbookLinks(destination: WorkbookModel, required: Iterable<number>,
  available: ReadonlyMap<number, WorkbookExternalLink>, sameWorkbook: boolean, reserveCatalog?: (catalog: WorkbookExternalLinks) => void): {
    slots: Map<number, number | null>; catalog: WorkbookExternalLinks | undefined
  } {
  const current = destination.externalLinks, slots = new Map<number, number | null>(), links = [...current?.links ?? []]
  const address = (link: WorkbookExternalLink) => link.opaqueXml === undefined ? workbookExternalLinkTarget(link) : undefined
  const identity = (link: WorkbookExternalLink) => JSON.stringify([link.relationshipId, link.relationships,
    link.sheetNames, link.definedNames, link.sheets, link.tables])
  const byAddress = new Map<string, number[]>()
  for (const [index, link] of links.entries()) {
    const target = address(link)
    if (target === undefined) continue
    const matches = byAddress.get(target) ?? []
    matches.push(index + 1); byAddress.set(target, matches)
  }
  for (const slot of required) {
    const link = available.get(slot), target = link && address(link)
    if (!link || target === undefined) { slots.set(slot, null); continue }
    const candidates = byAddress.get(target) ?? []
    // Refresh changes the receipt while retaining identity. Ambiguous source
    // addresses require an exact receipt; removed same-workbook links stay removed.
    if (sameWorkbook && candidates.length === 1) { slots.set(slot, candidates[0]!); continue }
    const key = identity(link), matches = candidates.filter(candidate => identity(links[candidate - 1]!) === key)
    if (matches.length === 1 || !sameWorkbook && matches.length) { slots.set(slot, matches[0]!); continue }
    if (sameWorkbook) { slots.set(slot, null); continue }
    if (!canNativeWorkbookStructure(destination)) throw new Error('工作簿结构已保护，不能粘贴需要新外部链接的公式。')
    if (links.length >= WORKBOOK_EXTERNAL_LINK_LIMIT) throw new RangeError('工作簿外部链接数量超出容量。')
    links.push(link); slots.set(slot, links.length); byAddress.set(target, [...candidates, links.length])
  }
  if (links.length === (current?.links.length ?? 0)) return { slots, catalog: current }
  const catalog = { ...current, links }
  reserveCatalog?.(catalog)
  return { slots, catalog: normalizeWorkbookExternalLinks(catalog) }
}
