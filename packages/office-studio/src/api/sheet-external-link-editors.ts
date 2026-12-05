import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'

interface ExternalLinkEditor { open(): boolean; close(): void }
const instances = new WeakMap<OfficeStudio, Map<string, ExternalLinkEditor[]>>()
const startupSeen = new WeakMap<OfficeStudio, Set<string>>()

export function workbookExternalLinkStartupSeen(studio: OfficeStudio, unitId: string): boolean {
  return startupSeen.get(studio)?.has(unitId) ?? false
}
export function markWorkbookExternalLinkStartupSeen(studio: OfficeStudio, unitId: string): void {
  const seen = startupSeen.get(studio) ?? new Set<string>()
  seen.add(unitId); startupSeen.set(studio, seen)
}
export function forgetWorkbookExternalLinkStartup(studio: OfficeStudio, unitId: string): void {
  startupSeen.get(studio)?.delete(unitId)
}

export function registerExternalLinkEditor(studio: OfficeStudio, unitId: string, editor: ExternalLinkEditor): Disposable {
  const owners = instances.get(studio) ?? new Map<string, ExternalLinkEditor[]>()
  instances.set(studio, owners)
  const stack = owners.get(unitId) ?? []
  owners.set(unitId, stack); stack.push(editor)
  return { dispose() {
    const index = stack.indexOf(editor)
    if (index < 0) return
    stack.splice(index, 1)
    if (!stack.length) owners.delete(unitId)
    editor.close()
  } }
}

export function openExternalLinkEditor(studio: OfficeStudio, unitId: string): boolean {
  return instances.get(studio)?.get(unitId)?.at(-1)?.open() ?? false
}

export function releaseExternalLinkEditors(studio: OfficeStudio): void {
  const owners = instances.get(studio)
  instances.delete(studio)
  startupSeen.delete(studio)
  for (const stack of owners?.values() ?? []) for (const editor of stack.splice(0)) editor.close()
}
