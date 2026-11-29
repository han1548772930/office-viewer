import { defineStore } from 'pinia'
import { shallowRef } from 'vue'
import type { DocumentSearchScope } from '../services/document-content-search'

export interface DocumentSearchPreferences {
  open: boolean
  query: string
  replacement: string
  caseSensitive: boolean
  wholeWord: boolean
  inSelection: boolean
  scope: DocumentSearchScope
}

export function createDocumentSearchPreferences(): DocumentSearchPreferences {
  return { open: false, query: '', replacement: '', caseSensitive: false, wholeWord: false, inSelection: false, scope: 'current' }
}

/** Search text and panel preferences are application state, outside authoring
 * snapshots and content undo. Each document retains its independent query. */
export const useDocumentSearchStore = defineStore('document-search', () => {
  const documents = shallowRef<Readonly<Record<string, DocumentSearchPreferences>>>({})
  function read(unitId: string): DocumentSearchPreferences { return documents.value[unitId] ?? createDocumentSearchPreferences() }
  function update(unitId: string, patch: Partial<DocumentSearchPreferences>): void {
    documents.value = { ...documents.value, [unitId]: { ...read(unitId), ...patch } }
  }
  function release(unitId: string): void {
    const next = { ...documents.value }; delete next[unitId]; documents.value = next
  }
  return { documents, read, update, release }
})
