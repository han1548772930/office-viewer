import { defineStore } from 'pinia'
import { shallowRef } from 'vue'
import type { DocumentImage } from '../model/document-model'
import { addDocumentSignatureLibraryImage, readDocumentSignatureLibrary, type DocumentSignatureLibrarySnapshot } from '../services/document-signature-library'

export interface DocumentSignatureLibraryStorage { getItem(key: string): string | null; setItem(key: string, value: string): void; removeItem(key: string): void }
export const documentSignatureLibraryKey = (userId: string): string => `office-studio.document.signatures.v1:${encodeURIComponent(userId)}`

/** Reactive personal preferences belong to the application's Pinia owner.
 * Read current storage before writes so another instance's recent choice is
 * retained. User IDs partition the library; no artwork enters another user's
 * in-memory view, document metadata, history or synchronization snapshot. */
export const useDocumentSignatureLibraryStore = defineStore('document-signature-library', () => {
  const libraries = shallowRef<Record<string, DocumentSignatureLibrarySnapshot>>({})
  function publish(userId: string, snapshot: DocumentSignatureLibrarySnapshot): void {
    const retained = Object.entries(libraries.value).filter(([id]) => id !== userId).slice(-3)
    libraries.value = Object.fromEntries([...retained, [userId, snapshot]])
  }
  function storage(target?: DocumentSignatureLibraryStorage): DocumentSignatureLibraryStorage {
    const value = target ?? (typeof window !== 'undefined' ? window.localStorage : undefined)
    if (!value) throw new Error('此环境无法保存签名图库。')
    return value
  }
  function read(userId: string, target?: DocumentSignatureLibraryStorage): DocumentSignatureLibrarySnapshot {
    if (!userId?.trim() || userId.length > 1024) throw new TypeError('签名图库用户标识无效。')
    try {
      const snapshot = readDocumentSignatureLibrary(storage(target).getItem(documentSignatureLibraryKey(userId)))
      publish(userId, snapshot)
      return snapshot
    } catch (reason) { publish(userId, { version: 1, images: [] }); throw reason }
  }
  function save(userId: string, image: DocumentImage, target?: DocumentSignatureLibraryStorage): void {
    const adapter = storage(target), next = addDocumentSignatureLibraryImage(read(userId, adapter), image)
    adapter.setItem(documentSignatureLibraryKey(userId), JSON.stringify(next))
    publish(userId, next)
  }
  function remove(userId: string, source: string, target?: DocumentSignatureLibraryStorage): void {
    const adapter = storage(target), current = read(userId, adapter)
    const next: DocumentSignatureLibrarySnapshot = { version: 1, images: current.images.filter(image => image.src !== source) }
    if (next.images.length) adapter.setItem(documentSignatureLibraryKey(userId), JSON.stringify(next))
    else adapter.removeItem(documentSignatureLibraryKey(userId))
    publish(userId, next)
  }
  function images(userId: string): readonly DocumentImage[] { return libraries.value[userId]?.images ?? [] }
  return { libraries, read, save, remove, images }
})
export type DocumentSignatureLibraryStore = ReturnType<typeof useDocumentSignatureLibraryStore>
