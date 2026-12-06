import { defineStore } from 'pinia'
import { ref } from 'vue'
import type { ImportedOfficeModel } from '../parser/contracts'
import type { ParserDiagnostic } from '../domain/model'
import { ParserError, createOfficeParserClient, type OfficeParserClient } from '../services/wasmAdapter'
import { openDocumentSnapshotFile } from '../features/document/services/document-snapshot-preparation'
import { normalizeDocument } from '../features/document/model/document-model'

export const useParserStore = defineStore('parse-task', () => {
  const status = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
  const message = ref('')
  const diagnostics = ref<ParserDiagnostic[]>([])
  let controller: AbortController | undefined
  let generation = 0
  let parserFactory: () => OfficeParserClient = createOfficeParserClient, factoryOwner: symbol | undefined
  let snapshotWorkerFactory: (() => Worker) | undefined
  const snapshotOwner = {}
  function bindParserFactory(factory: () => OfficeParserClient, snapshotFactory?: () => Worker): () => void {
    if (typeof factory !== 'function') throw new TypeError('解析器工厂无效。')
    if (controller) cancel()
    const owner = Symbol('parser-store'); factoryOwner = owner; parserFactory = factory; snapshotWorkerFactory = snapshotFactory
    return () => { if (factoryOwner === owner) { cancel(); factoryOwner = undefined; parserFactory = createOfficeParserClient; snapshotWorkerFactory = undefined } }
  }
  async function parse(file: File): Promise<ImportedOfficeModel | undefined> {
    controller?.abort()
    const token = ++generation
    const task = new AbortController()
    controller = task
    status.value = 'loading'
    message.value = '正在读取 '+file.name
    diagnostics.value = []
    try {
      const options = { signal: task.signal, current: () => token === generation, isCurrent: () => token === generation, onProgress: (progress: { message: string }) => {
        if (token === generation) message.value = progress.message
      } }
      let result: ImportedOfficeModel
      if (file.name.toLowerCase().endsWith('.office.json')) {
        const prepared = await openDocumentSnapshotFile(file, { ...options, owner: snapshotOwner, workerFactory: snapshotWorkerFactory })
        result = { kind: 'document', model: normalizeDocument(prepared.model), format: 'office-document-snapshot', fileName: file.name,
          size: file.size, parserVersion: 'internal-snapshot-v1', diagnostics: [], stats: { migratedSections: prepared.migratedSections },
          capabilities: ['internal-document-snapshot', 'native-section-geometry'], task: prepared.task }
      } else {
        const client = parserFactory()
        try { result = await client.parse(file, options) } finally { client.dispose() }
      }
      if (token !== generation) return
      status.value = 'ready'
      message.value = '解析完成'
      diagnostics.value = result.diagnostics
      return result
    } catch (error: unknown) {
      if (token !== generation) return
      if (error instanceof DOMException && error.name === 'AbortError' || error instanceof ParserError && (error.code === 'CANCELLED' || error.code === 'SUPERSEDED')) {
        status.value = 'idle'
        message.value = '已取消'
        return
      }
      status.value = 'error'
      message.value = error instanceof Error ? error.message : '文件解析失败'
      diagnostics.value = error instanceof ParserError ? error.diagnostics : []
      throw error
    } finally { if (token === generation) controller = undefined }
  }
  function cancel(): void {
    generation++
    controller?.abort()
    controller = undefined
    status.value = 'idle'
    message.value = '已取消'
  }
  return { status, message, diagnostics, parse, cancel, bindParserFactory }
})
