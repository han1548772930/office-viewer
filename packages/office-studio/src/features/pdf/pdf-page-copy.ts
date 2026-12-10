import type { NativePdfTaskOptions } from './pdf-native-client.ts'
import { assertPdfControlData } from './pdf-control-data.ts'
import { createWasmTaskControl } from '../../platform/wasm/task-protocol.ts'

export interface PdfCopyPageOutcome {
  readonly pageId: string
  readonly warnings: readonly string[]
}

/** Stable parameters for `pdf.command.copy-page`; omitted options use the native task defaults. */
export interface PdfCopyPageCommandParams {
  readonly unitId: string
  readonly pageId: string
  readonly options?: NativePdfTaskOptions
}

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length) throw new TypeError('Invalid PDF page-copy parameters.')
  const descriptors = Object.getOwnPropertyDescriptors(value)
  if (Object.values(descriptors).some(field => !field.enumerable || !('value' in field))) {
    throw new TypeError('PDF page-copy parameters cannot contain accessors or hidden fields.')
  }
  return Object.fromEntries(Object.entries(descriptors).map(([key, field]) => [key, field.value]))
}

function parts(input: unknown) {
  const value = record(input)
  const { unitId, pageId } = value
  if (Object.keys(value).some(key => !['unitId', 'pageId', 'options'].includes(key))
    || typeof unitId !== 'string' || !unitId.trim() || unitId.length > 256
    || typeof pageId !== 'string' || !pageId.trim() || pageId.length > 256) throw new TypeError('Invalid PDF page-copy target.')
  const options = value.options === undefined ? {} : record(value.options)
  if (Object.keys(options).some(key => !['signal', 'budget', 'onMetrics'].includes(key))
    || options.signal !== undefined && !(options.signal instanceof AbortSignal)
    || options.onMetrics !== undefined && typeof options.onMetrics !== 'function') throw new TypeError('Invalid PDF page-copy options.')
  const budgetInput = options.budget === undefined ? undefined : record(options.budget)
  assertPdfControlData(budgetInput)
  const budget = createWasmTaskControl('export', 'pdf-copy-validation', unitId, 0,
    budgetInput as NativePdfTaskOptions['budget']).budget
  return { unitId, pageId, originalOptions: value.options, signal: options.signal, onMetrics: options.onMetrics,
    budgetSignature: JSON.stringify(budget),
    options: Object.freeze({ budget: Object.freeze(budget),
      ...(options.signal === undefined ? {} : { signal: options.signal as AbortSignal }),
      ...(options.onMetrics === undefined ? {} : { onMetrics: options.onMetrics as NativePdfTaskOptions['onMetrics'] }),
    }) }
}

/** Preserve the original public request across Before callbacks and native work. */
export function pdfPageCopyCommandParts(input: unknown) {
  const initial = parts(input)
  return { unitId: initial.unitId, pageId: initial.pageId, options: initial.options, assertCurrent() {
    const current = parts(input)
    if (current.unitId !== initial.unitId || current.pageId !== initial.pageId || current.originalOptions !== initial.originalOptions
      || current.signal !== initial.signal || current.onMetrics !== initial.onMetrics || current.budgetSignature !== initial.budgetSignature) {
      throw new DOMException('PDF page-copy request changed.', 'AbortError')
    }
    initial.options.signal?.throwIfAborted()
  } }
}
