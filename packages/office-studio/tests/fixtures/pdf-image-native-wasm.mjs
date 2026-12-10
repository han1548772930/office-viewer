// Protocol fixture only. Browser/native-file validation uses the real Rust module.
const memory = new WebAssembly.Memory({ initial: 1 })
export default async function init() { return { memory } }
const calls = () => globalThis.pdfImageNativeWasmCalls
const fault = () => globalThis.pdfImageNativeWasmFault
function transfer(bytes, output) {
  return { inputCopies: bytes ? 1 : 0, inputBytes: fault() === 'input' ? 1 : bytes?.byteLength ?? 0,
    outputCopies: output ? 1 : 0, outputBytes: output?.byteLength ?? 0, rustBufferClones: 0,
    controlDtoConversions: 3, jsonConversions: 0 }
}
export async function inspect_native_pdf_image(context, bytes, format) {
  calls().push({ type: 'inspectImage', format, bytes: Array.from(bytes) })
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return { context, width: fault() === 'dimensions' ? 3 : view.getUint32(16), height: view.getUint32(20),
    transfer: transfer(bytes) }
}
export async function write_native_pdf(context, source, plan, packed, manifest) {
  calls().push({ type: 'write', plan, packed: Array.from(packed), manifest })
  const bytes = new Uint8Array([37, 80, 68, 70])
  const copies = transfer(packed, bytes)
  copies.inputCopies += source ? 1 : 0; copies.inputBytes += source?.byteLength ?? 0
  return { context, bytes, transfer: copies }
}
function unexpected() { throw new Error('Unexpected PDF operation in the image protocol fixture.') }
export const layout_native_pdf_content = unexpected
export const inspect_native_pdf = unexpected
export const merge_native_pdf = unexpected
export const copy_native_pdf = unexpected
export const render_native_pdf_page = unexpected
export const search_native_pdf = unexpected
export const read_native_pdf_text = unexpected
export const validate_native_pdf_text_edits = unexpected
