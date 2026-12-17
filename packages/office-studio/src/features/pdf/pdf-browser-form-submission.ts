import { PdfFieldValueKind } from './pdf-kinds.ts'
import { normalizedPdfFormSubmitTarget, pdfFormSubmissionMessage, validPdfFdfName, type PdfFormSubmissionField, type PdfFormSubmissionService } from './pdf-form-submission.ts'

interface FormNode {
  children: Map<string, FormNode>
  fields: PdfFormSubmissionField[]
}

function xmlText(value: string): string {
  return value.replace(/[&<>"'\r\n\t]/gu, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;', '\r': '&#13;', '\n': '&#10;', '\t': '&#9;',
  })[character]!)
}

function fieldTree(fields: readonly PdfFormSubmissionField[]): FormNode {
  const root: FormNode = { children: new Map(), fields: [] }
  for (const field of fields) {
    let level = root
    for (const part of (field.mappingName ?? field.name).split('.')) {
      let child = level.children.get(part)
      if (!child) {
        child = { children: new Map(), fields: [] }
        level.children.set(part, child)
      }
      level = child
    }
    level.fields.push(field)
  }
  return root
}

function xfdf(fields: readonly PdfFormSubmissionField[]): string {
  const output = ['<?xml version="1.0" encoding="UTF-8"?>', '<xfdf xmlns="http://ns.adobe.com/xfdf/" xml:space="preserve"><fields>']
  function appendFields(parent: FormNode): void {
    for (const [name, field] of parent.children) {
      output.push('<field name="' + xmlText(name) + '">')
      for (const entry of field.fields) for (const value of entry.values) output.push('<value>' + xmlText(value) + '</value>')
      appendFields(field)
      output.push('</field>')
    }
  }
  appendFields(fieldTree(fields))
  output.push('</fields></xfdf>')
  return output.join('')
}

function fdfText(value: string): string {
  let encoded = '<FEFF'
  for (let index = 0; index < value.length; index++) encoded += value.charCodeAt(index).toString(16).padStart(4, '0')
  return encoded + '>'
}

function fdfFieldValues(field: PdfFormSubmissionField): string[] {
  if (field.fdfName !== undefined) {
    if (!validPdfFdfName(field.fdfName) || field.value.kind !== PdfFieldValueKind.BUTTON || field.values.length !== 1) {
      throw new TypeError(pdfFormSubmissionMessage('invalidValue'))
    }
    return ['/' + field.fdfName]
  }
  return field.values.map(fdfText)
}

function fdf(fields: readonly PdfFormSubmissionField[]): string {
  // The FDF wire format uses a single catalog object and a trailer.
  const output = ['%FDF-1.2\n1 0 obj\n<< /FDF << /Fields [']
  function appendFields(parent: FormNode): void {
    for (const [name, node] of parent.children) {
      output.push('<< /T ', fdfText(name))
      const values = node.fields.flatMap(fdfFieldValues)
      if (values.length) output.push(' /V ', values.length === 1 ? values[0]! : '[' + values.join(' ') + ']')
      if (node.children.size) {
        output.push(' /Kids [')
        appendFields(node)
        output.push(']')
      }
      output.push(' >>\n')
    }
  }
  appendFields(fieldTree(fields))
  output.push('] >> >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n')
  return output.join('')
}

function encodedFields(fields: readonly PdfFormSubmissionField[]): URLSearchParams {
  const params = new URLSearchParams()
  const lineEndings = (value: string) => value.replace(/\r\n|\r|\n/gu, '\r\n')
  for (const field of fields) {
    const name = lineEndings(field.mappingName ?? field.name)
    for (const value of field.values.length ? field.values : ['']) params.append(name, lineEndings(value))
  }
  return params
}

/** Ordinary Web transport. It runs only after a host's explicit submit command. */
export function createBrowserPdfFormSubmissionService(fetcher: typeof fetch = (...args) => globalThis.fetch(...args)): PdfFormSubmissionService {
  const inFlight = new Set<string>()
  return {
    formats: Object.freeze(['urlEncoded', 'xfdf', 'fdf', 'pdf']),
    async submit(request, options) {
      const address = normalizedPdfFormSubmitTarget(request.target)
      if (!address) throw new TypeError(pdfFormSubmissionMessage('invalidTarget'))
      options?.signal?.throwIfAborted()
      const target = new URL(address)
      const key = JSON.stringify([options?.unitId ?? address, request.actionId])
      if (inFlight.has(key)) throw new Error('此 PDF 表单已在提交。')
      inFlight.add(key)
      try {
        const init: RequestInit = { method: request.method, signal: options?.signal, credentials: 'omit',
          redirect: 'error', cache: 'no-store', referrerPolicy: 'no-referrer' }
        if (request.format === 'urlEncoded') {
          const params = encodedFields(request.fields)
          if (request.coordinates) {
            const { name, x, y } = request.coordinates
            const prefix = name ? `${name}.` : ''
            params.append(`${prefix}x`, String(x))
            params.append(`${prefix}y`, String(y))
          }
          if (request.method === 'GET') {
            for (const [name, value] of params) target.searchParams.append(name, value)
          } else init.body = params
        } else if (request.method === 'POST' && request.format === 'xfdf') {
          init.body = xfdf(request.fields)
          init.headers = { 'Content-Type': 'application/vnd.adobe.xfdf; charset=UTF-8' }
        } else if (request.method === 'POST' && request.format === 'fdf') {
          init.body = fdf(request.fields)
          init.headers = { 'Content-Type': 'application/vnd.fdf' }
        } else if (request.method === 'POST' && request.format === 'pdf') {
          if (!(request.pdf instanceof Blob) || !request.pdf.size || request.pdf.type !== 'application/pdf') {
            throw new TypeError(pdfFormSubmissionMessage('invalidValue'))
          }
          init.body = request.pdf
          init.headers = { 'Content-Type': 'application/pdf' }
        } else throw new TypeError(pdfFormSubmissionMessage('unsupportedFormat'))
        const response = await fetcher(target, init)
        void response.body?.cancel().catch(() => {})
        if (!response.ok) throw new Error(`PDF 表单提交失败（HTTP ${response.status}）。`)
        return { status: response.status }
      } finally { inFlight.delete(key) }
    },
  }
}
