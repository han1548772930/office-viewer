import type { WorkbookNativePrintSource } from './workbookPrintSettings.ts'

export interface NativePrintHeaderRun {
  kind: 'text' | 'field' | 'picture'; text: string; fontFamily: string; fontSize: number
  bold: boolean; italic: boolean; underline: number; strike: boolean; color: string
}
export interface NativePrintHeaderPicture { relationshipId: string; fingerprint: string; width: number; height: number; crop: [number, number, number, number] }
export const nativePrintHeaderSections = ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const
export interface NativePrintHeader {
  version: 1; sourceHeader: string; sourceMargins: string | null; drawingFingerprint: string | null
  differentFirst: boolean; differentOddEven: boolean; scaleWithDoc: boolean; alignWithMargins: boolean
  headerMargin: number; footerMargin: number
  sections: Record<typeof nativePrintHeaderSections[number], NativePrintHeaderRun[][]>
  pictures: Record<string, NativePrintHeaderPicture>
}
const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const finite = (value: unknown, min: number, max: number): value is number => typeof value === 'number' && Number.isFinite(value) && value >= min && value <= max
/** Matches the parser's FNV-1a UTF-8 comparison; this is a freshness check. */
export function printHeaderDrawingFingerprint(source: string): string {
  let low = 0x84222325, high = 0xcbf29ce4
  for (const byte of new TextEncoder().encode(source)) {
    low = (low ^ byte) >>> 0
    high = (Math.imul(high, 0x1b3) + Math.floor(low * 0x1b3 / 0x1_0000_0000) + Math.imul(low, 0x100)) >>> 0
    low = Math.imul(low, 0x1b3) >>> 0
  }
  return high.toString(16).padStart(8, '0') + low.toString(16).padStart(8, '0')
}
/** A stale/unsupported projection never clears the retained native diagnostic. */
export function readNativePrintHeader(value: unknown, native: WorkbookNativePrintSource): NativePrintHeader | undefined {
  if (!record(value) || value.version !== 1 || !record(native.nodes) || typeof value.sourceHeader !== 'string' || value.sourceHeader !== native.nodes.headerFooter
    || value.sourceMargins !== null && typeof value.sourceMargins !== 'string' || value.sourceMargins !== (native.nodes.pageMargins ?? null) || native.headerFooterDrawingml
    || native.headerFooterDrawing && (typeof native.headerFooterDrawing.drawingXml !== 'string' || !Array.isArray(native.headerFooterDrawing.images))
    || value.drawingFingerprint !== (native.headerFooterDrawing ? printHeaderDrawingFingerprint(native.headerFooterDrawing.drawingXml) : null)
    || !['differentFirst', 'differentOddEven', 'scaleWithDoc', 'alignWithMargins'].every(key => typeof value[key] === 'boolean')
    || !finite(value.headerMargin, 0, 100000) || !finite(value.footerMargin, 0, 100000) || !record(value.sections) || !record(value.pictures)
    || Object.keys(value.pictures).length > 18) return undefined
  for (const [slot, picture] of Object.entries(value.pictures)) {
    if (!/^[LCR](?:H|F)(?:EVEN|FIRST)?$/.test(slot) || !record(picture) || !finite(picture.width, 0.001, 100000) || !finite(picture.height, 0.001, 100000)
      || typeof picture.relationshipId !== 'string' || typeof picture.fingerprint !== 'string' || !Array.isArray(picture.crop) || picture.crop.length !== 4
      || ![0, 1, 2, 3].every(index => finite((picture.crop as unknown[])[index], -10, 1 - Number.EPSILON)) || picture.crop[0] + picture.crop[2] >= 1 || picture.crop[1] + picture.crop[3] >= 1) return undefined
    const resource = native.headerFooterDrawing?.images.find(image => image?.relationshipId === picture.relationshipId)
    if (!resource || resource.externalTarget || resource.fingerprint !== picture.fingerprint
      || !['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/webp'].includes(resource.contentType)) return undefined
  }
  let characters = 0, count = 0
  for (const name of nativePrintHeaderSections) {
    const sections = value.sections[name]
    if (!Array.isArray(sections) || sections.length !== 3) return undefined
    for (const [index, runs] of sections.entries()) {
      if (!Array.isArray(runs) || (count += runs.length) > 24576) return undefined
      for (const run of runs) {
        if (!record(run) || typeof run.kind !== 'string' || !['text', 'field', 'picture'].includes(run.kind) || typeof run.text !== 'string'
          || (characters += run.text.length) > 65536 || typeof run.fontFamily !== 'string' || !run.fontFamily || run.fontFamily.length > 256
          || !finite(run.fontSize, 1, 546) || !['bold', 'italic', 'strike'].every(key => typeof run[key] === 'boolean')
          || typeof run.underline !== 'number' || ![0, 1, 2].includes(run.underline) || typeof run.color !== 'string' || !/^#[0-9a-f]{6}$/i.test(run.color)
          || run.kind === 'field' && !/^[PNFADT]$/.test(run.text)) return undefined
        const suffix = name.endsWith('Header') ? 'H' : 'F', variant = name.startsWith('first') ? 'FIRST' : name.startsWith('even') ? 'EVEN' : ''
        if (run.kind === 'picture' && !value.pictures[`${['L', 'C', 'R'][index]}${suffix}${variant}`]) return undefined
      }
    }
  }
  return value as unknown as NativePrintHeader
}
