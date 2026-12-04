import { sheetSingleByteEncodings, sheetTextEncodingAliases } from './sheet-text-encoding-catalog.ts'

export interface SheetTextDecoder { decode(bytes: Uint8Array, options?: { stream?: boolean }): string }
const invalid = () => new TypeError('文本包含当前编码下无效或不完整的字符。')

/** BOM order matters: UTF-32LE starts with the same two bytes as UTF-16LE. */
export function detectSheetTextEncoding(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe && bytes[2] === 0 && bytes[3] === 0) return 'utf-32le'
  if (bytes[0] === 0 && bytes[1] === 0 && bytes[2] === 0xfe && bytes[3] === 0xff) return 'utf-32be'
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return 'utf-16le'
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return 'utf-16be'
  return 'utf-8'
}

function utf32(big: boolean): SheetTextDecoder {
  let pending = 0, count = 0, first = true
  return { decode(bytes, options) {
    const blocks: string[] = []; let block = ''
    for (const byte of bytes) {
      pending = big ? pending * 256 + byte : pending + byte * 256 ** count
      if (++count < 4) continue
      const scalar = pending; pending = 0; count = 0
      if (scalar > 0x10ffff || scalar >= 0xd800 && scalar <= 0xdfff) throw invalid()
      if (!first || scalar !== 0xfeff) block += String.fromCodePoint(scalar)
      first = false
      if (block.length >= 8192) { blocks.push(block); block = '' }
    }
    if (!options?.stream && count !== 0) throw invalid()
    blocks.push(block); return blocks.join('')
  } }
}

/** RFC 2152 shifted UTF-16, keeping only one scalar and the trailing base64
 * bits between chunks. Neither an HTML parser nor a permissive replacement
 * decoder is involved, and invalid surrogate pairs are rejected. */
function utf7(): SheetTextDecoder {
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
  let shifted = false, digits = 0, bits = 0, buffer = 0, high = 0, first = true
  return { decode(bytes, options) {
    const blocks: string[] = []; let block = ''
    const emit = (scalar: number) => {
      if (!first || scalar !== 0xfeff) block += String.fromCodePoint(scalar)
      first = false
      if (block.length >= 8192) { blocks.push(block); block = '' }
    }
    const unit = (value: number) => {
      if (high) {
        if (value < 0xdc00 || value > 0xdfff) throw invalid()
        emit(0x10000 + (high - 0xd800) * 1024 + value - 0xdc00); high = 0
      } else if (value >= 0xd800 && value <= 0xdbff) high = value
      else if (value >= 0xdc00 && value <= 0xdfff) throw invalid()
      else emit(value)
    }
    const finish = () => {
      if (digits < 3 || bits > 4 || buffer !== 0 || high) throw invalid()
      shifted = false; digits = bits = buffer = 0
    }
    for (const byte of bytes) {
      if (byte > 127) throw invalid()
      const char = String.fromCharCode(byte)
      if (shifted) {
        const value = alphabet.indexOf(char)
        if (value >= 0) {
          digits++; buffer = buffer * 64 + value; bits += 6
          if (bits >= 16) { bits -= 16; unit(Math.floor(buffer / 2 ** bits)); buffer %= 2 ** bits }
          continue
        }
        if (byte === 45 && digits === 0) { shifted = false; emit(43); continue }
        finish()
        if (byte === 45) continue
      }
      if (byte === 43) shifted = true
      else emit(byte)
    }
    if (!options?.stream && shifted) finish()
    blocks.push(block); return blocks.join('')
  } }
}

/** Keep ISO and OEM pages distinct from WHATWG aliases (ISO-8859-1 must not
 * silently become Windows-1252). Standard browser decoders handle multibyte
 * East Asian pages; all 53 upstream catalog entries have an actual decoder. */
export function createSheetTextDecoder(encoding: string): SheetTextDecoder {
  if (typeof encoding !== 'string' || encoding.length > 128) throw new TypeError('字符编码无效。')
  let name = encoding.trim().toLowerCase()
  name = sheetTextEncodingAliases[name] ?? name
  if (name === 'utf-32' || name === 'utf32' || name === 'utf-32le') return utf32(false)
  if (name === 'utf-32be') return utf32(true)
  if (name === 'utf-7' || name === 'utf7') return utf7()
  const table = sheetSingleByteEncodings[name]
  if (table) return { decode(bytes) {
    const blocks: string[] = []; let block = ''
    for (const byte of bytes) {
      const character = byte < 128 ? String.fromCharCode(byte) : table[byte - 128]!
      if (character === '\uffff') throw invalid()
      block += character
      if (block.length >= 8192) { blocks.push(block); block = '' }
    }
    blocks.push(block); return blocks.join('')
  } }
  return new TextDecoder(name, { fatal: true })
}
