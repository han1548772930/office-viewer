/** Bounded IDs keep long user node IDs out of presentation/transition keys. */
export function sheetSmartArtStableId(prefix: string, ...parts: readonly string[]): string {
  const source = parts.map(part => `${part.length}:${part}`).join('|'); let hash = 0xcbf29ce484222325n
  for (const byte of new TextEncoder().encode(source)) { hash ^= BigInt(byte); hash = BigInt.asUintN(64, hash * 0x100000001b3n) }
  return `${prefix}:${hash.toString(16).padStart(16, '0')}:${source.length}`
}
