import type { Disposable } from '../../api/events'
import type { OfficeFontList } from './ribbon-fonts'

export interface OfficeFontCatalogEntry { name: string; label?: string }
export type OfficeFontCatalogInput = string | OfficeFontCatalogEntry | { value: string; label?: string }

/** Catalog registration adds font choices, never downloads or installs fonts.
 * ONLYOFFICE web-apps@f79972a4 ComboBoxFonts.fillFonts refreshes the catalog
 * without changing authored font names; this adapter keeps per-studio owners. */
export class WorkbenchFontCatalog {
  private readonly layers: Array<{ token: symbol; fonts: { value: string; label?: string }[] }> = []
  private readonly alive: () => void
  private readonly changed: () => void
  constructor(alive: () => void, changed: () => void) {
    this.alive = alive
    this.changed = changed
  }

  add(fonts: readonly OfficeFontCatalogInput[]): Disposable {
    this.alive()
    if (!Array.isArray(fonts) || fonts.length > 4096) throw new TypeError('字体目录必须是最多 4096 项的数组。')
    const normalized = fonts.map(font => {
      if (typeof font !== 'string' && (!font || typeof font !== 'object' || Array.isArray(font))) throw new TypeError('字体目录条目无效。')
      const value = typeof font === 'string' ? font : 'name' in font ? font.name : font.value
      const label = typeof font === 'string' ? undefined : font.label
      if (typeof value !== 'string' || !value.trim() || value.length > 256 || /[\u0000-\u001f\u007f]/u.test(value)
        || label !== undefined && (typeof label !== 'string' || label.length > 512)) throw new TypeError('字体名称或标签无效。')
      return { value: value.trim(), ...(label === undefined ? {} : { label }) }
    })
    if (this.layers.reduce((count, layer) => count + layer.fonts.length, normalized.length) > 16_384) throw new RangeError('实例字体目录超出预算。')
    const token = Symbol('fonts'); this.layers.push({ token, fonts: normalized }); this.changed()
    return { dispose: () => { const index = this.layers.findIndex(layer => layer.token === token)
      if (index < 0) return; this.layers.splice(index, 1); this.changed() } }
  }

  merge(base?: OfficeFontList): OfficeFontList {
    const fonts = new Map<string, { value: string; label?: string }>()
    for (const font of base?.families ?? []) fonts.set(font.value.toLowerCase(), { ...font })
    for (const layer of this.layers) for (const font of layer.fonts) fonts.set(font.value.toLowerCase(), { ...font })
    return { ...base, families: [...fonts.values()] }
  }
  clear(): void { this.layers.length = 0 }
}
