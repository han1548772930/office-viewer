import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import { normalizeSheetSmartArt } from './sheet-smart-art.ts'
import { SHEET_SMART_ART_CATEGORIES, resolveSheetSmartArtLayoutId } from './sheet-smart-art-catalog.ts'
import { sheetSmartArtLayoutDefinition } from './sheet-smart-art-program.ts'
import { applySheetSmartArtColorStyle, applySheetSmartArtQuickStyle, SHEET_SMART_ART_COLOR_STYLES, SHEET_SMART_ART_QUICK_STYLES } from './sheet-smart-art-styles.ts'

/** Detached Office preparation. Fill missing pinned definitions from the same
 * catalog as create/edit; retain unknown native definitions and actual paint. */
export function prepareSheetSmartArtForOffice(raw: SheetSmartArtData): SheetSmartArtData {
  const data = normalizeSheetSmartArt(raw)
  if (!data.definitions?.layout) {
    const knownAlias = SHEET_SMART_ART_CATEGORIES.some(category => category.id === data.layout.id), id = knownAlias ? resolveSheetSmartArtLayoutId(data.layout.id) : data.layout.id, definition = sheetSmartArtLayoutDefinition(id)
    if (definition) { data.layout.id = id; data.definitions = { ...data.definitions, layout: definition } }
  }
  const definitionInput={...data,presentationShapes:Object.fromEntries(Object.entries(data.presentationShapes).map(([id,shape])=>{const{text:_text,...paint}=shape.data;return[id,{...shape,data:paint}]}))}
  if (!data.definitions?.quickStyle && data.quickStyleId && SHEET_SMART_ART_QUICK_STYLES.some(style => style.id === data.quickStyleId || style.key === data.quickStyleId)) data.definitions = { ...data.definitions, quickStyle: applySheetSmartArtQuickStyle(definitionInput, data.quickStyleId).definitions!.quickStyle! }
  if (!data.definitions?.colorStyle && data.colorStyleId && SHEET_SMART_ART_COLOR_STYLES.some(style => style.id === data.colorStyleId || style.key === data.colorStyleId)) data.definitions = { ...data.definitions, colorStyle: applySheetSmartArtColorStyle(definitionInput, data.colorStyleId).definitions!.colorStyle! }
  return data
}
