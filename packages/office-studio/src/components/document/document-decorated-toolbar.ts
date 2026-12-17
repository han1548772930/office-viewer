import { DocBlockType } from '../../domain/document-kinds'
import type { DocumentBlock } from '../../domain/model'
import type { DocumentStructureCommand } from '../../features/document/commands/document-structure-commands'
import { DOCUMENT_CALLOUT_THEME, defaultDocumentCalloutColors } from '../../features/document/model/document-structural-blocks'
import { documentQuoteLineColor, documentStructuredTextColor } from '../../features/document/model/document-structured-appearance'

export interface DocumentDecorationColor {
  id: 'background' | 'border' | 'line' | 'text'
  title: string
  value: string
}
export interface DocumentDecoratedToolbar {
  blockId: string
  type: 'quote' | 'callout'
  colors: DocumentDecorationColor[]
  borderWidth?: number
}
export type DocumentDecorationAction = DocumentDecorationColor['id'] | 'no-border' | 'reset' | 'unwrap'

export function documentDecoratedToolbar(block: DocumentBlock): DocumentDecoratedToolbar | undefined {
  if (block.type !== DocBlockType.Quote && block.type !== DocBlockType.Callout) return
  const text: DocumentDecorationColor = { id: 'text', title: '文字颜色', value: documentStructuredTextColor(block) }
  if (block.type === DocBlockType.Quote) return { type: block.type, blockId: block.id,
    colors: [{ id: 'line', title: '引用线颜色', value: documentQuoteLineColor(block) }, text] }
  const config = block.callout
  if (!config) return
  return { type: block.type, blockId: block.id, borderWidth: config.borderWidth, colors: [
    { id: 'background', title: '背景颜色', value: config.backgroundColor || DOCUMENT_CALLOUT_THEME.backgroundColor },
    { id: 'border', title: '边框颜色', value: config.borderColor || DOCUMENT_CALLOUT_THEME.borderColor }, text] }
}

/** Only submit the property being edited. A border swatch reenables a hidden border. */
export function documentDecorationAction(state: DocumentDecoratedToolbar, action: DocumentDecorationAction, value?: unknown): DocumentStructureCommand | undefined {
  const { type, blockId } = state
  if (action === 'unwrap') return { id: type === DocBlockType.Quote ? 'docs-quote.command.unwrap' : 'docs-callout.command.unwrap', blockId }
  if (type === DocBlockType.Callout && action === 'reset') return { id: 'docs-callout.command.reset-colors', blockId }
  if (type === DocBlockType.Callout && action === 'no-border') return { id: 'docs-callout.command.update', blockId, config: { borderWidth: 0 } }
  if (typeof value !== 'string' || !state.colors.some(color => color.id === action)) return
  if (type === DocBlockType.Quote) {
    if (!value) return
    return action === 'line' ? { id: 'docs-quote.command.update-style', blockId, lineColor: value }
      : { id: 'docs-quote.command.update-style', blockId, textColor: value }
  }
  if (action === 'border') {
    const defaults = defaultDocumentCalloutColors()
    return { id: 'docs-callout.command.update', blockId, config: { borderColor: value,
      borderWidth: state.borderWidth || defaults.borderWidth, borderOpacity: defaults.borderOpacity } }
  }
  if (action === 'background') return { id: 'docs-callout.command.update', blockId, config: { backgroundColor: value } }
  if (action === 'text') return { id: 'docs-callout.command.set-text-color', blockId, value: value || null }
}
