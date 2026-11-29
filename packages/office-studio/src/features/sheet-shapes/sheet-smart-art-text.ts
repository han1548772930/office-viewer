import type { SheetShapeText, SheetSmartArtData, SheetSmartArtPresentationShape } from '../../domain/sheet-shapes.ts'
import type { RunPatch } from '../document/model/document-model.ts'
import { editSheetShapeText, formatSheetShapeTextRange } from './sheet-shape-text-edit.ts'

const copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
type Paragraph = { text: string; nodeId?: string }
function paragraphOwners(shape: SheetSmartArtPresentationShape): Paragraph[] {
  const paragraphs = (shape.data.text?.text ?? '').split('\n').map(text => ({ text } as Paragraph))
  if (shape.textBindings) for (const binding of shape.textBindings) { if (paragraphs[binding.paragraphIndex]) paragraphs[binding.paragraphIndex]!.nodeId = binding.nodeId }
  else if (shape.textSource !== 'presentation' && shape.dataNodeIds.length === 1) for (const paragraph of paragraphs) paragraph.nodeId = shape.dataNodeIds[0]
  else if (shape.textSource === 'dataNode' && shape.dataNodeIds.length === paragraphs.length) paragraphs.forEach((paragraph, index) => { paragraph.nodeId = shape.dataNodeIds[index] })
  return paragraphs
}
function stylePatch(before: SheetShapeText | undefined, after: SheetShapeText): RunPatch {
  const patch: RunPatch = {}
  for (const key of ['fontFamily', 'bold', 'italic', 'underline', 'strike', 'color'] as const) if (after[key] !== undefined && after[key] !== before?.[key]) Object.assign(patch, { [key]: after[key] })
  if (after.fontSize !== undefined && after.fontSize !== before?.fontSize) patch.fontSize = after.fontSize * .75
  return patch
}
/** Bind logical text to its actual presentation paragraphs. Shared frames and
 * unbound paragraphs survive node edits/deletions, together with rich content. */
export function synchronizeSheetSmartArtPresentationText(before: SheetSmartArtData, after: SheetSmartArtData, userId = 'local-user', excluded: ReadonlySet<string> = new Set()): void {
  for (const [id, shape] of Object.entries(after.presentationShapes)) {
    const old = before.presentationShapes[id]
    if (!old?.data.text || excluded.has(id)) continue
    const paragraphs = paragraphOwners(old), emitted = new Set<string>(), desired: Paragraph[] = []
    if (!paragraphs.some(paragraph => paragraph.nodeId && JSON.stringify(before.nodes[paragraph.nodeId]?.text) !== JSON.stringify(after.nodes[paragraph.nodeId]?.text))) continue
    for (const paragraph of paragraphs) {
      const owner = paragraph.nodeId, previous = owner ? before.nodes[owner] : undefined, current = owner ? after.nodes[owner] : undefined
      if (owner && !current) continue
      if (owner && current && JSON.stringify(previous?.text) !== JSON.stringify(current.text)) {
        if (!emitted.has(owner)) { desired.push(...current.text.text.split('\n').map(text => ({ text, nodeId: owner }))); emitted.add(owner) }
      } else desired.push(paragraph)
    }
    if (!desired.length) desired.push({ text: '' })
    let text = copy(old.data.text), working = [...paragraphs]
    // Separate changes at paragraph boundaries, from the end, so an untouched
    // owner's document anchors and paragraph properties stay outside each delta.
    const oldKeys = paragraphs.map(paragraph => `${paragraph.nodeId ?? ''}\0${paragraph.text}`), newKeys = desired.map(paragraph => `${paragraph.nodeId ?? ''}\0${paragraph.text}`)
    let oldEnd = oldKeys.length, nextEnd = newKeys.length
    while (oldEnd || nextEnd) {
      if (oldEnd && nextEnd && oldKeys[oldEnd - 1] === newKeys[nextEnd - 1]) { oldEnd--; nextEnd--; continue }
      let anchorOld = -1, anchorNext = -1
      for (let candidateNext = nextEnd - 1; candidateNext >= 0 && anchorOld < 0; candidateNext--) for (let candidateOld = oldEnd - 1; candidateOld >= 0; candidateOld--) if (newKeys[candidateNext] === oldKeys[candidateOld]) { anchorOld = candidateOld; anchorNext = candidateNext; break }
      const start = anchorOld + 1, count = oldEnd - start, replacement = desired.slice(anchorNext + 1, nextEnd), next = [...working.slice(0, start), ...replacement, ...working.slice(oldEnd)]
      text = editSheetShapeText(text, next.map(paragraph => paragraph.text).join('\n'), userId); working = next
      oldEnd = anchorOld < 0 ? 0 : anchorOld; nextEnd = anchorNext < 0 ? 0 : anchorNext
    }
    let offset = 0
    for (const paragraph of desired) {
      if (paragraph.nodeId && after.nodes[paragraph.nodeId]) {
        const current = after.nodes[paragraph.nodeId]!, previous = before.nodes[paragraph.nodeId], patch = stylePatch(previous?.text, current.text)
        if (Object.keys(patch).length) text = formatSheetShapeTextRange(text, offset, offset + paragraph.text.length, patch, userId)
      }
      offset += paragraph.text.length + 1
    }
    const owners = [...new Set(desired.flatMap(paragraph => paragraph.nodeId ? [paragraph.nodeId] : []))]
    if (owners.length === 1 && desired.every(paragraph => paragraph.nodeId === owners[0])) {
      const node = after.nodes[owners[0]!]!, previous = before.nodes[node.id]
      if (node.text.document && JSON.stringify(node.text.document) !== JSON.stringify(previous?.text.document)) text.document = copy(node.text.document)
      for (const key of ['align', 'verticalAlign', 'wrap', 'direction', 'autoFit', 'overflow', 'padding', 'effects'] as const) if (node.text[key] !== undefined && JSON.stringify(node.text[key]) !== JSON.stringify(previous?.text[key])) Object.assign(text, { [key]: copy(node.text[key]) })
    }
    shape.data.text = text
    if (old.textBindings || owners.length) shape.textBindings = desired.flatMap((paragraph, paragraphIndex) => paragraph.nodeId ? [{ nodeId: paragraph.nodeId, paragraphIndex }] : [])
  }
}
export function applySheetSmartArtPresentationText(data: SheetSmartArtData, shape: SheetSmartArtPresentationShape, text: SheetShapeText, fontSizeNodeId?: string, fontSizeChanged = false,userId='local-user'): void {
  const old = paragraphOwners(shape), next = text.text.split('\n'), output: Paragraph[] = [], previousText = shape.data.text, common = Math.min(old.length, next.length)
  let prefix = 0, suffix = 0
  while (prefix < common && old[prefix]!.text === next[prefix]) prefix++
  while (suffix < common - prefix && old[old.length - suffix - 1]!.text === next[next.length - suffix - 1]) suffix++
  const middleOwner = old[Math.min(prefix, old.length - 1)]?.nodeId
  for (const [index, value] of next.entries()) {
    const owner = index < prefix ? old[index]?.nodeId : index >= next.length - suffix ? old[old.length - next.length + index]?.nodeId : next.length === old.length ? old[index]?.nodeId : middleOwner
    output.push({ text: value, ...(owner ? { nodeId: owner } : {}) })
  }
  const owners = new Set(old.flatMap(paragraph => paragraph.nodeId ? [paragraph.nodeId] : []))
  for (const owner of owners) {
    const node = data.nodes[owner]; if (!node) continue
    const content = output.filter(paragraph => paragraph.nodeId === owner).map(paragraph => paragraph.text).join('\n')
    node.text = editSheetShapeText(node.text, content,userId)
    const patch = stylePatch(previousText, text)
    if (Object.keys(patch).length) node.text = formatSheetShapeTextRange(node.text, 0, node.text.text.length, patch,userId)
    const override = { ...node.formatOverrides }
    if (patch.color !== undefined) override.color = true
    if (patch.fontFamily !== undefined) override.family = true
    if (text.align !== undefined && text.align !== previousText?.align) { node.text.align = text.align; override.alignment = true }
    if (text.wrap !== undefined && text.wrap !== previousText?.wrap) { node.text.wrap = text.wrap; override.wrap = true }
    if (Object.keys(override).length) node.formatOverrides = override
    if (fontSizeChanged && (!fontSizeNodeId || fontSizeNodeId === owner)) { node.fontSizeMode = 'manual'; if (text.fontSize !== undefined) node.text.fontSize = text.fontSize }
  }
  shape.data.text = copy(text); shape.textBindings = output.flatMap((paragraph, paragraphIndex) => paragraph.nodeId ? [{ nodeId: paragraph.nodeId, paragraphIndex }] : [])
}
