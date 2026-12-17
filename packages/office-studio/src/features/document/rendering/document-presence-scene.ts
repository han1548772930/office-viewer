import { DocHostKind, DocInputKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DrawCommand, RenderRect } from '../../../rendering/contracts'
import { intersectRect } from '../../../rendering/geometry'
import { documentCaretCommand } from './document-caret'
import { appendOfficePresenceLabel, officePresenceColor } from '../../collaboration/office-presence-style'
import type { OfficePresenceMember } from '../../collaboration/office-presence-value'
import { caretRect, lineForPoint, documentStoryCaret } from '../layout/document-layout'
import type { DocumentLayout, LayoutLine, LayoutStoryLine } from '../layout/document-layout-types'
import { documentBlockHostId, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { runsForTarget, targetKey, textTargets } from '../model/document-model'
import { permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentModelForBlockHost, documentModelForStoredBlockHost, resolveDocumentBlockHost } from '../services/document-block-host'

interface PresenceSceneContext {
  rect(value: RenderRect): RenderRect
  visible(value: RenderRect): boolean
  visiblePages: ReadonlySet<number>
  visibleLines: readonly LayoutLine[]
  permission?: DocumentPermissionContext
}

export function appendDocumentPresence(commands: DrawCommand[], model: DocumentModel, layout: DocumentLayout,
  members: readonly OfficePresenceMember[], context: PresenceSceneContext): void {
  const targetsByHost = new Map<string, { model: DocumentModel; index: Map<string, number> }>()
  const allowed = (targets: Parameters<typeof resolveDocumentPermission>[3]) => !context.permission
    || resolveDocumentPermission(model.permissionRules ?? [], context.permission, 'view', targets).allowed
  for (const member of members) {
    const position = member.value?.position
    if (position?.kind !== 'document' || member.unitId !== model.id) continue
    const location = position.location
    const color = officePresenceColor(member.userId)
    const fill = color + '33'
    const paintCaret = (caret: RenderRect | undefined, clip: RenderRect, vertical = false) => {
      if (!caret || !context.visible(caret)) return
      const projected = context.rect(caret)
      commands.push(documentCaretCommand(projected, 2, color, vertical, clip))
      appendOfficePresenceLabel(commands, member.displayName, color, projected, clip)
    }
    const paintRange = (line: LayoutStoryLine, start: number, end: number, clip: RenderRect) => {
      if (!context.visible(line) || start >= end) return
      for (const glyph of line.glyphs) {
        if (glyph.end > start && glyph.offset < end) commands.push({ kind: 'rect', ...context.rect(glyph), fill, clip })
      }
    }
    if (location.kind === DocInputKind.Story) {
      const range = location.range
      const host = { kind: 'story' as const, sectionId: range.sectionId, story: range.story }
      const area = range.story.toLowerCase().includes('header') ? 'header' : 'footer'
      let source: DocumentAuxiliaryBlockHost
      try { source = resolveDocumentBlockHost(model, host).sourceHost }
      catch { continue }
      if (source.kind !== DocHostKind.Story || !allowed([
        { scope: 'section', id: range.sectionId }, { scope: 'entity', id: documentBlockHostId(host) },
        { scope: 'entity', id: range.sectionId + ':' + area }, { scope: 'section', id: source.sectionId },
        { scope: 'entity', id: documentBlockHostId(source) }, { scope: 'entity', id: source.sectionId + ':' + area },
      ])) continue
      for (const pageIndex of context.visiblePages) {
        const page = layout.pages[pageIndex], story = layout.pageHeaderFooters[pageIndex]
        if (!page || !story || story.isParityBlank || story.sectionId !== range.sectionId) continue
        const lines = area === 'header' && story.headerStory === range.story ? story.headerLayoutLines
          : area === 'footer' && story.footerStory === range.story ? story.footerLayoutLines : []
        const end = Math.max(range.start, range.end)
        if (!lines.length || end > lines.at(-1)!.end) continue
        const clip = context.rect(page)
        for (const line of lines) paintRange(line, Math.min(range.start, range.end), end,
          line.clip ? context.rect(intersectRect(page, line.clip)) : clip)
        const caret = documentStoryCaret(lines, range.end)
        if (caret) paintCaret(caret.rect, caret.clip ? context.rect(intersectRect(page, caret.clip)) : clip, caret.vertical)
      }
      continue
    }
    if (layout.inspectionHost && (!location.stored || !sameDocumentBlockHost(layout.inspectionHost, location.host))) continue
    if (location.stored && !layout.inspectionHost) continue
    const hostKey = location.host ? JSON.stringify([documentBlockHostId(location.host), location.stored === true]) : ''
    let targets = targetsByHost.get(hostKey)
    if (!targets) {
      let source = model
      try {
        if (location.host) source = location.stored ? documentModelForStoredBlockHost(model, location.host)
          : documentModelForBlockHost(model, location.host)
      } catch { continue }
      targets = { model: source, index: new Map(textTargets(source).map((target, index) => [targetKey(target), index])) }
      targetsByHost.set(hostKey, targets)
    }
    const { anchor, focus } = location.selection
    const anchorIndex = targets.index.get(targetKey(anchor)), focusIndex = targets.index.get(targetKey(focus))
    if (anchorIndex === undefined || focusIndex === undefined
      || runsForTarget(targets.model, anchor).reduce((size, run) => size + run.text.length, 0) < anchor.offset
      || runsForTarget(targets.model, focus).reduce((size, run) => size + run.text.length, 0) < focus.offset
      || !allowed(permissionTargetsForSelection(targets.model, location.selection))) continue
    const backward = anchorIndex > focusIndex || anchorIndex === focusIndex && anchor.offset > focus.offset
    const first = Math.min(anchorIndex, focusIndex), last = Math.max(anchorIndex, focusIndex)
    const start = backward ? focus.offset : anchor.offset, end = backward ? anchor.offset : focus.offset
    const focusLines: LayoutLine[] = []
    for (const line of context.visibleLines) {
      if (!sameDocumentBlockHost(location.host, line.host)) continue
      const index = targets.index.get(targetKey(line.target)), page = layout.pages[line.page]
      if (index === undefined || index < first || index > last || !page) continue
      const clip = context.rect(line.clip ? intersectRect(page, line.clip) : page)
      if (clip.width <= 0 || clip.height <= 0) continue
      paintRange(line, index === first ? start : 0, index === last ? end : Infinity, clip)
      if (index === focusIndex && focus.offset >= line.start && focus.offset <= line.end) focusLines.push(line)
    }
    const focusLayout = { ...layout, lines: focusLines }
    const caret = caretRect(focusLayout, focus)
    const line = caret && lineForPoint(focusLayout, focus)
    if (line) paintCaret(caret, context.rect(line.clip ? intersectRect(layout.pages[line.page]!, line.clip) : layout.pages[line.page]!), line.verticalBaseline != null)
  }
}
