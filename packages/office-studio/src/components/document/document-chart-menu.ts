import type { DocumentModel } from '../../domain/model.ts'
import type { DocumentSelection } from '../../features/document/model/document-model.ts'
import type { DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host.ts'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions.ts'
import { assertDocumentTextSelectionEditable } from '../../features/document/services/document-text-formatting.ts'
import { assertDocumentChartInsertAfterBlock } from '../../features/document/commands/document-chart-commands.ts'
import { documentPublicBodyIndex } from '../../api/document-public-body.ts'
import { documentChartUiRangeAtSelection, resolveDocumentChartUiTarget } from '../../api/document-chart-ui-commands.ts'
import type { DocumentChartUiInsertRange } from '../../features/document/charts/document-chart-ui.ts'

export interface DocumentChartMenuState {
  current?: DocumentChartUiInsertRange
  below?: DocumentChartUiInsertRange
  disabled: boolean
  reason?: string
  belowReason?: string
  title?: string
}
/** Five fixed release mounts use the same insertion eligibility and stream
 * range. The below range is consumed by the content transaction on Apply. */
export function documentChartMenuState(source: DocumentModel, selection: DocumentSelection,
  host: DocumentAuxiliaryBlockHost | undefined, afterBlockId: string, permission: DocumentPermissionContext,
  disabled = false): DocumentChartMenuState {
  try {
    if (host) return { disabled: true, reason: '图表只能插入正文普通段落。' }
    const index = documentPublicBodyIndex(source), current = documentChartUiRangeAtSelection(source, selection, index),
      target = current && resolveDocumentChartUiTarget(source, 'insert', { insertRange: current }, undefined, false, index)
    // The release's menu disabled observable checks the current collapsed
    // text range even for a menu which supplies an insertion-below range.
    if (!target?.selection || target.insertAfterBlockId) return { disabled: true, reason: '请选择正文中的文字插入位置。' }
    assertDocumentTextSelectionEditable(source, target.selection)
    for (const action of ['view', 'edit'] as const) assertDocumentPermission(source.permissionRules ?? [], permission, action,
      permissionTargetsForSelection(source, target.selection))
    try {
      const boundary = index.structures.blocks.find(block => block.block.id === afterBlockId),
        range = boundary && { startOffset: boundary.end, endOffset: boundary.end, collapsed: true },
        belowTarget = range && resolveDocumentChartUiTarget(source, 'insert', { insertRange: range }, undefined, false, index)
      if (belowTarget?.insertAfterBlockId) assertDocumentChartInsertAfterBlock(source, belowTarget.insertAfterBlockId, permission)
      else if (belowTarget?.selection) {
        assertDocumentTextSelectionEditable(source, belowTarget.selection)
        for (const action of ['view', 'edit'] as const) assertDocumentPermission(source.permissionRules ?? [], permission, action,
          permissionTargetsForSelection(source, belowTarget.selection))
      }
      if (belowTarget) for (const action of ['view', 'edit'] as const) assertDocumentPermission(source.permissionRules ?? [], permission, action,
        permissionTargetsForBlock(source, afterBlockId))
      return { current, ...(belowTarget ? { below: range } : {}), disabled }
    } catch (error) { return { current, disabled, belowReason: error instanceof Error ? error.message : String(error) } }
  } catch (error) { return { disabled: true, reason: error instanceof Error ? error.message : String(error) } }
}
