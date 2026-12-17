import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { PDF_MENU_KEYS } from '../../features/pdf/pdf-menu-keys.ts'
import type { RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'
import type { PdfContentObject } from '../../features/pdf/pdf-content-object-model.ts'
import { PDF_WORKBENCH_ACTIONS as actions, type PdfWorkbenchAction } from '../../features/pdf/pdf-workbench-actions.ts'

/** Built-ins use the hit object for a pointer menu and the selected object for
 * feature search. Neither lookup changes the Canvas selection. */
export function pdfObjectMenuItems(object: PdfContentObject, context: {
  unitId: string; pageId: string; index: number; count: number; editable: boolean; copy: boolean; imageBusy: boolean; cropAvailable?: boolean
  layerBlocked?: (target: number) => boolean
  locked: (command: PdfWorkbenchAction) => boolean
}): RibbonItem[] {
  if (context.index < 0 || context.index >= context.count) return []
  const item = (id: string, title: string, command: PdfWorkbenchAction, enabled: boolean, value?: string): RibbonItem => ({
    id: 'pdf.context.' + id, menuId: PDF_MENU_KEYS.canvas[command], title, commandId: command, type: 'button', disabled: !enabled || context.locked(command),
    params: { unitId: context.unitId, pageId: context.pageId, ...(value === undefined ? {} : { value }) },
  })
  const { editable, index, count } = context
  const mutable = editable && !object.locked
  const move = (to: number) => mutable && to >= 0 && to < count && to !== index && !context.layerBlocked?.(to)
  return [
    item('copy-object', '复制', actions.copy, context.copy),
    item('cut-object', '剪切', actions.cut, context.copy && mutable),
    ...(object.kind === PdfObjectKind.TEXT || object.body ? [item('edit-text', '编辑文字', actions.editTextBox, mutable, object.id)] : []),
    ...(object.chart ? [item('edit-chart', '编辑图表数据', actions.editChart, mutable, object.id)] : []),
    item('properties', '对象属性', actions.objectProperties, editable, 'open'),
    item('front', '置于顶层', actions.objectFront, move(count - 1)),
    item('back', '置于底层', actions.objectBack, move(0)),
    item('forward', '上移一层', actions.objectForward, move(index + 1)),
    item('backward', '下移一层', actions.objectBackward, move(index - 1)),
    item('remove-object', '删除对象', actions.removeObject, mutable),
    ...(object.kind === PdfObjectKind.IMAGE ? [item('replace-image', '替换图片', actions.replaceImage, mutable && !context.imageBusy),
      item('crop-image', '裁剪图片', actions.cropImage, mutable && !context.imageBusy && (context.cropAvailable ?? context.copy), object.id),
      item('flip-image-horizontal', '水平翻转图片', actions.flipImageHorizontal, mutable && !context.imageBusy),
      item('flip-image-vertical', '垂直翻转图片', actions.flipImageVertical, mutable && !context.imageBusy)] : []),
  ]
}
