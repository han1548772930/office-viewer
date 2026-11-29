import type { SheetShapeData, SheetSmartArtData, SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'
import styles from './data/smart-art-styles.json'
import { SheetShapeError } from './sheet-shape-model.ts'
import { patchSheetShapeText } from './sheet-shape-text-edit.ts'

export const SHEET_SMART_ART_QUICK_STYLES = styles.quickStyles
export const SHEET_SMART_ART_COLOR_STYLES = styles.colorStyles
const clone = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const instruction = (operation: string, attributes: Record<string, string> = {}, children: SheetSmartArtInstruction[] = [], scope = 'diagram'): SheetSmartArtInstruction => ({ operation, scope, attributes, parameters: Object.entries(attributes).map(([name, value]) => ({ name, value })), children })
const resolve = <T extends { id: string; key: string }>(items: readonly T[], id: string, label: string): T => { const value = items.find(item => item.id === id || item.key === id); if (!value) throw new SheetShapeError('SHEET_SHAPE_SMARTART_STYLE', `未知SmartArt${label}：${id}。`); return value }
const mix = (color: string, target: number, amount: number) => /^#[0-9a-f]{6}$/i.test(color) ? `#${[1, 3, 5].map(index => Math.round(parseInt(color.slice(index, index + 2), 16) * (1 - amount) + target * amount).toString(16).padStart(2, '0')).join('')}` : color
export function applySheetSmartArtColorStyle(raw: SheetSmartArtData, id: string,userId='local-user'): SheetSmartArtData {
  const data = clone(raw), selected = resolve(SHEET_SMART_ART_COLOR_STYLES, id, '颜色'), drawable = data.presentationOrder.map(id => data.presentationShapes[id]!).filter(shape => shape.role !== 'text' && shape.role !== 'background' && shape.role !== 'decoration'), keys = new Map<string, number>()
  for (const shape of drawable) for (const nodeId of shape.dataNodeIds) if (!keys.has(nodeId)) keys.set(nodeId, keys.size)
  for (const [index, shapeId] of data.presentationOrder.entries()) {
    const shape = data.presentationShapes[shapeId]!, position = keys.get(shape.dataNodeIds[0] ?? '') ?? index, color = selected.colors[position % selected.colors.length]!, outline = selected.variant === 'outline', picture = shape.role === 'image' && shape.data.fill?.kind === 'picture'
    if (shape.role === 'background' || shape.role === 'decoration') continue
    if (shape.role === 'connector') shape.data.stroke = { ...shape.data.stroke ?? { width: 2 }, fill: { kind: 'solid', color } }
    else if (shape.role !== 'text' && !picture) {
      shape.data.fill = outline ? { kind: 'none' } : selected.variant === 'gradient' ? { kind: 'gradient', gradient: { kind: 'linear', angle: 90, stops: selected.colors.map((color, index) => ({ position: index / Math.max(1, selected.colors.length - 1), color })) } } : { kind: 'solid', color, ...(selected.variant === 'transparent' ? { opacity: .22 + .58 * (position % Math.max(1, keys.size)) / Math.max(1, keys.size - 1) } : {}) }
      shape.data.stroke = { ...shape.data.stroke ?? { width: 1.5 }, fill: outline ? { kind: 'solid', color } : { kind: 'none' } }
    }
    if (shape.data.text && !shape.dataNodeIds.some(nodeId => data.nodes[nodeId]?.formatOverrides?.color)) shape.data.text = patchSheetShapeText(shape.data.text, { color: outline ? color : '#FFFFFF' },userId)
  }
  const colors = selected.colors.map(color => instruction('srgbClr', { val: color.replace('#', '') }, [], 'drawing'))
  data.colorStyleId = selected.id; data.definitions = { ...data.definitions, colorStyle: instruction('colorsDef', { uniqueId: selected.id }, ['node0', 'node1', 'node2', 'node3', 'node4', 'sibTrans', 'parTrans'].map(name => instruction('styleLbl', { name }, [instruction('fillClrLst', { meth: selected.variant === 'cycle' ? 'cycle' : selected.variant === 'gradient' ? 'span' : 'repeat' }, clone(colors)), instruction('linClrLst', { meth: 'repeat' }, clone(colors))]))) }
  return data
}
export function applySheetSmartArtQuickStyle(raw: SheetSmartArtData, id: string,userId='local-user'): SheetSmartArtData {
  const data = clone(raw), selected = resolve(SHEET_SMART_ART_QUICK_STYLES, id, '样式'), mode = selected.preview
  for (const shape of Object.values(data.presentationShapes)) {
    if (shape.role === 'text' || shape.role === 'connector' || shape.role === 'background' || shape.role === 'decoration') continue
    const paint: SheetShapeData = shape.data, color = paint.fill?.color ?? paint.fill?.gradient?.stops[0]?.color ?? paint.stroke?.fill.color ?? '#156082', picture = paint.fill?.kind === 'picture'
    delete paint.effects
    if (!picture) paint.fill = mode === 'outline' ? { kind: 'none' } : ['moderate', 'intense', 'metal', 'sunset'].includes(mode) ? { kind: 'gradient', gradient: { kind: 'linear', angle: mode === 'sunset' ? 90 : 270, stops: [{ position: 0, color: mix(color, 255, .38) }, { position: .48, color }, { position: 1, color: mix(color, 0, .3) }] } } : { kind: 'solid', color }
    paint.stroke = { ...paint.stroke ?? { width: 1 }, width: mode === 'outline' ? 2 : mode === 'cartoon' ? 2.5 : 1, fill: mode === 'outline' ? { kind: 'solid', color } : ['cartoon', 'brick'].includes(mode) ? { kind: 'solid', color: mix(color, 0, .55) } : { kind: 'none' } }
    if (shape.data.text && !shape.dataNodeIds.some(nodeId => data.nodes[nodeId]?.formatOverrides?.color)) shape.data.text = patchSheetShapeText(shape.data.text, { color: mode === 'outline' ? color : '#FFFFFF' },userId)
    if (['subtle', 'moderate', 'intense'].includes(mode)) paint.effects = { shadow: { color: '#000000', opacity: mode === 'intense' ? .4 : .2, blur: mode === 'subtle' ? 3 : 6, distance: mode === 'subtle' ? 2 : 5, angle: 45 } }
    if (selected.section === 'threeDimensional') {
      const material = mode === 'metal' ? 'metal' : mode === 'powder' ? 'powder' : mode === 'cartoon' ? 'plastic' : 'warmMatte', camera = mode === 'birdEye' ? 'perspectiveAbove' : mode === 'flatScene' ? 'orthographicFront' : mode === 'brick' ? 'isometricRightUp' : 'perspectiveFront',
        bevel = mode === 'inset' ? 'angle' : mode === 'cartoon' ? 'circle' : mode === 'brick' ? 'hardEdge' : 'relaxedInset'
      paint.effects = { scene3d: { camera: { preset: camera }, light: { preset: mode === 'sunset' ? 'sunset' : mode === 'metal' ? 'threePt' : 'balanced', direction: 'tl' } }, shape3d: { depth: mode === 'flatScene' ? 0 : mode === 'brick' ? 18 : 8, material, topBevel: { preset: bevel, width: mode === 'inset' ? 8 : 5, height: mode === 'inset' ? 3 : 5 } }, shadow: { color: '#000000', opacity: .3, blur: 6, distance: mode === 'birdEye' ? 12 : 5, angle: 45 } }
    }
  }
  data.quickStyleId = selected.id
  const sample = data.presentationOrder.map(id => data.presentationShapes[id]!).find(shape => shape.role === 'node')?.data.effects,
    scene = sample?.scene3d ? instruction('scene3d', {}, [instruction('camera', { prst: sample.scene3d.camera.preset }, [], 'drawing'), instruction('lightRig', { rig: sample.scene3d.light.preset, dir: sample.scene3d.light.direction }, [], 'drawing')], 'drawing') : undefined,
    shape3d = sample?.shape3d ? instruction('sp3d', { extrusionH: String((sample.shape3d.depth ?? 0) * 9525), prstMaterial: sample.shape3d.material ?? 'warmMatte' }, [instruction('bevelT', { prst: sample.shape3d.topBevel?.preset ?? 'relaxedInset', w: String((sample.shape3d.topBevel?.width ?? 0) * 9525), h: String((sample.shape3d.topBevel?.height ?? 0) * 9525) }, [], 'drawing')], 'drawing') : undefined
  data.definitions = { ...data.definitions, quickStyle: instruction('styleDef', { uniqueId: selected.id }, ['node0', 'node1', 'node2', 'node3', 'node4'].map(name => instruction('styleLbl', { name }, [...(scene ? [clone(scene)] : []), ...(shape3d ? [clone(shape3d)] : [])]))) }
  return data
}
