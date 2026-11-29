import type { SheetShapeData, SheetShapeEffects, SheetShapeFill, SheetShapeStroke, SheetSmartArtData, SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'
import { resolveDrawingmlColor } from './drawingml-color-program.ts'
import { sheetSmartArtThemeFont, type SheetSmartArtTheme } from './sheet-smart-art-theme.ts'

const number = (value: string | undefined, fallback = 0) => { const result = Number(value); return value === undefined || !Number.isFinite(result) ? fallback : result }
const clamp = (value: number) => Math.max(0, Math.min(1, value)), hex = (values: readonly number[]) => `#${values.map(value => Math.round(clamp(value) * 255).toString(16).padStart(2, '0')).join('')}`
const descendants = (node: SheetSmartArtInstruction | undefined): SheetSmartArtInstruction[] => node ? [node, ...node.children.flatMap(descendants)] : []
const child = (node: SheetSmartArtInstruction | undefined, name: string) => node?.children.find(value => value.operation === name)
function label(root: SheetSmartArtInstruction | undefined, name: string): SheetSmartArtInstruction | undefined {
  const labels = descendants(root).filter(value => value.operation === 'styleLbl')
  return labels.find(value => value.attributes.name === name) ?? labels.find(value => value.attributes.name === 'node0') ?? labels[0]
}
const color = (node: SheetSmartArtInstruction | undefined, fallback: string, theme?: SheetSmartArtTheme, placeholder = fallback) =>
  resolveDrawingmlColor(node, fallback, theme ? { ...theme.colors, phClr: placeholder } : undefined)
function listColor(root: SheetSmartArtInstruction | undefined, name: string, index: number, total: number, fallback: string, theme?: SheetSmartArtTheme) {
  const list = child(root, name), values = list?.children.filter(value => /Clr$/.test(value.operation)) ?? []; if (!values.length) return
  const method = list!.attributes.meth ?? 'repeat'
  if (method === 'span' && values.length > 1) {
    const position = (total <= 1 ? 0 : Math.min(total - 1, index) / (total - 1)) * (values.length - 1), left = Math.min(values.length - 1, Math.floor(position)), right = Math.min(values.length - 1, left + 1),
      first = color(values[left], fallback, theme), second = color(values[right], fallback, theme), a = /^#([\da-f]{6})$/i.exec(first.color), b = /^#([\da-f]{6})$/i.exec(second.color)
    if (a && b) { const mix = position - left; return { color: hex([0, 2, 4].map(offset => (parseInt(a[1]!.slice(offset, offset + 2), 16) * (1 - mix) + parseInt(b[1]!.slice(offset, offset + 2), 16) * mix) / 255)), opacity: first.opacity * (1 - mix) + second.opacity * mix } }
  }
  return color(values[method === 'cycle' ? index % values.length : Math.min(index, values.length - 1)], fallback, theme)
}
function themeStyle(reference: SheetSmartArtInstruction | undefined, values: SheetSmartArtInstruction[] | undefined, background?: SheetSmartArtInstruction[]): SheetSmartArtInstruction | undefined {
  const index = number(reference?.attributes.idx, -1)
  return Number.isSafeInteger(index) ? index >= 1001 ? background?.[index - 1001] : index > 0 ? values?.[index - 1] : undefined : undefined
}
function fill(node: SheetSmartArtInstruction | undefined, placeholder: string, theme?: SheetSmartArtTheme): SheetShapeFill | undefined {
  if (!node) return
  if (node.operation === 'noFill') return { kind: 'none' }
  if (node.operation === 'solidFill') return { kind: 'solid', ...color(node, placeholder, theme, placeholder) }
  if (node.operation === 'gradFill') {
    const stops = child(node, 'gsLst')?.children.filter(value => value.operation === 'gs').map(value => ({ position: clamp(number(value.attributes.pos) / 100000), ...color(value, placeholder, theme, placeholder) })) ?? []
    if (stops.length < 2) return
    const path = child(node, 'path'), linear = child(node, 'lin'), focus = child(path, 'fillToRect'), rectangle = focus ? { left: number(focus.attributes.l) / 100000, right: number(focus.attributes.r) / 100000, top: number(focus.attributes.t) / 100000, bottom: number(focus.attributes.b) / 100000 } : undefined
    return { kind: 'gradient', gradient: { kind: path?.attributes.path === 'rect' ? 'diamond' : path ? 'radial' : 'linear', ...(linear ? { angle: number(linear.attributes.ang) / 60000 } : {}), ...(path?.attributes.path === 'circle' || path?.attributes.path === 'rect' || path?.attributes.path === 'shape' ? { path: path.attributes.path } : {}), ...(rectangle ? { focus: rectangle } : {}), stops } }
  }
  if (node.operation === 'pattFill') return { kind: 'pattern', pattern: { preset: node.attributes.prst ?? 'pct5', foreground: color(child(node, 'fgClr'), placeholder, theme, placeholder).color, background: color(child(node, 'bgClr'), '#FFFFFF', theme, placeholder).color } }
}
const fillNode = (node: SheetSmartArtInstruction | undefined) => node?.children.find(value => ['noFill', 'solidFill', 'gradFill', 'pattFill', 'blipFill'].includes(value.operation))
function stroke(node: SheetSmartArtInstruction | undefined, placeholder: string, theme?: SheetSmartArtTheme): SheetShapeStroke | undefined {
  if (!node) return
  const dash = child(node, 'prstDash')?.attributes.val, dashValues: Readonly<Record<string, NonNullable<SheetShapeStroke['dash']>>> = { solid: 'solid', dot: 'roundDot', dash: 'dash', dashDot: 'dashDot', lgDash: 'longDash', lgDashDot: 'longDashDot', lgDashDotDot: 'longDashDotDot', sysDot: 'squareDot', sysDash: 'systemDash', sysDashDot: 'systemDashDot', sysDashDotDot: 'systemDashDotDot' },
    join = node.children.find(value => ['round', 'bevel', 'miter'].includes(value.operation))?.operation
  return { fill: fill(fillNode(node), placeholder, theme) ?? { kind: 'solid', color: placeholder }, width: number(node.attributes.w, 14287.5) / 9525,
    ...(dashValues[dash ?? ''] ? { dash: dashValues[dash!] } : {}), ...(join === 'round' || join === 'bevel' || join === 'miter' ? { join } : {}), ...(node.attributes.cap === 'rnd' ? { cap: 'round' } : node.attributes.cap === 'sq' ? { cap: 'square' } : node.attributes.cap === 'flat' ? { cap: 'flat' } : {}) }
}
function effects(instructions: SheetSmartArtInstruction[], placeholder: string, theme?: SheetSmartArtTheme): SheetShapeEffects {
  const result: SheetShapeEffects = {}
  for (const instruction of instructions) {
    const a = instruction.attributes, c = color(instruction, '#000000', theme, placeholder)
    if (instruction.operation === 'outerShdw' || instruction.operation === 'innerShdw') result.shadow = { kind: instruction.operation === 'innerShdw' ? 'inner' : 'outer', color: c.color, opacity: c.opacity, blur: number(a.blurRad) / 9525, distance: number(a.dist) / 9525, angle: number(a.dir) / 60000, ...(a.sx ? { scaleX: number(a.sx) / 100000 } : {}), ...(a.sy ? { scaleY: number(a.sy) / 100000 } : {}), ...(a.kx ? { skewX: number(a.kx) / 60000 } : {}), ...(a.ky ? { skewY: number(a.ky) / 60000 } : {}), ...(a.rotWithShape !== undefined ? { rotateWithShape: !['0', 'false'].includes(a.rotWithShape) } : {}) }
    else if (instruction.operation === 'glow') result.glow = { color: c.color, opacity: c.opacity, radius: number(a.rad) / 9525 }
    else if (instruction.operation === 'softEdge') result.softEdge = number(a.rad) / 9525
    else if (instruction.operation === 'reflection') result.reflection = { blur: number(a.blurRad) / 9525, distance: number(a.dist) / 9525, direction: number(a.dir) / 60000, startAlpha: number(a.stA, 40000) / 100000, endAlpha: number(a.endA) / 100000, scaleY: number(a.sy, 50000) / 100000 }
    else if (instruction.operation === 'scene3d') {
      const camera = child(instruction, 'camera'), light = child(instruction, 'lightRig'), rotation = (value: SheetSmartArtInstruction | undefined) => { const r = child(value, 'rot'); return r ? { latitude: number(r.attributes.lat) / 60000, longitude: number(r.attributes.lon) / 60000, revolution: number(r.attributes.rev) / 60000 } : undefined }, cameraRotation = rotation(camera), lightRotation = rotation(light)
      result.scene3d = { camera: { preset: camera?.attributes.prst ?? 'orthographicFront', ...(camera?.attributes.fov ? { fieldOfView: number(camera.attributes.fov) / 60000 } : {}), ...(camera?.attributes.zoom ? { zoom: number(camera.attributes.zoom) / 100000 } : {}), ...(cameraRotation ? { rotation: cameraRotation } : {}) }, light: { preset: light?.attributes.rig ?? 'balanced', direction: light?.attributes.dir ?? 'tl', ...(lightRotation ? { rotation: lightRotation } : {}) } }
    } else if (instruction.operation === 'sp3d') {
      const top = child(instruction, 'bevelT'), bottom = child(instruction, 'bevelB'), bevel = (value: SheetSmartArtInstruction) => ({ preset: value.attributes.prst ?? 'circle', width: number(value.attributes.w) / 9525, height: number(value.attributes.h) / 9525 }), extrusion = child(instruction, 'extrusionClr'), contour = child(instruction, 'contourClr')
      result.shape3d = { depth: number(a.extrusionH) / 9525, z: number(a.z) / 9525, material: a.prstMaterial ?? 'warmMatte', ...(a.contourW ? { contourWidth: number(a.contourW) / 9525 } : {}), ...(extrusion ? { extrusionColor: color(extrusion, placeholder, theme, placeholder).color } : {}), ...(contour ? { contourColor: color(contour, placeholder, theme, placeholder).color } : {}), ...(top ? { topBevel: bevel(top) } : {}), ...(bottom ? { bottomBevel: bevel(bottom) } : {}) }
    }
  }
  return result
}
export function resolveSheetSmartArtStyleProgram(data: SheetSmartArtData, labelName: string, index: number, total: number, theme?: SheetSmartArtTheme, text = ''): Partial<SheetShapeData> {
  const quick = label(data.definitions?.quickStyle, labelName), colors = label(data.definitions?.colorStyle, labelName), style = child(quick, 'style'), fillRef = child(style, 'fillRef'), lineRef = child(style, 'lnRef'), fontRef = child(style, 'fontRef'), effectRef = child(style, 'effectRef'),
    fillColor = listColor(colors, 'fillClrLst', index, total, '#4472C4', theme) ?? (fillRef ? color(fillRef, '#4472C4', theme) : undefined),
    lineColor = listColor(colors, 'linClrLst', index, total, fillColor?.color ?? '#4472C4', theme) ?? (lineRef ? color(lineRef, '#4472C4', theme) : undefined),
    fontColor = listColor(colors, 'txFillClrLst', index, total, '#FFFFFF', theme) ?? (fontRef ? color(fontRef, '#FFFFFF', theme) : undefined),
    fillStyle = themeStyle(fillRef, theme?.styleMatrix.fills, theme?.styleMatrix.backgroundFills), lineStyle = themeStyle(lineRef, theme?.styleMatrix.lines), effectStyle = themeStyle(effectRef, theme?.styleMatrix.effects), result: Partial<SheetShapeData> = {}, family = sheetSmartArtThemeFont(theme, fontRef?.attributes.idx, text)
  if (fillRef?.attributes.idx === '0') result.fill = { kind: 'none' }
  else if (fillStyle) { const resolved = fill(fillStyle, fillColor?.color ?? '#4472C4', theme); if (resolved) result.fill = { ...resolved, opacity: (resolved.opacity ?? 1) * (fillColor?.opacity ?? 1) } }
  else if (fillColor) result.fill = { kind: 'solid', ...fillColor }
  if (lineRef?.attributes.idx === '0') result.stroke = { width: 0, fill: { kind: 'none' } }
  else if (lineStyle) { const resolved = stroke(lineStyle, lineColor?.color ?? '#4472C4', theme); if (resolved) result.stroke = { ...resolved, fill: { ...resolved.fill, opacity: (resolved.fill.opacity ?? 1) * (lineColor?.opacity ?? 1) } } }
  else if (lineColor) result.stroke = { fill: { kind: 'solid', ...lineColor }, width: 1.5 }
  if (fontColor || family) result.text = { text: '', ...(fontColor ? { color: fontColor.color } : {}), ...(family ? { fontFamily: family } : {}) }
  const resolvedEffects = effects([...descendants(effectStyle), ...descendants(quick)], color(effectRef, fillColor?.color ?? '#000000', theme).color, theme)
  if (Object.keys(resolvedEffects).length) result.effects = resolvedEffects
  return result
}
