/** Office font sizes use points; Canvas font declarations use CSS pixels (96 dpi). */
export function canvasFontMatches(font, pointSize, family) {
  const pixels = Number(font.match(/(\d+(?:\.\d+)?)px/u)?.[1])
  return Number.isFinite(pixels) && Math.abs(pixels - pointSize * 96 / 72) < .001 && font.includes(family)
}
