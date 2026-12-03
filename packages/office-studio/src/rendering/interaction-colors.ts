import { parseColor } from './geometry'

/** Canvas interaction tints use the same resolved color in either backend. */
export function interactionTint(color: string, opacity: number): string {
  const [red, green, blue, alpha] = parseColor(color)
  return `rgba(${Math.round(red * 255)}, ${Math.round(green * 255)}, ${Math.round(blue * 255)}, ${alpha * opacity})`
}
