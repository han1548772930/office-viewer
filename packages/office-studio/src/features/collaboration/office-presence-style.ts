import type { DrawCommand, RenderRect } from '../../rendering/contracts'

const cursorColors = ['#8250b5', '#aa3d65', '#087970', '#ad5a07', '#246aa8', '#596b29']

export function officePresenceColor(userId: string): string {
  let hash = 0
  for (const letter of userId) hash = (Math.imul(hash, 31) + letter.codePointAt(0)!) >>> 0
  return cursorColors[hash % cursorColors.length]!
}

export function appendOfficePresenceLabel(commands: DrawCommand[], displayName: string, color: string,
  anchor: Pick<RenderRect, 'x' | 'y'>, clip: RenderRect): void {
  if (anchor.x < clip.x || anchor.x >= clip.x + clip.width || anchor.y < clip.y || anchor.y >= clip.y + clip.height) return
  const height = 17
  const characters = Array.from(displayName)
  const text = characters.length > 24 ? characters.slice(0, 24).join('') + '…' : displayName
  const width = Math.min(clip.width, 12 + Array.from(text).length * 12)
  const x = Math.min(anchor.x, clip.x + clip.width - width)
  const y = anchor.y - height >= clip.y ? anchor.y - height : anchor.y
  commands.push({ kind: 'rect', x, y, width, height, fill: color, clip },
    { kind: 'text', x: x + 5, y: y + height / 2, text, font: '11px "Segoe UI", sans-serif',
      color: '#ffffff', baseline: 'middle', maxWidth: Math.max(1, width - 10), clip })
}
