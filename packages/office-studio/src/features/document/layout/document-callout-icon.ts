import type { LayoutContainerDecoration, LayoutRect } from './document-layout-types'

/** Relative first-line positioning survives moving a page, table or story fragment. */
export function documentCalloutIconRect(container: LayoutContainerDecoration, measuredWidth = 0): LayoutRect | undefined {
  const config = container.callout
  const direction = container.cellDirection
  const strip = container.verticalFragment
  if (direction && !strip && !(direction === 'btLr' ? container.last : container.first)) return undefined
  if (container.kind !== 'callout' || !config?.showIcon || !config.icon || config.iconSize <= 0
    || !container.first && !strip && container.calloutFirstLineOffset === undefined) return undefined
  const width = Number.isFinite(measuredWidth) ? Math.max(config.iconSize, measuredWidth) : config.iconSize
  const blockStart = (container.calloutFirstLineOffset ?? config.paddingTop) - 3
  if (direction) {
    const left = direction === 'tbRlV' ? container.width - blockStart - config.iconSize : blockStart
    const extent = strip?.extent ?? container.height
    const top = (direction === 'btLr' ? extent - config.paddingLeft - config.iconSize : config.paddingLeft) - (strip?.offset ?? 0)
    if (strip && (top >= container.height || top + config.iconSize <= 0)) return undefined
    return { x: container.x + left, y: container.y + top, width, height: config.iconSize }
  }
  return { x: container.x + config.paddingLeft, y: container.y + blockStart,
    width, height: config.iconSize }
}

export function documentCalloutIconHitRect(container: LayoutContainerDecoration, measuredWidth: number, page: LayoutRect): LayoutRect | undefined {
  const icon = documentCalloutIconRect(container, measuredWidth)
  if (!icon) return undefined
  const clip = container.clip ?? page
  const x = Math.max(icon.x, clip.x, page.x), y = Math.max(icon.y, clip.y, page.y)
  const right = Math.min(icon.x + icon.width, clip.x + clip.width, page.x + page.width)
  const bottom = Math.min(icon.y + icon.height, clip.y + clip.height, page.y + page.height)
  return right > x && bottom > y ? { x, y, width: right - x, height: bottom - y } : undefined
}
