import type { LayoutContainerDecoration, LayoutRect } from './document-layout-types'

/** Relative first-line positioning survives moving a page, table or story fragment. */
export function documentCalloutIconRect(container: LayoutContainerDecoration, measuredWidth = 0): LayoutRect | undefined {
  const config = container.callout
  if (container.kind !== 'callout' || !config?.showIcon || !config.icon || config.iconSize <= 0
    || !container.first && container.calloutFirstLineOffset === undefined) return undefined
  const width = Number.isFinite(measuredWidth) ? Math.max(config.iconSize, measuredWidth) : config.iconSize
  return { x: container.x + config.paddingLeft, y: container.y + (container.calloutFirstLineOffset ?? config.paddingTop) - 3,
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
