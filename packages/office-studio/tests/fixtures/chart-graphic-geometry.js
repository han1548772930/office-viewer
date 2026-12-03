/** Expand submitted graphic paths so render contracts compare painted geometry,
 * including each disjoint polygon in the registered batch shape. */
export function chartGraphicGeometry(elements) {
  return elements.flatMap(element => element.type === 'group'
    ? chartGraphicGeometry(element.children ?? [])
    : element.type === 'officePolygonBatch'
      ? element.shape.polygons.map(points => ({ ...element, type: 'polygon', shape: { points } }))
      : [element])
}
