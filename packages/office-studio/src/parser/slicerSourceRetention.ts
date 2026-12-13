import { array, record, text } from './validation.ts'

/** Keep source indexes, not a second copy of the XML in the Worker DTO. A
 * bound view later deleted by the user must not become an orphan on export.
 * A shared native view part or group anchor is an indivisible source fragment. */
export function unboundSlicerFragments(native: Record<string, unknown>, bound: ReadonlySet<Record<string, unknown>>) {
  const paths = new Set<string>(), referenced = new Set<string>()
  for (const collection of [native.views, native.caches]) {
    for (const input of array(collection)) {
      const item = record(input), path = text(item.partPath)
      if (!path) continue
      referenced.add(path)
      if (!bound.has(item)) paths.add(path)
    }
  }
  const indexes = (value: unknown, include: (item: Record<string, unknown>, index: number) => boolean) =>
    array(value).flatMap((input, index) => {
      const item = record(input)
      return text(item.xml) && include(item, index) ? [index] : []
    })
  const parts = indexes(native.parts, item => paths.has(text(item.path)) || !referenced.has(text(item.path)))
  // A live control may still carry an unresolvable compatibility branch.
  // Preserve its anchor as inert source without creating an extra active view.
  const brokenOwners = new Set<string>()
  for (const [owner, graph] of Object.entries(record(native.drawingDependencies))) {
    const source = record(graph)
    if (array(source.missingIds).length || array(source.missingContentTypes).length
      || Object.keys(record(source.missingTargets)).length) brokenOwners.add(owner)
  }
  const drawings = indexes(native.drawings, item => !bound.has(item) || brokenOwners.has(text(item.owner)))
  const owners = new Set(parts.map(index => text(record(array(native.parts)[index]).owner)))
  const detached = new Set(array(native.detachedExtensions))
  const extensions = indexes(native.extensions, (item, index) => owners.has(text(item.owner)) || detached.has(index))
  if (!parts.length && !drawings.length && !extensions.length) return undefined
  return { parts, drawings, extensions, styles: indexes(native.styles, () => true) }
}
