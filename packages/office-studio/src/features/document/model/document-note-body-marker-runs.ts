import type { InlineRun } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

const invalidSource = () => new RangeError('注释正文标记的剥离来源无效。')

/** The parser already removed an annotated native note body mark from text;
 * its owner note writes the mark separately. Do not let that source-only flag
 * turn ordinary text beside the mark into an unsupported deletion payload. */
export function documentNoteBodyRunsWithoutSourceMarker(kind: 'footnote' | 'endnote' | undefined, runs: readonly InlineRun[]): readonly InlineRun[] {
  const groups = new Map<number, InlineRun[]>()
  for (const run of runs) {
    if (run.metadata?.noteBodyMarker == null) continue
    const source = run.metadata?.officeParsedRunSource
    if (!source || typeof source !== 'object' || Array.isArray(source) || Reflect.get(source, 'version') !== 1) throw invalidSource()
    const index = Reflect.get(source, 'index')
    if (typeof index !== 'number' || !Number.isSafeInteger(index) || index < 0) throw invalidSource()
    const group = groups.get(index) ?? []; group.push(run); groups.set(index, group)
  }
  return runs.map(run => {
    const marker = run.metadata?.noteBodyMarker
    if (marker === undefined || marker === null) return run
    if (kind === undefined || !marker || typeof marker !== 'object' || Array.isArray(marker)
      || Reflect.get(marker, 'version') !== 1 || Reflect.get(marker, 'kind') !== kind
      || typeof Reflect.get(marker, 'text') !== 'string' || Reflect.get(marker, 'text').length > 4096
      || Reflect.get(marker, 'id') !== undefined && (typeof Reflect.get(marker, 'id') !== 'string' || !Reflect.get(marker, 'id').trim())) throw invalidSource()
    const index = (run.metadata!.officeParsedRunSource as { index: number }).index
    const group = groups.get(index)!
    if (group.some(candidate => !equivalentModelData(candidate.metadata?.noteBodyMarker, marker))) throw invalidSource()
    const removed = group[0]!.metadata?.officeNoteBodyMarkerSource
    if (!removed || typeof removed !== 'object' || Array.isArray(removed) || Reflect.get(removed, 'version') !== 1
      || Reflect.get(removed, 'text') !== Reflect.get(marker, 'text') || Reflect.get(removed, 'length') !== Reflect.get(marker, 'text').length
      || Reflect.get(removed, 'id') !== Reflect.get(marker, 'id')
      || group.slice(1).some(candidate => candidate.metadata?.officeNoteBodyMarkerSource !== undefined
        && !equivalentModelData(candidate.metadata.officeNoteBodyMarkerSource, removed))) throw invalidSource()
    const { noteBodyMarker: _marker, ...metadata } = run.metadata ?? {}
    return { ...run, metadata }
  })
}

