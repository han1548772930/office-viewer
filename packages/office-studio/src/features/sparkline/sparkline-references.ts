import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import type { SparklineSpec } from '../../domain/model.ts'
import { readSparklineDateAxis } from './sparkline-date-axis.ts'

const XM = 'http://schemas.microsoft.com/office/excel/2006/main'

/** ONLYOFFICE core/OOXML/XlsxFormat/Worksheets/Sparkline.cpp (17bd0351):
 * member data and the group's date axis have separate xm:f sources. Structural
 * edits must transform both, retaining colors and unrelated native extensions. */
export function mapSparklineReferences(spec: SparklineSpec, transform: (source: string) => string): SparklineSpec {
  const sourceRange = transform(spec.sourceRange), date = readSparklineDateAxis(spec)
  const dateSource = date && transform(date.source)
  if (!date || dateSource === date.source) return sourceRange === spec.sourceRange ? spec : { ...spec, sourceRange }
  const root = new DOMParser({ onError: (_level, message) => { throw new Error(message) } })
    .parseFromString(spec.officeSource!.groupXml, 'application/xml').documentElement!
  for (let index = 0; index < root.childNodes.length; index++) {
    const node = root.childNodes.item(index)
    if (node?.nodeType === 1 && 'localName' in node && node.localName === 'f' && node.namespaceURI === XM) node.textContent = dateSource!
  }
  const next = { ...spec, sourceRange, officeSource: { ...spec.officeSource!, groupXml: new XMLSerializer().serializeToString(root) } }
  readSparklineDateAxis(next)
  return next
}
