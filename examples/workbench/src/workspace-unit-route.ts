export interface WorkspaceUnitRoute { unitId: string; type?: 1 | 2 | 'pdf' }
export function workspaceUnitRoute(source: string): WorkspaceUnitRoute | undefined {
  const url = new URL(source), unitId = url.searchParams.get('unit')
  if (!unitId) return
  if (unitId.length > 4096 || /[\u0000-\u001f\u007f]/u.test(unitId)) throw new TypeError('在线文档标识无效。')
  const type = url.searchParams.get('type')
  if (type !== null && type !== '1' && type !== '2' && type !== 'pdf') throw new TypeError('在线文档类型无效。')
  return { unitId, ...(type ? { type: type === 'pdf' ? type : Number(type) as 1 | 2 } : {}) }
}
/** Credentials remain in the authenticated service panel; links carry only
 * the durable Unit identity and its public type. */
export function workspaceUnitLink(source: string, unitId: string, type: 1 | 2 | 'pdf'): string {
  const url = new URL(source)
  url.searchParams.set('unit', unitId); url.searchParams.set('type', String(type)); url.hash = ''
  workspaceUnitRoute(url.href)
  return url.href
}
