/** Electronic signature input geometry. Certificate signatures are a separate
 * format: this data describes the visual form value only.
 * Behavior: ONLYOFFICE web-apps PdfSignDialog.js / DocumentHolderExt.js,
 * f79972a400c3a696490094961772d1f86fac1b82 (upload, draw, type, undo, clear). */
export interface DocumentSignaturePoint { x: number; y: number }
export interface DocumentSignatureStroke { points: DocumentSignaturePoint[]; color: string; width: number }
export type DocumentSignatureArtwork =
  | { kind: 'draw'; strokes: readonly DocumentSignatureStroke[] }
  | { kind: 'type'; text: string; font: string; color: string; bold?: boolean; italic?: boolean }

export function validateDocumentSignatureArtwork(artwork: DocumentSignatureArtwork): void {
  const color = (value: string) => { if (!/^#[\da-f]{6}$/i.test(value)) throw new TypeError('签名颜色无效。') }
  if (artwork.kind === 'type') {
    if (typeof artwork.text !== 'string' || !artwork.text.trim() || artwork.text.length > 256 || /[\r\n\u0000-\u001f]/u.test(artwork.text)) throw new RangeError('请输入 1 到 256 个字符的签名。')
    if (typeof artwork.font !== 'string' || !artwork.font.trim() || artwork.font.length > 256 || /[\r\n\u0000-\u001f]/u.test(artwork.font)) throw new TypeError('签名字体无效。')
    color(artwork.color); return
  }
  if (artwork.kind !== 'draw' || !Array.isArray(artwork.strokes) || !artwork.strokes.length || artwork.strokes.length > 512) throw new RangeError('请先绘制签名。')
  let points = 0
  for (const stroke of artwork.strokes) {
    color(stroke.color)
    if (!Number.isFinite(stroke.width) || stroke.width < 0.5 || stroke.width > 12 || !Array.isArray(stroke.points) || !stroke.points.length) throw new TypeError('签名笔画无效。')
    points += stroke.points.length
    if (points > 16384 || stroke.points.some((point: DocumentSignaturePoint) => !Number.isFinite(point.x) || !Number.isFinite(point.y) || point.x < 0 || point.x > 1 || point.y < 0 || point.y > 1)) throw new RangeError('签名笔画超过画布或点数预算。')
  }
}
