/** Word nonbreaking characters retain their original UTF-16 source text.
 * ONLYOFFICE Word stores no-break hyphen as a text glyph with its break flag
 * cleared; the local parser normalizes the same w:noBreakHyphen to U+2011. */
const glue = /[\u00a0\u202f\u2011]/u
const joiner = /[\u2060\ufeff]/u

export function documentLineBreakForbidden(before: string, after: string): boolean {
  const left = [...before].at(-1) ?? '', right = [...after][0] ?? ''
  if (!left || !right || /[\n\r\u2028\t]/u.test(left + right)) return false
  // The discretionary opportunity belongs after SHY, never before it.
  if (right === '\u00ad') return true
  if (joiner.test(left) || joiner.test(right)) return true
  if (glue.test(left)) return true
  // A preceding ordinary space/hyphen is still an explicit break opportunity.
  return glue.test(right) && !/[ \-\u2010]/u.test(left)
}

export function documentWordJoiningCharacter(text: string): boolean {
  return glue.test(text) || joiner.test(text)
}

