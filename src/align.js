import { CJK } from './text.js'

const STRETCH = ['justify', 'distributed']
export const stretches = value => STRETCH.includes(value)
/** Justified and distributed text is wrapped even without `wrapText`, in both directions, and filled text never. */
export const wraps = align => align.h !== 'fill' && (align.wrap || stretches(align.h) || stretches(align.v))

// East Asian characters move apart one by one, also half-width ones and their voicing marks; other text only at its spaces.
const EAST = `[${CJK}\\u3040-\\u30ff]\\p{M}*`, PIECES = new RegExp(`${EAST}|[^\\s${CJK}\\u3040-\\u30ff]+|\\s+`, 'gu'), HAS_EAST = new RegExp(EAST, 'u')

/** The pieces of a line as [text, x], set apart to fill `width`; null if there is nothing to set apart. */
function stretch(ctx, line, width, ends) {
  const pieces = []
  let x = 0
  for (const [text] of line.matchAll(PIECES)) {
    if (text.trim() || text[0] === '\u3000') pieces.push([text, x])
    x += ctx.measureText(text).width
  }
  // "Justify distributed" leaves the same space at both ends, but not around text that is only set apart at its spaces.
  const outer = ends && HAS_EAST.test(line) ? 1 : 0, gap = (width - x) / (pieces.length - 1 + 2 * outer)
  return pieces.length > 1 && gap >= 0 ? pieces.map(([text, x], i) => [text, x + (i + outer) * gap]) : null
}

/** For each line of the wrapped paragraphs its pieces, or null where it is drawn as it is. */
export const stretchLines = (ctx, paragraphs, width, how, lastLine) => paragraphs.flatMap(lines => lines.map((line, i) =>
  how === 'distributed' || lastLine || i < lines.length - 1 ? stretch(ctx, line, width, how === 'distributed' && lastLine) : null))

/** As many whole copies of a text as fit, at least one. */
export function repeat(ctx, text, width) {
  const n = Math.floor(Math.min(width / Math.max(1, ctx.measureText(text).width), 32767 / text.length)) // at least 1 px each: some have no width
  return n > 1 ? text.repeat(n) : text
}
