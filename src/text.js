import { resolveFont, weightName } from './fonts.js'

const FALLBACK = 'Arial, "Yu Gothic", YuGothic, Meiryo, "Hiragino Sans", "Noto Sans CJK JP", "Noto Sans JP", sans-serif'
export const px = font => font.size * 96 / 72
const quote = name => `"${name.replace(/["\\]/g, '\\$&').replace(/[\n\r\f]/g, ' ')}"`
export const cssFont = f => {
  const { family, weight } = resolveFont(f.name)
  const w = f.bold ? 700 : weight, names = [weightName(family, w), weightName(family, 400), f.name, family]
  if (family === 'Calibri') names.push('Carlito') // same widths, common on Linux
  return `${f.italic ? 'italic ' : ''}${w} ${px(f)}px ${names.map(quote).join(', ')}, ${FALLBACK}`
}

const CJK = '\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\p{Script=Hangul}\\u3000-\\u303f\\uff00-\\uffef'
// Characters that may not end a line, and those that may not start one, as measured in Excel.
const OPEN = '（「『【〈《［｛〔￥(\\[{$', STICK = '、。，．・：；？！）」』】〉》］｝〕％℃ー々ゝゞヽヾぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ,.:;?!)\\]}%'
const CHAR = `[${OPEN}]*[${CJK}][${STICK}]*`, WORD = `[^\\s${CJK}-]+(?:-+|[${STICK}]*)`
/**
 * Smallest pieces that may not be broken: a CJK character with its punctuation, a word up to its hyphen, or a run of
 * spaces. Letters stay with a bracket next to them, on either side.
 */
export const UNITS = new RegExp(`(?:${CHAR}|-*${WORD})(?:(?<=[${OPEN}])${CHAR}|(?<=[)\\]}])${WORD})*|-+|\\s+`, 'gu')

export function wrap(ctx, text, width) {
  const lines = []
  for (const paragraph of text.split('\n')) {
    let line = ''
    for (const [unit] of paragraph.matchAll(UNITS)) {
      if (!line || ctx.measureText((line + unit).trimEnd()).width <= width) line += unit
      else { lines.push(line.trimEnd()); line = unit.trimStart() }
      // A single unit wider than the cell is broken by character.
      while (line.length > 1 && ctx.measureText(line.trimEnd()).width > width) {
        const chars = [...line]
        let n = 1
        while (n < chars.length && ctx.measureText(chars.slice(0, n + 1).join('')).width <= width) n++
        if (n >= chars.length) break
        lines.push(chars.slice(0, n).join(''))
        line = chars.slice(n).join('')
      }
    }
    lines.push(line.trimEnd())
  }
  return lines
}

/** Whether the underline of a font is one of the two for accounting: below the descenders, and across the cell for text. */
export const isAccounting = font => /Accounting$/.test(font.underline)
/** Extra height of a line of text, which makes room for an accounting underline. */
export const underlineRoom = font => isAccounting(font) ? Math.round(px(font) * 0.2) : 0

/** Underline and strikethrough; `span`: x and width of the underline where it is not as wide as the text. */
export function drawLines(ctx, font, x, base, width, span = [x, width]) {
  const size = px(font), thick = Math.max(1, size / 15)
  if (font.underline === true) ctx.fillRect(x, base + size * 0.1, width, thick)
  else if (font.underline) {
    // On whole pixels, so that the gap of a double line stays visible.
    const line = Math.round(thick), y = Math.round(base + size * (isAccounting(font) ? 0.28 : 0.1))
    ctx.fillRect(span[0], y, span[1], line)
    if (font.underline.startsWith('double')) ctx.fillRect(span[0], y + 2 * line, span[1], line)
  }
  if (font.strike) ctx.fillRect(x, base - size * 0.32, width, thick)
}
