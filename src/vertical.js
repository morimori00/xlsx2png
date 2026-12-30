import { shapeLineHeight } from './fonts.js'
import { cssFont, px } from './text.js'
import { isOn, number } from './xml.js'

/**
 * Values of <bodyPr vert>. All lie on their side, by `quarter` turns. `upright`: these letters stand up again, East Asian ones
 * ('ea') or all of them ('all', "stacked"). `ltr`: the first line is the left one.
 */
const DIRECTIONS = new Map([
  ['vert', { quarter: 1 }], ['vert270', { quarter: -1 }],
  ['eaVert', { quarter: 1, upright: 'ea' }], ['mongolianVert', { quarter: 1, upright: 'ea', ltr: true }],
  ['wordArtVertRtl', { quarter: 1, upright: 'all' }], ['wordArtVert', { quarter: 1, upright: 'all', ltr: true }]
])

/** How the attributes of a <bodyPr> turn the text, null for level text. `angle` in degrees; `level` when it ignores how the shape is turned and flipped. */
export function readTurn({ vert, rot, upright }) {
  const direction = DIRECTIONS.get(vert), level = isOn(upright), angle = number(rot, 0) / 60000 % 360
  return direction || level || angle ? { ...direction, level, angle } : null
}

/**
 * Turns the canvas for the text of a box of w x h px, and gives what is then to be drawn as level text: [box, w, h].
 * The insets belong to the sides of the shape, however the text runs. What is left between them turns around its middle.
 */
export function turnBox(ctx, box, w, h, [padX, padY]) {
  const { inset: [l, t, r, b], rotation, clip, turn: { quarter, angle, level } } = box
  if (level) {
    // As in Excel, everything else then applies as if the shape were not turned. One on its side has the room it now takes.
    ctx.translate(w / 2, h / 2)
    ctx.rotate(-rotation * Math.PI / 180)
    if ((rotation % 180 + 180 + 45) % 180 >= 90) [w, h, padX, padY] = [h, w, padY, padX]
    ctx.translate(-w / 2, -h / 2)
  }
  let width = Math.max(1, w - l - r - 2 * padX), height = Math.max(1, h - t - b - 2 * padY)
  ctx.translate(l + padX + width / 2, t + padY + height / 2)
  ctx.rotate(angle * Math.PI / 180)
  if (clip) {
    ctx.beginPath()
    ctx.rect(-width / 2 - l, -height / 2 - t, width + l + r, height + t + b)
    ctx.clip()
  }
  if (quarter) {
    ctx.rotate(quarter * Math.PI / 2)
    ;[width, height] = [height, width]
  }
  ctx.translate(-width / 2, -height / 2)
  return [{ ...box, inset: [0, 0, 0, 0], clip: false }, width, height]
}

// Letters that stand upright in East Asian vertical text, as in Unicode's UAX #50. Among them, brackets, dashes and
// the like lie on their side, and some small ones move to the upper right of their square.
const EAST = '\\xa7\\xb1\\xbc-\\xbe\\xd7\\xf7\\u1100-\\u11ff\\u203b\\u2460-\\u24ff\\u25a0-\\u2793\\u2e80-\\ua4cf\\ua960-\\ua97f\\uac00-\\ud7ff\\ue000-\\ufaff\\ufe10-\\ufe1f\\ufe30-\\ufe6f\\uff01-\\uff60\\uffe0-\\uffe7\\u{1f000}-\\u{3ffff}'
const PIECES = { ea: new RegExp(`[${EAST}]\\p{M}*|[^${EAST}]+`, 'gu'), all: /[^]\p{M}*/gu }
const SQUARE = new RegExp(`^[${EAST}]`, 'u')
const LYING = /^[\u3008-\u3011\u3014-\u301f\u3030\u30a0ー（）：；＜＝＞［］＿｛｜｝～｟｠－￣]/
const STOP = /^[、。，．]/, SMALL = /^[ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶㇰ-ㇿ]/

/** The parts of a text that are drawn as one, with their length along the line. `measure(ctx, font, text)` gives the width of level text. */
const pieces = (ctx, font, text, upright, measure) => (text.match(PIECES[upright]) ?? []).map(piece => {
  const square = SQUARE.test(piece)
  return { piece, square, length: square ? px(font) + (font.spacing ?? 0) : upright === 'all' ? shapeLineHeight(font) : measure(ctx, font, piece) }
})

export const verticalLength = (ctx, font, text, upright, measure) => pieces(ctx, font, text, upright, measure).reduce((sum, p) => sum + p.length, 0)

/** Draws text along a line that lies on its side, with some letters upright on its `middle` and the others on its `base`. */
export function drawVertical(ctx, font, text, x, middle, base, upright, measure) {
  const size = px(font), all = pieces(ctx, font, text, upright, measure)
  ctx.font = cssFont(font)
  for (const { piece, square, length } of all) {
    if (!square && upright === 'ea') ctx.fillText(piece, x, base)
    else if (piece.trim()) {
      const { width, fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText(piece)
      const [dx, dy] = STOP.test(piece) ? [(width + size) / 2 - size * 0.4, -size * 0.6] : SMALL.test(piece) ? [size * 0.1, -size * 0.1] : [0, 0]
      ctx.save()
      ctx.translate(x + length / 2, middle)
      if (!LYING.test(piece)) ctx.rotate(-Math.PI / 2)
      // The square of an East Asian letter reaches from 0.12 em below its base line to 0.88 above.
      ctx.fillText(piece, dx - width / 2, dy + (square ? size * 0.38 : (ascent - descent) / 2))
      ctx.restore()
    }
    x += length
  }
}
