import { lineHeight } from './fonts.js'
import { cssFont, drawLines, wrap } from './text.js'

const PAD = 3 // px before and after a line
const GAP = 2 // px between the text and a leaning edge
const DROP = 2.5 // px by which the base line is lower than in level text, as measured in pictures of Excel

/** The angle of cell text in radians, positive when it rises; 0 for text that is level, turned by 90 degrees or stacked. */
export function angleOf({ h, rotation }) {
  if (!(rotation >= 1 && rotation <= 179) || (rotation > 89 && rotation < 91) || h === 'fill' || h === 'centerContinuous') return 0
  return (rotation < 90 ? rotation : 90 - rotation) * Math.PI / 180
}

/** General text touches the edge of its row with its lower end; numbers and logical values stay where they are. */
const sideOf = (type, h, angle) => h === 'general' ? { n: 'right', b: 'center', e: 'center' }[type] ?? (angle > 0 ? 'left' : 'right')
  : { right: 'right', center: 'center', distributed: 'center' }[h] ?? 'left'

/**
 * Lines of text at an angle: `along` and `down` are the start of each on axes that are turned with the text. The box
 * around them has the same origin. Every line starts further along than the one before, so that they stay side by side in the row.
 */
function layoutLines(ctx, { type, text, style: { font, align } }, angle, height) {
  const sin = Math.sin(angle), cos = Math.cos(angle), steep = Math.abs(sin), line = lineHeight(font), h = sideOf(type, align.h, angle)
  ctx.font = cssFont(font)
  const wraps = type === 's' && (align.wrap || align.h === 'justify' || align.h === 'distributed')
  // In a row that is too low for a line, half its height decides.
  const room = Math.max(1, Math.max(height - line * cos, height / 2) / steep - 2 * PAD + 1)
  const lines = (wraps ? wrap(ctx, text, room) : [text.replaceAll('\n', '')]).map((text, i) => {
    const width = ctx.measureText(text).width, whole = width + 2 * PAD
    return { text, width, down: i * line, along: i * line * cos / sin + PAD - (h === 'left' ? 0 : h === 'right' ? whole : whole / 2) }
  })
  let left = Infinity, right = -Infinity, top = Infinity, bottom = -Infinity
  for (const { along, down, width } of lines) {
    for (const p of [along - PAD, along + width + PAD]) {
      for (const q of [down, down + line]) {
        const x = p * cos + q * sin, y = q * cos - p * sin
        left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y)
      }
    }
  }
  return { lines, h, line, left, right, top, bottom }
}

/** Height of a row that shows the whole text. */
export function angledHeight(ctx, cell, angle) {
  const { top, bottom } = layoutLines(ctx, cell, angle, Infinity)
  return Math.round(bottom - top)
}

/** How far the top of a cell is shifted to the right: the sides of a cell with a border lean with its text. The bottom stays. */
export function leanOf({ h, style: { align, border } }) {
  const angle = angleOf(align)
  return angle && (border.left || border.right || border.top || border.bottom) ? h / Math.tan(angle) : 0
}

/** Places text in its cell or, if that leans, between the leaning sides. Only the row cuts it off, not the neighbours. */
export function layoutAngled(ctx, box, angle) {
  const { x, y, w, h: height, style: { align } } = box, block = layoutLines(ctx, box, angle, height), { h, lines, line } = block
  const oy = align.v === 'top' || align.v === 'justify' ? y - block.top : align.v === 'bottom' ? y + height - block.bottom : y + (height - block.top - block.bottom) / 2
  let left = block.left, right = block.right, pad = align.indent * 9, shift = 0
  if (leanOf(box)) {
    // Measured along the lower edge, where lines that run along the sides of the cell meet it.
    const ends = [0, lines.length * line / Math.sin(angle)]
    left = Math.min(...ends); right = Math.max(...ends); pad += GAP
    shift = (y + height - oy) / Math.tan(angle) - DROP / Math.sin(angle)
  }
  const ox = shift + (h === 'left' ? x + pad - left : h === 'right' ? x + w - pad - right : x + (w - left - right) / 2)
  // What the row cuts off does not count: the lower side of the text ends at the upper or at the lower edge.
  const cut = ox + (oy - (angle > 0 ? y : y + height)) / Math.tan(angle) + Math.max(0, lines.length * line / Math.sin(angle))
  return { ...box, angle, lines, line, ox, oy, right: Math.min(ox + block.right, cut) }
}

export function drawAngled(ctx, { y, h, angle, lines, line, ox, oy, style: { font } }) {
  ctx.save()
  ctx.beginPath()
  ctx.rect(-1, y, 1e6, h)
  ctx.clip()
  ctx.translate(ox, oy)
  ctx.rotate(-angle)
  ctx.font = cssFont(font)
  ctx.fillStyle = font.color
  ctx.textAlign = 'left'
  const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
  for (const { text, width, along, down } of lines) {
    const base = down + (line - ascent - descent) / 2 + ascent + DROP
    ctx.fillText(text, along, base)
    drawLines(ctx, font, along, base, width)
  }
  ctx.restore()
}

/**
 * Finds the boxes with a side that leans, from left to right, and gives each `lean`: the shift of its upper left and
 * right corner, and the boxes next to it. A side between two boxes leans with the right one, or else with the left one.
 */
export function leaningBoxes(boxes) {
  const leans = new Map(boxes.map(b => [b, leanOf(b)]).filter(([, lean]) => lean))
  if (!leans.size) return []
  const key = (r, x) => `${r},${x}`, starts = new Map(boxes.map(b => [key(b.r, b.x), b])), ends = new Map(boxes.map(b => [key(b.r, b.x + b.w), b]))
  const found = []
  for (const b of boxes) {
    const own = leans.get(b), [before, after] = [ends.get(key(b.r, b.x)), starts.get(key(b.r, b.x + b.w))].map(n => n?.h === b.h ? n : null)
    const left = own ?? leans.get(before) ?? 0, right = leans.get(after) ?? own ?? 0
    if (left || right) found.push(Object.assign(b, { lean: { own: !!own, left, right, before, after } }))
  }
  return found.sort((a, b) => a.r - b.r || a.x - b.x)
}

/** Fills a box between its sides. They may meet below its upper edge. */
export function fillLeaning(ctx, { x, y, w, h, lean: { left, right }, style: { fill } }) {
  if (!fill) return
  const height = left - right > w ? w / (left - right) : 1
  ctx.fillStyle = fill
  ctx.beginPath()
  ctx.moveTo(x, y + h + 1)
  ctx.lineTo(x, y + h)
  ctx.lineTo(x + left * height, y + h - h * height)
  ctx.lineTo(x + w + 1 + right * height, y + h - h * height)
  ctx.lineTo(x + w + 1, y + h)
  ctx.lineTo(x + w + 1, y + h + 1)
  ctx.fill()
}
