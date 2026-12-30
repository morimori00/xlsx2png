import { wraps } from './align.js'
import { lineHeight, SCRIPTS } from './fonts.js'
import { richLines } from './rich.js'
import { visualOrder } from './rtl.js'
import { cssFont, drawLines, px, underlineRoom, wrap } from './text.js'

const MAX_LINES = 60, MAX_LENGTH = 16384 // ponytail: lines of a text, which stand next to each other, and px of each; nobody reads more
const PAD = 3 // px before and after a line
const GAP = 2 // px between the text and a leaning edge
const DROP = 2.5 // px by which the base line is lower than in level text, as measured in pictures of Excel

/** The angle of cell text in radians, positive when it rises; 0 for text that is level, turned by 90 degrees or stacked. */
export function angleOf({ rotation }) {
  if (!(rotation >= 1 && rotation <= 179) || (rotation > 89 && rotation < 91)) return 0
  return (rotation < 90 ? rotation : 90 - rotation) * Math.PI / 180
}

/** General text and numbers touch the edge of their row with their lower end; logical values and errors stay in the middle. */
const sideOf = (type, h, angle) => h === 'general' ? { b: 'center', e: 'center' }[type] ?? (angle > 0 ? 'left' : 'right')
  : { right: 'right', center: 'center', centerContinuous: 'center', distributed: 'center' }[h] ?? 'left'

/**
 * Lines of text at an angle: `along` and `down` are the start of each on axes that are turned with the text. The box
 * around them has the same origin. Every line starts further along than the one before, so that they stay side by side in the row.
 */
function layoutLines(ctx, cell, angle, height) {
  const { type, text, runs, style: { font, align } } = cell
  const sin = Math.sin(angle), cos = Math.cos(angle), steep = Math.abs(sin), h = sideOf(type, align.h, angle), wrapped = type === 's' && wraps(align)
  const lineOf = size => lineHeight({ ...font, size }) + underlineRoom({ ...font, size })
  let size = font.size
  // In a row that is too low for a line, half its height decides.
  const room = height === Infinity ? height : Math.max(1, Math.min(MAX_LENGTH, Math.max(height - lineOf(size) * cos, height / 2) / steep - 2 * PAD + 1))
  const layout = () => {
    ctx.font = cssFont({ ...font, size })
    return runs ? richLines(ctx, { ...cell, style: { align, font: { ...font, size } } }, { ratio: size / font.size, width: wrapped ? room : undefined, room: MAX_LINES })
      : (wrapped ? wrap(ctx, text, room, MAX_LINES) : [text.replaceAll('\n', '')]).map(text => ({ text, width: ctx.measureText(height === Infinity ? text.slice(0, 4000) : text).width })) // enough for the highest row
  }
  let found = layout()
  if (align.shrink && !wrapped && found[0].width > room) { size = Math.max(1, size * room / found[0].width); found = layout() }
  const line = runs ? Math.max(...found.map(l => l.height)) : lineOf(size)
  const lines = found.map((l, i) => {
    const whole = l.width + 2 * PAD
    return { ...l, down: i * line, along: i * line * cos / sin + PAD - (h === 'left' ? 0 : h === 'right' ? whole : whole / 2) }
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
  return { lines, h, line, size, left, right, top, bottom }
}

/** Height of a row that shows the whole text. */
export function angledHeight(ctx, cell, angle) {
  const { top, bottom } = layoutLines(ctx, cell, angle, Infinity)
  return Math.round(bottom - top)
}

/** How far the top of a cell is shifted to the right: its sides lean with its text if it has a border, but not one at the bottom only. The bottom stays, and so do merged cells. */
export function leanOf({ h, m, style: { align, border } }) {
  const angle = angleOf(align)
  return angle && !m && (border.left || border.right || border.top) ? h / Math.tan(angle) : 0
}

/** Places text in its cell or, if that is `bordered`, by itself or by a neighbour, between leaning sides. Only the row cuts it off, not the neighbours. */
export function layoutAngled(ctx, box, angle) {
  const { x, y, w, h: height, style: { align } } = box, block = layoutLines(ctx, box, angle, height), { h, lines, line, size } = block
  const oy = align.v === 'top' || align.v === 'justify' ? y - block.top : align.v === 'bottom' ? y + height - block.bottom : y + (height - block.top - block.bottom) / 2
  let left = block.left, right = block.right, pad = align.indent * 9, shift = 0
  if (box.bordered) {
    // Measured along the lower edge, where lines that run along the sides of the cell meet it.
    const ends = [0, lines.length * line / Math.sin(angle)]
    left = Math.min(...ends); right = Math.max(...ends); pad += GAP
    shift = (y + height - oy) / Math.tan(angle) - DROP / Math.sin(angle)
  }
  const ox = shift + (h === 'left' ? x + pad - left : h === 'right' ? x + w - pad - right : x + (w - left - right) / 2)
  // What the row cuts off does not count: the lower side of the text ends at the upper or at the lower edge.
  const cut = ox + (oy - (angle > 0 ? y : y + height)) / Math.tan(angle) + Math.max(0, lines.length * line / Math.sin(angle))
  return { ...box, angle, lines, line, size, ox, oy, right: Math.min(ox + block.right, cut) }
}

export function drawAngled(ctx, { y, h, angle, lines, line, size, ox, oy, rtl, style }) {
  const font = { ...style.font, size }, plain = { ...font, script: undefined }
  ctx.save()
  ctx.beginPath()
  ctx.rect(-1, y, 1e6, h)
  ctx.clip()
  ctx.translate(ox, oy)
  ctx.rotate(-angle)
  ctx.textAlign = 'left'
  if (rtl) ctx.direction = 'rtl'
  for (const { text, parts = [{ text, font, css: cssFont(font) }], width, font: highest = plain, along, down } of lines) {
    ctx.font = cssFont({ ...highest, script: undefined })
    const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
    const base = down + (line - underlineRoom(highest) - ascent - descent) / 2 + ascent + DROP
    let x = along
    for (const part of visualOrder(parts, !!rtl)) {
      const { script } = part.font, at = script ? base - SCRIPTS[script].rise * px({ ...part.font, script: undefined }) : base, wide = part.width ?? width
      ctx.font = part.css
      ctx.fillStyle = part.font.color
      ctx.fillText(part.text, x, at)
      drawLines(ctx, part.font, x, at, wide)
      x += wide
    }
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

/** Fills a box between its sides. They may meet below its upper edge. A level box is not made smaller by its neighbours: those lie over it. */
export function fillLeaning(ctx, { x, y, w, h, lean, style: { fill } }, paintFill) {
  if (!fill) return
  const left = lean.own ? lean.left : Math.min(0, lean.left), right = lean.own ? lean.right : Math.max(0, lean.right)
  const height = left - right > w ? w / (left - right) : 1
  ctx.beginPath()
  ctx.moveTo(x, y + h + 1)
  ctx.lineTo(x, y + h)
  ctx.lineTo(x + left * height, y + h - h * height)
  ctx.lineTo(x + w + 1 + right * height, y + h - h * height)
  ctx.lineTo(x + w + 1, y + h)
  ctx.lineTo(x + w + 1, y + h + 1)
  if (typeof fill === 'string') { ctx.fillStyle = fill; ctx.fill(); return }
  ctx.save()
  ctx.clip()
  paintFill(fill, x + Math.min(0, left), y, w + 1 + Math.max(0, right) - Math.min(0, left), h + 1)
  ctx.restore()
}
