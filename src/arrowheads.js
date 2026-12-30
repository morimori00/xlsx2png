// Ends of lines. The standard only names their types and sizes; the numbers here were read from drawings that Office exported
// as SVG. They count in line widths, but at least in 2 pt, for sizes sm, med, lg. The open arrow has numbers of its own.
const SIZE = [2, 3, 5], OPEN_WIDTH = [2.5, 3.5, 5], OPEN_LENGTH = [2, 3, 4.5]
const TYPES = ['triangle', 'stealth', 'diamond', 'oval', 'arrow']

/** { type, w, len } of an <a:headEnd> or <a:tailEnd>, with w and len as indexes of the sizes; false for no arrowhead. */
export function readEnd(node) {
  const { type = 'none', w, len } = node?.attrs ?? {}, size = name => name === 'sm' ? 0 : name === 'lg' ? 2 : 1
  return type !== 'none' && { type: TYPES.includes(type) ? type : 'triangle', w: size(w), len: size(len) }
}

/** Shape of an end in px: its length and width, and how far from the end of the path the line itself stops. */
function measure({ type = 'triangle', w = 1, len = 1 }, lineWidth) {
  const unit = Math.max(lineWidth, 8 / 3), open = type === 'arrow'
  const length = (open ? OPEN_LENGTH : SIZE)[len] * unit, width = (open ? OPEN_WIDTH : SIZE)[w] * unit
  // The outer tip of the open arrow is where the path ends, so its strokes meet a little before that.
  const stop = { triangle: length - unit / 2, stealth: length * 2 / 3, arrow: lineWidth * Math.hypot(length, width / 2) / width }[type] ?? 0
  return { type, length, width, stop }
}

export const endSize = (end, lineWidth) => end ? measure(end, lineWidth) : { length: 0, stop: 0 }

/** Draws an end at x, y, where the path arrives in the direction `angle`. */
export function drawEnd(ctx, end, x, y, angle, { line, lineWidth }) {
  if (!end) return
  const { type, length, width, stop } = measure(end, lineWidth), half = width / 2
  const path = points => { for (const [i, p] of points.entries()) i ? ctx.lineTo(...p) : ctx.moveTo(...p) }
  ctx.save()
  ctx.translate(x, y)
  ctx.rotate(angle)
  ctx.beginPath()
  if (type === 'arrow') {
    path([[-stop - length, -half], [-stop, 0], [-stop - length, half]])
    ctx.strokeStyle = line
    ctx.lineWidth = lineWidth
    ctx.lineCap = 'round'
    ctx.stroke()
  } else {
    if (type === 'oval') ctx.ellipse(0, 0, length / 2, half, 0, 0, 2 * Math.PI)
    else if (type === 'diamond') path([[length / 2, 0], [0, half], [-length / 2, 0], [0, -half]])
    else path([[0, 0], [-length, half], ...type === 'stealth' ? [[-stop, 0]] : [], [-length, -half]])
    ctx.fillStyle = line
    ctx.fill()
  }
  ctx.restore()
}
