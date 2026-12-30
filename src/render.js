import { drawBar, drawIcon } from './conditional.js'
import { drawShape } from './drawing.js'
import { lineHeight } from './fonts.js'
import { cssFont, drawLines, px, wrap } from './text.js'

const MAX_SIDE = 16384, MAX_AREA = 268435456
// ponytail: text running past the last column gets at most this many extra columns; raise it if long titles are cut
const MAX_EXTRA_COLS = 20
const PAD = 3 // px between the cell edge and its text
const WEIGHT = { hair: 1, dotted: 2, dashDotDot: 3, dashDot: 4, dashed: 5, thin: 6, slantDashDot: 8, mediumDashDotDot: 7, mediumDashDot: 8, mediumDashed: 9, medium: 10, thick: 11, double: 12 }
const DASH = { hair: [1, 1], dotted: [2, 2], dashDotDot: [6, 2, 2, 2, 2, 2], dashDot: [6, 2, 2, 2], dashed: [4, 2] }
const thickness = s => s === 'double' || s === 'thick' ? 3 : /^(medium|slant)/.test(s) ? 2 : 1
const dashes = s => DASH[s] ?? DASH[s.replace(/^(medium|slant)D/, 'd')]

/** Text for a number in `width` px: as is, General rounded to fit, or "###". */
function fitNumber(ctx, { text, value }, width) {
  // Substitute fonts are often a little wider than the original, so allow squeezing before giving up.
  const fits = (s, slack = 1) => ctx.measureText(s).width <= width * slack
  if (fits(text)) return text
  if (value !== undefined) {
    if (Math.abs(value) >= 1e-4 && Math.abs(value) < 1e11) {
      for (let d = 9; d >= 0; d--) { const s = String(+value.toFixed(d)); if (fits(s, d ? 1 : 1.2)) return s }
    }
    for (let d = 5; d >= 0; d--) {
      const s = value.toExponential(d).replace(/e([+-])(\d)$/, 'e$10$2').replace('e', 'E')
      if (fits(s)) return s
    }
  }
  if (fits(text, 1.2)) return text
  return '#'.repeat(Math.max(1, Math.floor(width / ctx.measureText('#').width)))
}

export function renderSheet(sheet, createCanvas, scale) {
  const { cells, merges, showGrid } = sheet
  const cols = [...sheet.cols], rows = [...sheet.rows]
  const measure = createCanvas(1, 1).getContext('2d')

  const X = [0]
  for (const w of cols) X.push(X.at(-1) + w)
  extendColumns(measure, sheet, cols, X, MAX_SIDE / scale - 3)
  const byPosition = new Map(cells.map(cell => [cell.r * 16384 + cell.c, cell]))
  const cellAt = (r, c) => byPosition.get(r * 16384 + c)
  const blocked = new Set(sheet.blockers?.map(b => b.r * 16384 + b.c))

  const checkSize = () => {
    const width = Math.ceil((X.at(-1) + 3) * scale), height = Math.ceil((rows.reduce((a, b) => a + b, 0) + 3) * scale)
    if (width > MAX_SIDE || height > MAX_SIDE || width * height > MAX_AREA) {
      throw new Error(`The image would be ${width}x${height}px, over the ${MAX_SIDE}px / ${MAX_AREA}px² canvas limit. Use a smaller scale.`)
    }
    return [width, height]
  }
  checkSize()

  // Cells covered by a merge -> that merge. Hidden rows and columns are skipped: nothing is drawn there.
  const merged = new Map()
  for (const m of merges) {
    for (let r = m.r; r <= m.r2; r++) {
      if (rows[r]) for (let c = m.c; c <= m.c2; c++) if (cols[c]) merged.set(r * 16384 + c, m)
    }
  }
  const mergeAt = (r, c) => merged.get(r * 16384 + c)
  const topLeft = new Map(merges.map(m => [m.r * 16384 + m.c, m]))

  // Rows without a stored height grow to fit their text; as in Excel, merged cells do not count.
  for (const { r, c, text, style: { font, align } } of cells) {
    if (!sheet.autoRows[r] || !text || !cols[c] || mergeAt(r, c)) continue
    let lines = 1
    if (align.wrap) {
      measure.font = cssFont(font)
      lines = wrap(measure, text, cols[c] - 2 * PAD - align.indent * 9).length
    }
    rows[r] = Math.min(546, Math.max(rows[r], lines * lineHeight(font)))
  }
  const [width, height] = checkSize()
  const Y = [0]
  for (const h of rows) Y.push(Y.at(-1) + h)

  const canvas = createCanvas(width, height), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, width, height)
  ctx.scale(scale, scale)
  ctx.translate(1, 1) // room for borders on the outer edge

  // Boxes to draw: every visible cell, with merges folded into their top-left cell.
  const boxes = []
  for (const cell of cells) {
    const m = topLeft.get(cell.r * 16384 + cell.c), { r, c } = cell
    if (!m && mergeAt(r, c)) continue
    const r2 = m?.r2 ?? r, c2 = m?.c2 ?? c
    const box = { ...cell, m, c2, x: X[c], y: Y[r], w: X[c2 + 1] - X[c], h: Y[r2 + 1] - Y[r] }
    if (box.w > 0 && box.h > 0) boxes.push(box)
  }

  for (const { x, y, w, h, style } of boxes) {
    if (!style.fill) continue
    ctx.fillStyle = style.fill
    ctx.fillRect(x, y, w + 1, h + 1)
  }

  const covered = new Set() // vertical gridlines hidden behind overflowing text: r * 16384 + column right of the line
  const texts = boxes.filter(b => b.text).map(b => layoutText(measure, b, { X, cols, cellAt, mergeAt, blocked, covered }))

  if (showGrid) {
    ctx.fillStyle = '#d4d4d4'
    const filled = (r, c) => { const m = mergeAt(r, c); return !!cellAt(m?.r ?? r, m?.c ?? c)?.style.fill }
    for (let r = 0; r < rows.length; r++) {
      if (!rows[r]) continue
      for (let c = 0; c < cols.length; c++) {
        if (!cols[c] || filled(r, c)) continue
        const m = mergeAt(r, c), right = c + 1, below = r + 1
        if (!(m && c < m.c2) && !covered.has(r * 16384 + right) && !(right < cols.length && filled(r, right))) ctx.fillRect(X[right], Y[r], 1, rows[r] + 1)
        if (!(m && r < m.r2) && !(below < rows.length && filled(below, c))) ctx.fillRect(X[c], Y[below], cols[c] + 1, 1)
        if (!c) ctx.fillRect(0, Y[r], 1, rows[r] + 1)
        if (!r) ctx.fillRect(X[c], 0, cols[c] + 1, 1)
      }
    }
  }

  for (const { bar, x, y, w, h } of boxes) if (bar) drawBar(ctx, bar, x, y, w, h)
  for (const { icon, x, y, w, h, style: { font, align } } of boxes) {
    if (!icon) continue
    const size = Math.min(h - 2, w - 2, px(font) * 1.1)
    drawIcon(ctx, icon, x + 2, align.v === 'top' ? y + 2 : align.v === 'bottom' ? y + h - size - 2 : y + (h - size) / 2, size)
  }
  for (const t of texts) drawText(ctx, t)
  for (const box of boxes) drawDiagonals(ctx, box)
  drawBorders(ctx, cells, { X, Y, rows, cols, mergeAt })
  for (const s of sheet.shapes ?? []) {
    const at = ({ c, dx, r, dy }) => [X[c] + Math.min(dx, cols[c] ?? 0), Y[r] + Math.min(dy, rows[r] ?? 0)]
    const [x, y] = at(s.from)
    if (s.size) { drawShape(ctx, s, x + s.shift[0], y + s.shift[1], ...s.size); continue }
    const [x2, y2] = at(s.to)
    drawShape(ctx, s, x, y, Math.max(0, x2 - x), Math.max(0, y2 - y))
  }
  return canvas
}

/** Adds empty columns for text that runs past the used range, up to `limit` px in total. */
function extendColumns(ctx, { cells, merges, rows, defaultCol }, cols, X, limit) {
  const last = new Map() // row -> its rightmost text cell
  for (const cell of cells) if (cell.text && !(last.get(cell.r)?.c > cell.c)) last.set(cell.r, cell)
  const end = cols.length + MAX_EXTRA_COLS
  for (const { r, c, type, text, style: { font, align } } of last.values()) {
    if (type !== 's' || align.wrap || !rows[r] || !cols[c] || !['general', 'left', 'center'].includes(align.h)) continue
    if (merges.some(m => r >= m.r && r <= m.r2 && m.c2 >= c)) continue
    ctx.font = cssFont(font)
    const over = ctx.measureText(text.replaceAll('\n', '')).width + 2 * PAD + align.indent * 9 - cols[c]
    const need = X[c + 1] + (align.h === 'center' ? over / 2 : over)
    while (defaultCol && X.at(-1) < need && cols.length < end && X.at(-1) + defaultCol <= limit) {
      cols.push(defaultCol)
      X.push(X.at(-1) + defaultCol)
    }
  }
}

function layoutText(ctx, box, { X, cols, cellAt, mergeAt, blocked, covered }) {
  const { r, c, c2, m, type, text, style: { font, align } } = box
  ctx.font = cssFont(font)
  const h = align.h === 'general' ? { n: 'right', b: 'center', e: 'center', s: 'left' }[type]
    : { center: 'center', centerContinuous: 'center', distributed: 'center', right: 'right' }[align.h] ?? 'left'
  const indent = align.indent * 9 * (h === 'center' ? 0 : 1)
  const inner = Math.max(1, box.w - 2 * PAD - indent)
  let lines, left = box.x, right = box.x + box.w
  if (type === 'n') lines = [fitNumber(ctx, box, inner)]
  else if (align.wrap || align.h === 'justify' || align.h === 'distributed') lines = wrap(ctx, text, inner)
  else {
    lines = [text.replaceAll('\n', '')]
    const over = ctx.measureText(lines[0]).width - inner
    if (over > 0 && !m && type === 's' && align.h !== 'fill') {
      const free = i => i >= 0 && i < cols.length && !cellAt(r, i)?.text && !blocked.has(r * 16384 + i) && !mergeAt(r, i)
      let toRight = h === 'left' ? over : h === 'center' ? over / 2 : 0, toLeft = h === 'right' ? over : h === 'center' ? over / 2 : 0
      for (let i = c2 + 1; toRight > 0 && free(i); i++) { covered.add(r * 16384 + i); right = X[i + 1]; toRight -= cols[i] }
      for (let i = c - 1; toLeft > 0 && free(i); i--) { covered.add(r * 16384 + i + 1); left = X[i]; toLeft -= cols[i] }
    }
  }
  return { ...box, lines, h, boxH: box.h, indent, inner, left, right }
}

function drawText(ctx, { x, y, w, boxH, h, lines, indent, inner, left, right, type, style: { font, align } }) {
  const line = lineHeight(font), total = lines.length * line
  ctx.save()
  ctx.beginPath()
  ctx.rect(left, y, right - left, boxH)
  ctx.clip()
  ctx.font = cssFont(font)
  ctx.fillStyle = font.color
  ctx.textAlign = h
  const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
  const tx = h === 'left' ? x + PAD + indent : h === 'right' ? x + w - PAD - indent : x + w / 2 + 0.5
  let ty = align.v === 'top' ? y + 1 : align.v === 'bottom' ? y + boxH - total : y + (boxH - total) / 2
  if (total > boxH && lines.length > 1) ty = y + 1 // keep the first line readable when the row is too low
  for (const text of lines) {
    const base = ty + (line - ascent - descent) / 2 + ascent
    if (type === 'n') ctx.fillText(text, tx, base, inner)
    else ctx.fillText(text, tx, base)
    const full = ctx.measureText(text).width, tw = type === 'n' ? Math.min(inner, full) : full
    drawLines(ctx, font, h === 'left' ? tx : h === 'right' ? tx - tw : tx - tw / 2, base, tw)
    ty += line
  }
  ctx.restore()
}

/** Lines from corner to corner of a cell or merge; both have the same style. */
function drawDiagonals(ctx, { x, y, w, h, style: { border: { up, down } } }) {
  if (!up && !down) return
  const { style, color } = up ?? down, double = style === 'double', length = Math.hypot(w, h)
  ctx.save()
  ctx.beginPath()
  ctx.rect(x, y, w + 1, h + 1)
  ctx.clip()
  ctx.strokeStyle = color
  ctx.lineWidth = double ? 1 : thickness(style)
  ctx.setLineDash(dashes(style) ?? [])
  ctx.beginPath()
  for (const [line, from, to] of [[down, y, y + h], [up, y + h, y]]) {
    if (!line) continue
    for (const side of double ? [-1, 1] : [0]) {
      const dx = side * (from - to) / length + 0.5, dy = side * w / length + 0.5
      ctx.moveTo(x + dx, from + dy)
      ctx.lineTo(x + w + dx, to + dy)
    }
  }
  ctx.stroke()
  ctx.restore()
}

function drawBorders(ctx, cells, { X, Y, rows, cols, mergeAt }) {
  // Neighbours share an edge: the heavier style wins, as in Excel.
  const edges = new Map()
  const add = (vertical, r, c, side) => {
    if (!side) return
    const key = `${vertical ? 'v' : 'h'}${r},${c}`, old = edges.get(key)
    if (!old || (WEIGHT[side.style] ?? 0) > (WEIGHT[old.style] ?? 0)) edges.set(key, { ...side, vertical, r, c })
  }
  for (const { r, c, style: { border } } of cells) {
    if (!rows[r] || !cols[c]) continue
    const m = mergeAt(r, c)
    if (!m || c === m.c) add(true, r, c, border.left)
    if (!m || c === m.c2) add(true, r, c + 1, border.right)
    if (!m || r === m.r) add(false, r, c, border.top)
    if (!m || r === m.r2) add(false, r + 1, c, border.bottom)
  }
  const sorted = [...edges.values()].sort((a, b) => (WEIGHT[a.style] ?? 0) - (WEIGHT[b.style] ?? 0))
  for (const { vertical, r, c, style, color } of sorted) {
    const t = thickness(style), before = t > 1 ? 1 : 0
    const x = X[c] - (vertical ? before : 0), y = Y[r] - (vertical ? 0 : before), length = (vertical ? rows[r] : cols[c]) + 1
    const bar = (offset, thick) => vertical ? ctx.fillRect(x + offset, y, thick, length) : ctx.fillRect(x, y + offset, length, thick)
    ctx.fillStyle = ctx.strokeStyle = color
    if (style === 'double') { bar(0, 1); bar(2, 1); continue }
    if (!dashes(style)) { bar(0, t); continue }
    ctx.setLineDash(dashes(style))
    ctx.lineWidth = t
    ctx.beginPath()
    ctx.moveTo(vertical ? x + t / 2 : x, vertical ? y : y + t / 2)
    ctx.lineTo(vertical ? x + t / 2 : x + length, vertical ? y + length : y + t / 2)
    ctx.stroke()
    ctx.setLineDash([])
  }
}
