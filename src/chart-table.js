import { drawMarker, label, named, widthOf } from './chart.js'
import { readFill, readLine, stroke } from './drawing.js'
import { lineHeight } from './fonts.js'
import { formatValue } from './format.js'
import { cssFont, wrap } from './text.js'
import { kid } from './xml.js'

/** Settings of the data table of a chart. `shown(name)` tells if an on/off element is on. */
export const readDataTable = (node, theme, font, shown) => ({
  across: shown('showHorzBorder'), down: shown('showVertBorder'), outline: shown('showOutline'), keys: shown('showKeys'),
  font, fill: readFill(kid(node, 'spPr'), theme), ...readLine(kid(kid(node, 'spPr'), 'ln'), theme, '#868686', 1)
})

const LINES = ['lineChart', 'stockChart'], numeric = (a, b) => a - b

/**
 * Measures the table for the pair of axes `p`. Below columns, lines and areas with a text axis it takes the place of the
 * axis labels, one column per category (`p.joined`). With a date axis the labels stay and the table has one column per
 * point; below bars it has the whole width of the chart, unless the plot was placed by hand.
 * `span`: where the columns go, or with `loose` the whole table; [w, h]: the room for everything.
 */
export function layoutDataTable(ctx, m, p, groups, span, loose, [w, h]) {
  const t = m.table, { font } = t, line = lineHeight(named(font, '0')), source = p.xs.dated && p.groups.flatMap(g => g.series).find(s => s.cats).cats
  const series = groups.filter(g => !/scatter|bubble/.test(g.type)).flatMap(g => g.series.map((s, i) => ({ s, g, text: s.name ?? `系列${i + 1}` })))
  const key = !t.keys ? 0 : series.some(e => LINES.includes(e.g.type)) ? 31 : 10
  const fold = (text, width) => { text = text.trim().slice(0, 200); ctx.font = cssFont(named(font, text)); return wrap(ctx, text, Math.max(1, width)) }
  const name = Math.min(Math.max(0, ...series.map(e => widthOf(ctx, font, e.text.slice(0, 200)))) + 1, w * 0.4) + key + 8
  const left = loose ? span.l + name : span.l, right = span.r, count = source ? source.values.length : p.xs.count, wide = (right - left) / count
  // Text in columns this narrow cannot be read, and there can be very many of them.
  const columns = wide < 4 ? 0 : count, cells = text => Array.from({ length: columns }, (_, i) => fold(text(i), wide - 2))
  const row = (cells, name = []) => ({ cells, name, height: Math.max(1, name.length, ...cells.map(c => c.length)) * line + 3 })
  // Excel sorts the dates of a date axis, but leaves the values in the order of the cells.
  const dates = source && [...source.values].sort(numeric)
  const head = row(cells(i => source ? formatValue(dates[i], p.x.code ?? source.codes[0], m.date1904) : p.xs.text(i)))
  if (!p.joined) head.height -= 4
  const rows = []
  let height = head.height
  for (const e of series) {
    const r = row(cells(i => typeof e.s.values[i] === 'number' ? formatValue(e.s.values[i], e.s.codes[i] ?? 'General', m.date1904) : ''), fold(e.text, name - key - 7))
    if (rows.length && height + r.height > h * 0.7) break
    rows.push({ ...r, ...e })
    height += r.height
  }
  return { head, rows, key, name, left, right, height, count, columns, line, reverse: p.x.reverse }
}

/** Draws a measured table with its top at `top`. The corner above the names of the series stays empty. */
export function drawDataTable(ctx, m, d, top) {
  const t = m.table, { left, right } = d, start = left - d.name, bottom = top + d.height, first = top + d.head.height, wide = (right - left) / d.count
  const lines = segments => { ctx.beginPath(); for (const [x1, y1, x2, y2] of segments) { ctx.moveTo(x1, y1); ctx.lineTo(x2, y2) } stroke(ctx, t) }
  if (t.fill) { ctx.fillStyle = t.fill; ctx.fillRect(left, top, right - left, d.head.height); ctx.fillRect(start, first, right - start, bottom - first) }
  const write = (row, y) => row.cells.forEach((cell, i) => {
    const x = left + ((d.reverse ? d.columns - 1 - i : i) + 0.5) * wide
    cell.forEach((text, k) => label(ctx, t.font, text, x, y + row.height / 2 + (k - (cell.length - 1) / 2) * d.line))
  })
  write(d.head, top)
  let y = first
  const between = [[left, first, right, first]]
  for (const row of d.rows) {
    const middle = y + row.height / 2
    if (y > first) between.push([start, y, right, y])
    write(row, y)
    row.name.forEach((text, k) => label(ctx, t.font, text, start + 4 + d.key, middle + (k - (row.name.length - 1) / 2) * d.line, 'left'))
    if (d.key && LINES.includes(row.g.type)) {
      ctx.beginPath()
      ctx.moveTo(start + 4, middle)
      ctx.lineTo(start + 1 + d.key, middle)
      stroke(ctx, row.s)
      drawMarker(ctx, row.s.marker, start + 2.5 + d.key / 2, middle)
    } else if (d.key) {
      ctx.beginPath()
      ctx.rect(start + 4, middle - 3.5, d.key - 3, 7)
      if (row.s.fill) { ctx.fillStyle = row.s.fill; ctx.fill() }
      stroke(ctx, { ...row.s, lineWidth: Math.min(1, row.s.lineWidth) })
    }
    y += row.height
  }
  if (t.across) lines(between)
  if (t.down) lines([[left, first, left, bottom], ...Array.from({ length: Math.max(0, d.columns - 1) }, (_, i) => [left + (i + 1) * wide, top, left + (i + 1) * wide, bottom])])
  if (t.outline) {
    ctx.beginPath()
    for (const [x, y] of [[left, top], [right, top], [right, bottom], [start, bottom], [start, first], [left, first]]) ctx.lineTo(x, y)
    ctx.closePath()
    stroke(ctx, t)
  }
}
