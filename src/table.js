import { layerFill } from './cellfill.js'
import { isOn, kid, kids, number } from './xml.js'

// Excel's 60 built-in table styles, which files name but do not contain. They are 12 designs in 7 colour variants.
// Per design: whole table, header row, total row, first and last column, stripes. c: font colour, f: fill, the letters
// ltrb: outer borders, v and h: inner ones, i: the border of the first or last column that faces the others.
// Colours are theme numbers with a tint in percent; A is the accent of the variant and B the one after it.
const DESIGNS = {
  Light: [
    ['c=A-25 tb=A', 'bold c=A-25 b=A', 'bold c=A-25 t=A', 'bold c=A-25', 'f=A+80'],
    ['c=1 ltrb=A', 'bold c=0 f=A', 'bold c=1 t=double:A', 'bold c=1', ''],
    ['c=1 ltrbvh=A', 'bold c=1 b=medium:A', 'bold c=1 t=double:A', 'bold c=1', 'f=A+80']
  ],
  Medium: [
    ['c=1 ltrbh=A+40', 'bold c=0 f=A', 'bold c=1 t=double:A', 'bold c=1', 'f=A+80'],
    ['c=1 f=A+80 vh=0', 'bold c=0 f=A b=thick:0', 'bold c=0 f=A t=thick:0', 'bold c=0 f=A', 'f=A+60'],
    ['c=1 tb=medium:1', 'bold c=0 f=A b=medium:1', 't=double:1', 'bold c=0 f=A', 'f=0-15'],
    ['c=1 f=A+80 ltrbvh=A+40', 'bold c=1', 'bold c=1 t=medium:A', 'bold c=1', 'f=A+60']
  ],
  Dark: [
    ['c=0 f=A', 'bold c=0 f=1 b=medium:0', 'bold c=0 f=A-50 t=medium:0', 'bold c=0 f=A-25 i=medium:0', 'f=A-25'],
    ['f=A+80', 'c=0 f=B', 'bold c=1 t=double:1', 'bold c=1', 'f=A+60']
  ]
}
// The first variant of each design has no accent; these replace the colours.
const PLAIN = { A: '1', B: '1', 'A+80': '0-15', 'A+60': '0-35', 'A+40': '1', 'A-25': '1' }
const PLAIN_DARK = { A: '1+45', 'A-25': '1+25', 'A-50': '1+15' }
const SIDES = { l: 'left', t: 'top', r: 'right', b: 'bottom' }, INNER = { v: 'vertical', h: 'horizontal' }

/** Elements of a built-in style by name, each like the result of readDxf; undefined for any other name. */
export function builtinStyle(name, color) {
  const [, kind, digits] = /^TableStyle(Light|Medium|Dark)([1-9]\d?)$/.exec(name ?? '') ?? [], n = digits - 1
  const design = DESIGNS[kind]?.[Math.floor(n / 7)], variant = n % 7
  if (!design || (kind === 'Dark' && n > 10)) return undefined
  const plain = variant ? {} : kind === 'Dark' && !n ? PLAIN_DARK : PLAIN
  const accent = kind === 'Dark' && n > 6 ? 2 * variant + 2 : variant + 3
  const paint = code => {
    const [, base, tint] = /^(\w)([+-]\d+)?$/.exec(plain[code] ?? code)
    return color({ attrs: { theme: base === 'A' ? accent : base === 'B' ? accent + 1 : +base, tint: (tint ?? 0) / 100 } })
  }
  const element = (spec, facing) => {
    const out = { font: {}, border: {}, inner: {} }
    for (const token of spec.split(' ')) {
      const [key, value = ''] = token.split('='), line = value.split(':')
      if (key === 'bold') out.font.bold = true
      else if (key === 'c') out.font.color = paint(value)
      else if (key === 'f') out.fill = paint(value)
      else for (const k of key) (INNER[k] ? out.inner : out.border)[INNER[k] ?? SIDES[k] ?? facing] = { style: line[1] ? line[0] : 'thin', color: paint(line.at(-1)) }
    }
    return out
  }
  let [whole, header, total, column, stripe] = design
  if (name === 'TableStyleMedium15') whole = 'c=1 lrvh=1 tb=medium:1'
  const style = { wholeTable: element(whole), headerRow: element(header), totalRow: element(total), firstColumn: element(column, 'right'), lastColumn: element(column, 'left') }
  // The second design of the light styles has lines between the stripes instead of colours.
  style.firstRowStripe = element(stripe || 't=A')
  style.firstColumnStripe = element(stripe || 'l=A')
  if (!stripe) Object.assign(style, { secondRowStripe: style.firstRowStripe, secondColumnStripe: style.firstColumnStripe })
  return style
}

/** The <tableStyle>s of a workbook: name -> elements by type. */
export function customStyles(root, dxfs) {
  return new Map(kids(kid(root, 'tableStyles'), 'tableStyle').map(s => [s.attrs.name, Object.fromEntries(kids(s, 'tableStyleElement')
    .map(({ attrs }) => [attrs.type, { ...dxfs[attrs.dxfId] ?? { font: {}, border: {}, inner: {} }, size: Math.max(1, number(attrs.size, 1)) }]))]))
}

/** What readSheet needs of a table part. `find` gives the elements of a style by name. */
export function readTable(root, find) {
  const info = kid(root, 'tableStyleInfo')?.attrs ?? {}, style = find(info.name)
  return style && {
    ref: root.attrs.ref, style, header: number(root.attrs.headerRowCount, 1) > 0, totals: number(root.attrs.totalsRowCount, 0) > 0,
    rows: isOn(info.showRowStripes), columns: isOn(info.showColumnStripes), first: isOn(info.showFirstColumn), last: isOn(info.showLastColumn)
  }
}

/** Calls paint(row, column, { font, fill, border }) for every cell of a table; `rows` are the visible ones: hidden rows do not count as stripes. */
export function paintTable({ style, header, totals, ...show }, rows, left, right, paint) {
  const end = rows.length - 1, top = header ? 1 : 0, bottom = end - (totals ? 1 : 0), last = right - left
  const stripe = (kind, i, count) => {
    const first = style[`first${kind}Stripe`], second = style[`second${kind}Stripe`], a = first?.size ?? 1, b = second?.size ?? 1
    const at = i % (a + b), start = i - at + (at < a ? 0 : a)
    return [at < a ? first : second, start, Math.min(count - 1, start + (at < a ? a : b) - 1)]
  }
  for (let i = 0; i <= end; i++) {
    const isHeader = header && !i, isTotal = totals && i === end, body = !isHeader && !isTotal
    for (let j = 0; j <= last; j++) {
      const out = { font: {}, fill: undefined, border: {} }
      /** Adds an element that covers rows r..r2 and columns c..c2. */
      const add = (el, r, c, r2, c2) => {
        if (!el) return
        const { border, inner } = el, side = (name, line) => { if (line) out.border[name] = line }
        Object.assign(out.font, el.font)
        out.fill = layerFill(el.fill, out.fill)
        side('top', i === r ? border.top : inner.horizontal)
        side('bottom', i === r2 ? border.bottom : inner.horizontal)
        side('left', j === c ? border.left : inner.vertical)
        side('right', j === c2 ? border.right : inner.vertical)
      }
      // Later elements win over earlier ones.
      add(style.wholeTable, 0, 0, end, last)
      if (body && show.columns) { const [el, a, b] = stripe('Column', j, last + 1); add(el, top, a, bottom, b) }
      if (body && show.rows) { const [el, a, b] = stripe('Row', i - top, bottom - top + 1); add(el, a + top, 0, b + top, last) }
      if (show.last && j === last) add(style.lastColumn, 0, j, end, j)
      if (show.first && !j) add(style.firstColumn, 0, j, end, j)
      if (isHeader) add(style.headerRow, i, 0, i, last)
      if (isTotal) add(style.totalRow, i, 0, i, last)
      for (const [on, el] of [[isHeader && show.first && !j, 'firstHeaderCell'], [isHeader && show.last && j === last, 'lastHeaderCell'], [isTotal && show.first && !j, 'firstTotalCell'], [isTotal && show.last && j === last, 'lastTotalCell']]) {
        if (on) add(style[el], i, j, i, j)
      }
      paint(rows[i], left + j, out)
    }
  }
}
