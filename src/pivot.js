import { layerFill } from './cellfill.js'
import { parseRange } from './formula.js'
import { isOn, kid, kids, number } from './xml.js'

// Excel's 84 built-in pivot styles, which files name but do not contain: 12 designs in 7 colour variants, from presetTableStyles.xml of
// ECMA-376 Part 1. c: font colour, f: fill, the letters ltrb: outer borders, v and h: inner ones, none: takes away the line of an earlier
// element. Colours are theme numbers with a tint in percent; A is the accent of the variant. The first variant of a design has no accent:
// `plain` gives its colours, or what follows the | the whole element.
const DESIGNS = {
  Light: [
    { plain: 'A+80=0-15 A=1+50 A+60=0-35', wholeTable: 'c=1 h=A+80', headerRow: 'bold c=1 tb=A', totalRow: 'bold c=1 f=0 tb=A',
      firstRowStripe: 'f=A+80 tb=A+60', firstColumnStripe: 'f=A+80 lrtbvh=A+60', firstSubtotalRow: 'bold c=1', secondSubtotalRow: 'bold c=A',
      firstRowSubheading: 'bold c=1', secondRowSubheading: 'bold c=A', pageFieldLabels: 'tb=A', pageFieldValues: 'tb=A' },
    { plain: 'A-25=1 A+80=0-15 A=1+50 A+60=0-35', wholeTable: 'c=A-25 h=A+80', headerRow: 'bold c=1 lrtb=medium:A h=0',
      totalRow: 'bold c=1 lrtb=medium:A', firstColumn: 'r=A', firstRowStripe: 'lrtb=A+60', firstColumnStripe: 'lrtb=A | lrtb=0-45',
      firstSubtotalRow: 'bold c=1 f=A+80 tb=A+60', secondSubtotalRow: 'bold c=1', secondColumnSubheading: 't=A+80 | t=0-35',
      thirdColumnSubheading: 't=A+80 | ', firstRowSubheading: 'bold c=1 f=A+80 b=0', secondRowSubheading: 'bold c=1' },
    { plain: 'A+80=0-15 A+40=0-35 A=1+50', headerRow: 'bold c=1 f=A+80 b=A+40', totalRow: 'bold c=1 f=A+80 t=A+40', firstRowStripe: 'f=0-15',
      firstColumnStripe: 'f=0-15 lr=0-25', firstSubtotalColumn: 'f=0-15', firstSubtotalRow: 'bold c=1 tb=A', secondSubtotalRow: 'bold c=1',
      firstRowSubheading: 'bold c=1 b=A+40', secondRowSubheading: 'bold c=1', pageFieldLabels: 'f=A+80 b=A+40', pageFieldValues: 'f=A+80 b=A+40' },
    { plain: 'A-25=1 A=1+50 A+80=0-15', wholeTable: 'c=A-25 lrtbv=A', headerRow: 'c=A-25 b=A | bold c=1 b=1+50',
      totalRow: 'c=A-25 t=A | bold c=1 t=1+50', firstColumn: 'c=A-25 | bold c=1', firstRowStripe: 'f=A+80 tb=1+50', firstColumnStripe: 'f=A+80',
      firstSubtotalColumn: 'c=A-25 | bold c=1 lr=0-35', firstSubtotalRow: 'c=A-25 | bold c=1', secondSubtotalRow: 'c=A-25 | bold c=1',
      pageFieldLabels: 'c=A-25 | bold c=1' }
  ],
  Medium: [
    { plain: 'A+80=0-15 A-25=1+50 A+40=0-35 A+60=0-15 A=0-15', wholeTable: 'c=1 h=A+80', headerRow: 'c=0 f=A-25 h=A-25',
      totalRow: 'bold c=1 t=double:A-25', firstRowStripe: 'tbh=A-25', firstColumnStripe: 'lr=A-25', firstHeaderCell: 'bold c=0',
      firstSubtotalRow: 'bold c=0 f=A+40', secondSubtotalRow: 'bold c=1 f=0-15', firstColumnSubheading: 'b=A+60',
      firstRowSubheading: 'c=0 f=A+40 b=A+80 h=A+40 | c=0 f=0-35 bh=0-15', secondRowSubheading: 'f=A+80 b=A', pageFieldLabels: 'tb=A+80',
      pageFieldValues: 'tb=A+80' },
    { plain: 'A=1+50 A-25=1+50 A+40=0-25 A+60=0-25 A+80=0-15', wholeTable: 'c=1', headerRow: 'bold c=0 f=A t=medium:A-25',
      totalRow: 'bold c=1 t=A-25 b=medium:A-25 | bold c=1 t=1 b=medium:1+50', firstRowStripe: 'tbh=A+40',
      firstColumnStripe: 'lr=A+40 | lr=medium:0-15', firstSubtotalColumn: 'bold c=1 lrtb=medium:A+60', firstSubtotalRow: 'bold c=1 f=A+60',
      secondSubtotalRow: 'bold c=1', firstRowSubheading: 'bold c=1 f=A+80', secondRowSubheading: 'bold c=1', pageFieldLabels: 'f=A+80',
      pageFieldValues: 'f=A+80' },
    { plain: 'A+80=0-15 A+60=0-25 A+40=0-35', wholeTable: 'c=1 f=A+80 lrv=A+60 | c=1 f=0-5 lrv=0-15', headerRow: 'c=0 f=1 lrv=none',
      totalRow: 'c=0 f=1 lrv=none', firstRowStripe: 'f=A+80 tb=A+60', firstColumnStripe: 'f=A+80 lr=A+60',
      firstSubtotalColumn: 'c=1 f=A+60 lrt=A+40', firstSubtotalRow: 'bold c=1 b=A+60', secondSubtotalRow: 'bold c=1+50',
      firstRowSubheading: 'bold c=1', secondRowSubheading: 'bold c=1+50', thirdRowSubheading: 'bold c=1', pageFieldLabels: 'tb=1',
      pageFieldValues: 'tb=1' },
    { plain: 'A-25=1+50 A+80=0-15 A+60=0-25', wholeTable: 'c=A-25 f=A+80 v=0', headerRow: 'bold c=A-25 b=0', totalRow: 'bold c=A-25',
      firstColumn: 'bold c=A-25 f=A+60', secondRowStripe: 'f=A+60', secondColumnStripe: 'f=A+60', firstSubtotalRow: 'bold c=1',
      secondSubtotalRow: 'bold c=1', firstRowSubheading: 'bold c=1', pageFieldLabels: 'bold c=A-25 f=A+60' }
  ],
  Dark: [
    { plain: 'A+60=0-25 A+80=0-15 A-50=1+50 A=0 A+40=0-35', wholeTable: 'c=1 f=A+60 h=A+80', headerRow: 'bold c=0 f=A-50 b=A h=A-50',
      totalRow: 'bold c=0 f=A-50', secondRowStripe: 'f=A+40', secondColumnStripe: 'lr=A+80', firstSubtotalRow: 'bold c=1 b=A+80 | bold c=1 b=0-35',
      firstRowSubheading: 'bold c=1 f=A+80 tb=A+40', secondRowSubheading: 'bold c=1', pageFieldLabels: 'bold c=0 f=A-50 h=A-50',
      pageFieldValues: 'c=0 f=A-50 h=A-50' },
    { plain: 'A+80=0-15 A+60=0-25 A+40=0-45', wholeTable: 'c=1 f=A+80 lrtb=medium:1+50', headerRow: 'bold c=0 f=1+25', totalRow: 'bold c=0 f=1+25',
      secondRowStripe: 'tb=A+60', firstColumnStripe: 'lr=A+40', secondColumnStripe: 'lr=A+40', firstSubtotalRow: 'bold c=1 f=A+60',
      secondColumnSubheading: 't=medium:A+80 | t=medium:0-25', thirdColumnSubheading: 't=medium:A+80 | t=medium:0-25',
      firstRowSubheading: 'bold c=1 f=A+60 b=medium:A+80', secondRowSubheading: 'bold c=1', pageFieldLabels: 'ltb=medium:1+50',
      pageFieldValues: 'rtb=medium:1+50' },
    { plain: 'A+80=0-15 A=0-45 A+40=0-35 A-25=1+50', wholeTable: 'c=A+80 f=A', headerRow: 'bold c=0 f=1', totalRow: 'bold c=0 f=1',
      firstRowStripe: 'tb=A+40', firstColumnStripe: 'lr=A+40 | lr=0-25', firstSubtotalColumn: 'f=A-25 lrtb=A+40', firstSubtotalRow: 'bold c=0',
      firstColumnSubheading: 'b=A+40', firstRowSubheading: 'bold c=0 f=A-25 | bold c=0 f=1+50 b=4+80', secondRowSubheading: 'bold c=0',
      pageFieldLabels: 'bold c=0' },
    { plain: 'A+80=0-15 A=0-50 A-25=1+50 A+40=0-45', wholeTable: 'c=A+80 f=A v=0', headerRow: 'f=A-25 b=medium:0', totalRow: 'bold c=0 t=medium:0',
      firstColumn: 'f=A-25', secondRowStripe: 'f=A+40', secondColumnStripe: 'f=A+40', firstHeaderCell: 'bold c=0',
      firstSubtotalRow: 'c=A+80 | bold c=0-15', secondSubtotalRow: 'bold c=0 | bold c=1', firstRowSubheading: 'bold c=0',
      secondRowSubheading: 'bold c=0', pageFieldLabels: 'f=A-25' }
  ]
}
const SIDES = { l: 'left', t: 'top', r: 'right', b: 'bottom', v: 'vertical', h: 'horizontal' }

/** Elements of a built-in pivot style by name, each like the result of readDxf; undefined for any other name. */
export function builtinPivotStyle(name, color) {
  const [, kind, digits] = /^PivotStyle(Light|Medium|Dark)([1-9]\d?)$/.exec(name ?? '') ?? [], n = digits - 1
  const design = DESIGNS[kind]?.[Math.floor(n / 7)], variant = n % 7
  if (!design) return undefined
  const plain = Object.fromEntries(design.plain.split(' ').map(pair => pair.split('=')))
  const paint = code => {
    const [, base, tint] = /^(\w)([+-]\d+)?$/.exec(variant ? code : plain[code] ?? code)
    return color({ attrs: { theme: base === 'A' ? variant + 3 : +base, tint: (tint ?? 0) / 100 } })
  }
  const style = {}
  for (const [type, spec] of Object.entries(design)) {
    if (type === 'plain') continue
    const [accented, other = accented] = spec.split(' | '), out = style[type] = { font: {}, border: {}, inner: {}, none: [] }
    for (const token of (variant ? accented : other).split(' ')) {
      const [key, value = ''] = token.split('='), line = value.split(':')
      if (key === 'bold') out.font.bold = true
      else if (key === 'c') out.font.color = paint(value)
      else if (key === 'f') out.fill = paint(value)
      else for (const side of [...key].map(k => SIDES[k])) {
        if (value === 'none') out.none.push(side)
        else (/al$/.test(side) ? out.inner : out.border)[side] = { style: line[1] ? line[0] : 'thin', color: paint(line.at(-1)) }
      }
    }
  }
  // The only irregular one.
  if (name === 'PivotStyleLight2') delete style.secondSubtotalRow.font.bold, delete style.secondRowSubheading.font.bold
  return style
}

/**
 * What styleTable needs of a pivot table part: one entry for the pivot table and one for its report filters, which lie above it.
 * `layers` are [element, first row, first column, last row, last column], back to front, in the order of the list in Excel's dialog.
 */
export function readPivot(root, find) {
  const info = kid(root, 'pivotTableStyleInfo')?.attrs ?? {}, style = find(info.name), at = kid(root, 'location')?.attrs ?? {}, area = at.ref && parseRange(at.ref)
  if (!style || !area || !(area.r >= 0 && area.c >= 0 && area.r <= area.r2 && area.c <= area.c2 && area.r2 < 1048576 && area.c2 < 16384)) return []
  const { r: top, c: left, c2: right } = area
  // ponytail: a pivot table this long cannot be drawn anyway, and must not use up the memory
  const bottom = Math.min(area.r2, top + Math.floor(3e5 / (right - left + 1)))
  const count = value => Math.max(0, Math.trunc(number(value, 0)))
  const data = top + count(at.firstDataRow), values = left + count(at.firstDataCol) // where the data region starts
  const fields = name => kids(kid(root, name), 'field').map(f => number(f.attrs.x, 0)), items = name => kids(kid(root, name), 'i')
  const rowFields = fields('rowFields'), colFields = fields('colFields'), colLevels = colFields.length === 1 && colFields[0] === -2 ? 0 : colFields.length
  const rowHeaders = isOn(info.showRowHeaders), colHeaders = isOn(info.showColHeaders), layers = []
  const add = (type, r, c, r2, c2) => { if (style[type] && r <= Math.min(r2, bottom) && c <= Math.min(c2, right)) layers.push([style[type], r, c, Math.min(r2, bottom), Math.min(c2, right)]) }
  const nth = (level, name) => (level ? level % 2 ? 'second' : 'third' : 'first') + name

  add('wholeTable', top, left, bottom, right)
  const stripes = (kind, from, to, addBand) => {
    const sizes = ['first', 'second'].map(band => Math.trunc(style[`${band}${kind}Stripe`]?.size ?? 1))
    for (let i = from, second = 0; i <= to; i += sizes[second], second ^= 1) addBand(`${second ? 'second' : 'first'}${kind}Stripe`, i, Math.min(to, i + sizes[second] - 1))
  }
  if (isOn(info.showColStripes)) stripes('Column', values, right, (type, c, c2) => add(type, data, c, bottom, c2))
  if (isOn(info.showRowStripes) && rowFields.length) stripes('Row', data, bottom, (type, r, r2) => add(type, r, left, r2, right))
  if (rowHeaders && rowFields.length) add('firstColumn', top, left, bottom, values - 1)
  if (colHeaders) add('headerRow', top, left, data - 1, right)
  // The last row of the header has the captions of the row fields, which are not part of the first header cell.
  if (colHeaders && rowHeaders && colLevels) add('firstHeaderCell', top, left, data - (rowFields.length ? 2 : 1), values - 1)

  const columns = items('colItems').slice(0, Math.max(0, right - values + 1)).map(({ attrs }, i) => ({ c: values + i, type: attrs.t ?? 'data', level: count(attrs.r) }))
  const grand = columns.filter(({ type }) => type === 'grand' || !colLevels), subtotals = columns.filter(({ type }) => colLevels && type !== 'grand' && type !== 'data' && type !== 'blank')
  for (const { c, level } of subtotals) add(nth(level, 'SubtotalColumn'), top + 1, c, bottom, c)

  // Fields in compact form share a column with the next one. The field -2 stands for the captions of several data fields.
  const pivotFields = kids(kid(root, 'pivotFields'), 'pivotField').map(f => f.attrs), levels = []
  let column = left
  for (const x of rowFields.slice(0, 64)) {
    const { outline = '1', compact = '1' } = x === -2 ? { outline: root.attrs.outlineData ?? '0', compact: root.attrs.compactData } : pivotFields[x] ?? {}
    levels.push({ c: column, outline: isOn(outline), start: -1 })
    if (!isOn(outline) || !isOn(compact)) column++
  }
  const inner = levels.length - 1, headings = [], totals = []
  /** In tabular form the caption of an item stands beside its group: the element covers that part of the column. */
  const close = (level, r) => {
    for (; level < inner; level++) {
      const { c, start } = levels[level]
      if (start >= 0) headings.push([nth(level, 'RowSubheading'), start, c, r - 1, c])
      levels[level].start = -1
    }
  }
  if (inner >= 0) items('rowItems').slice(0, Math.max(0, bottom - data + 1)).forEach(({ attrs, kids: xs }, i) => {
    const r = data + i, level = count(attrs.r), type = attrs.t ?? 'data'
    if (type === 'grand') totals.push(r)
    if (type === 'grand' || type === 'blank') close(0, r)
    else close(level, r)
    if (type === 'blank') add('blankRow', r, left, r, right)
    if (type === 'grand' || type === 'blank' || !rowHeaders || level >= inner) return
    if (type !== 'data') add(nth(level, 'SubtotalRow'), r, levels[level].c, r, right)
    else if (levels[level].outline && xs.length < 2) headings.push([nth(level, 'RowSubheading'), r, levels[level].c, r, right])
    else for (let k = level; k < Math.min(inner, level + xs.length); k++) levels[k].start = r
  })
  close(0, bottom + 1)

  if (colHeaders) {
    for (let level = 0; level < Math.min(colLevels, data - top - 1); level++) add(nth(level, 'ColumnSubheading'), top + 1 + level, values, top + 1 + level, right - grand.length)
    for (const { c, level } of subtotals) add(nth(level, 'ColumnSubheading'), top + 1 + level, c, data - 1, c)
  }
  for (const heading of headings) add(...heading)
  if (isOn(info.showLastColumn ?? '1')) for (const { c } of grand) add('lastColumn', top + 1, c, bottom, c)
  for (const r of totals) add('totalRow', r, left, r, right)

  // Report filters: captions beside their values, with an empty row below the last one and an empty column between the pairs of columns.
  const pages = kids(kid(root, 'pageFields'), 'pageField').length, wrap = Math.min(pages, count(root.attrs.pageWrap) || pages), lines = Math.ceil(pages / wrap)
  const across = isOn(root.attrs.pageOverThenDown), [high, wide] = across ? [lines, wrap] : [wrap, lines], r = top - 1 - high, filters = []
  if (pages && r >= 0) {
    for (let k = 0, c = left; k < wide && c < 16383; k++, c += 3) {
      const r2 = r - 1 + (across ? Math.ceil((pages - k) / wrap) : Math.min(wrap, pages - k * wrap))
      for (const [type, from, to] of [['wholeTable', c, c + 1], ['pageFieldLabels', c, c], ['pageFieldValues', c + 1, c + 1]]) if (style[type]) filters.push([style[type], r, from, r2, to])
    }
  }
  return [
    { area: [{ r: top, c: left }, { r: bottom, c: right }], layers },
    ...filters.length ? [{ area: [{ r, c: left }, { r: r + high - 1, c: filters.at(-1)[4] }], layers: filters }] : []
  ]
}

// Side of a cell -> the neighbour there, and its side that is the same line.
const NEIGHBOUR = { top: [-1, 0, 'bottom'], bottom: [1, 0, 'top'], left: [0, -1, 'right'], right: [0, 1, 'left'] }

/** Calls paint(row, column, { font, fill, border }) for the cells of a pivot table that its style changes; `rows` are the visible ones. */
export function paintPivot({ layers }, rows, left, right, paint) {
  if (!rows.length) return
  const width = right - left + 1, grid = Array(rows.length * width), first = new Map(rows.map((r, i) => [r, i]))
  const cell = (i, j) => grid[i * width + j] ??= { font: {}, fill: undefined, border: {} }
  /** Neighbours share a line: that of the later element wins, so it goes to both cells. */
  const line = (el, i, j, side, from) => {
    const value = (from in NEIGHBOUR ? el.border : el.inner)[from] ?? (el.none?.includes(from) ? null : undefined), [di, dj, opposite] = NEIGHBOUR[side]
    if (value === undefined) return
    cell(i, j).border[side] = value
    if (i + di >= 0 && i + di < rows.length && j + dj >= 0 && j + dj < width) cell(i + di, j + dj).border[opposite] = value
  }
  for (const [el, r, c, r2, c2] of layers) {
    let i1 = r, i2 = r2
    while (i1 <= r2 && !first.has(i1)) i1++
    while (i2 >= i1 && !first.has(i2)) i2--
    if (i1 > i2) continue
    const from = first.get(i1), to = first.get(i2)
    for (let i = from; i <= to; i++) {
      for (let j = c - left; j <= c2 - left; j++) {
        const out = cell(i, j)
        Object.assign(out.font, el.font)
        out.fill = layerFill(el.fill, out.fill)
        line(el, i, j, 'top', i === from ? 'top' : 'horizontal')
        line(el, i, j, 'bottom', i === to ? 'bottom' : 'horizontal')
        line(el, i, j, 'left', j === c - left ? 'left' : 'vertical')
        line(el, i, j, 'right', j === c2 - left ? 'right' : 'vertical')
      }
    }
  }
  grid.forEach((out, n) => paint(rows[Math.floor(n / width)], left + n % width, out))
}
