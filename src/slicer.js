import { shapeLineHeight } from './fonts.js'
import { formatValue, general } from './format.js'
import { parseRange } from './formula.js'
import { cssFont, drawLines } from './text.js'
import { isOn, kid, kids, number, parseXml } from './xml.js'

const clamp = (n, low, high) => Math.min(high, Math.max(low, n))
/** The element `name` in the <extLst> of a node. */
const extension = (node, name) => kids(kid(node, 'extLst'), 'ext').map(e => kid(e, name)).find(Boolean)

// ---- Styles ----

const STATES = ['selectedItemWithData', 'unselectedItemWithData', 'selectedItemWithNoData', 'unselectedItemWithNoData']
// Excel's 14 built-in styles, which files only name: the frame, the line below the caption, and font, fill and border of
// the buttons in the order of STATES. Colours are RGB or a theme number with a tint in percent; A is the accent, a:b a gradient.
const DESIGNS = {
  Light: ['A', 'A', '000000 A+60 999999', '000000 FFFFFF CCCCCC', '828282 A+80 CCCCCC', '828282 FFFFFF E0E0E0'],
  Dark: ['A', 'A', '0 A A', '000000 C0C0C0 C0C0C0', 'A-25 A+60 A+60', '959595 DFDFDF DFDFDF'],
  Other1: ['0-50', '0-35', '000000 0-25 999999', '000000 FFFFFF CCCCCC', '000000 0-15 CCCCCC', '959595 FFFFFF E0E0E0'],
  Other2: ['A', 'A', '000000 A8C0E2:C6D9F4 999999', '000000 EAECEF:F6F7F9 CCCCCC', '828282 D5E2F6:E6F0FA CCCCCC', '828282 F3F5F7:FDFDFE E0E0E0']
}

const sides = line => ({ left: line, right: line, top: line, bottom: line })

function builtinStyle(name, color) {
  const [, kind, n] = /^SlicerStyle(Light|Dark|Other)([1-6])$/.exec(name) ?? [], design = DESIGNS[kind] ?? DESIGNS[kind + n] ?? DESIGNS.Light
  const paint = code => {
    const [, base, tint] = /^([A\d])([+-]\d+)?$/.exec(code) ?? []
    return base ? color({ attrs: { theme: base === 'A' ? (DESIGNS[kind] ? +n : 1) + 3 : +base, tint: (tint ?? 0) / 100 } }) : '#' + code.toLowerCase()
  }
  const line = code => ({ style: 'thin', color: paint(code) }), [frame, rule, ...buttons] = design
  return {
    frame: { border: sides(line(frame)) }, header: { font: { bold: true, color: color({ attrs: { theme: 1 } }) }, border: { bottom: line(rule) } },
    buttons: buttons.map(b => {
      const [font, fill, border] = b.split(' '), stops = fill.split(':').map((c, i) => [i, paint(c)])
      return { font: { color: paint(font) }, border: sides(line(border)), ...(stops[1] ? { stops, down: true } : { fill: stops[0][1] }) }
    })
  }
}

/** The style by this name; one of the workbook has its frame and header in <tableStyles> and its buttons in an extension. */
function readStyle(name, { root, color, readDxf }) {
  const all = extension(root, 'slicerStyles')
  name ??= all?.attrs.defaultSlicerStyle ?? ''
  const own = kids(all, 'slicerStyle').find(s => s.attrs.name === name)
  if (!own) return builtinStyle(name, color)
  const find = (elements, tag, dxfs, type) => {
    const node = kids(dxfs, 'dxf')[number(kids(elements, tag).find(e => e.attrs.type === type)?.attrs.dxfId, -1)]
    if (!node) return {}
    const dxf = readDxf(node), font = kid(node, 'font'), face = kid(font, 'name')?.attrs.val, size = number(kid(font, 'sz')?.attrs.val), gradient = kid(kid(node, 'fill'), 'gradientFill')
    const stops = kids(gradient, 'stop').map(s => [clamp(number(s.attrs.position, 0), 0, 1), color(kid(s, 'color')) ?? '#ffffff'])
    return { ...dxf, font: { ...dxf.font, ...(face && { name: face }), ...(size && { size: clamp(size, 1, 409) }) }, ...(stops.length && { stops, down: number(gradient.attrs.degree, 0) === 90 }) }
  }
  const base = kids(kid(root, 'tableStyles'), 'tableStyle').find(s => s.attrs.name === name), frame = find(base, 'tableStyleElement', kid(root, 'dxfs'), 'wholeTable')
  // As in Excel for Mac, buttons have the font and the lines of the frame where they do not say, and the header its font and lower line.
  const over = (el, border = frame.border) => ({ ...el, font: { ...frame.font, ...el.font }, border: { ...border, ...el.border } })
  return {
    frame, header: over(find(base, 'tableStyleElement', kid(root, 'dxfs'), 'headerRow'), frame.border?.bottom && { bottom: frame.border.bottom }),
    buttons: STATES.map(type => over(find(kid(own, 'slicerStyleElements'), 'slicerStyleElement', extension(root, 'dxfs'), type)))
  }
}

// ---- Items ----

// The custom lists Excel starts with: they sort by place, not by letter. The Japanese ones exist only in a Japanese Excel.
const LISTS = ['sun mon tue wed thu fri sat', 'sunday monday tuesday wednesday thursday friday saturday', 'jan feb mar apr may jun jul aug sep oct nov dec',
  'january february march april may june july august september october november december', '日 月 火 水 木 金 土', '日曜日 月曜日 火曜日 水曜日 木曜日 金曜日 土曜日',
  '1月 2月 3月 4月 5月 6月 7月 8月 9月 10月 11月 12月'].map(l => l.split(' '))
const { compare } = new Intl.Collator('ja', { sensitivity: 'accent' })
const BLANK = '(blank)'

const display = (value, code, date1904) => (typeof value === 'boolean' ? String(value).toUpperCase() : typeof value === 'object' ? value.code
  : typeof value === 'number' && /^general$/i.test(code) ? general(value) : formatValue(value, code, date1904)).trim()

/** Puts items with a value in order, as Excel does: numbers, text, logical values, errors, and blank ones always at the end. */
function sortItems(items, down, lists) {
  const list = lists && LISTS.find(l => items.some(i => l.includes(i.text.toLowerCase())))
  const place = i => { const n = list ? list.indexOf(i.text.toLowerCase()) : -1; return n < 0 ? 1e3 : n }
  const kind = ({ value }) => ['number', 'string', 'boolean', 'object'].indexOf(typeof value)
  const order = (a, b) => place(a) - place(b) || kind(a) - kind(b) || (typeof a.value === 'number' ? a.value - b.value : compare(a.text, b.text))
  return items.sort((a, b) => (a.text === BLANK) - (b.text === BLANK) || (down ? order(b, a) : order(a, b)))
}

/** Test for the values of one filtered column: (value, text) => whether it stays; null for kinds of filter that are not a list of values. */
function readFilter(column, date1904) {
  const filters = kid(column, 'filters')
  if (!filters) return null
  const wanted = new Set(kids(filters, 'filter').map(f => (f.attrs.val ?? '').trim().toLowerCase())), dates = kids(filters, 'dateGroupItem').map(d => d.attrs)
  const units = ['year', 'month', 'day', 'hour', 'minute', 'second']
  const test = (value, text) => {
    if (text === BLANK) return isOn(filters.attrs.blank)
    if (wanted.has(text.toLowerCase()) || wanted.has(String(value).toLowerCase())) return true
    if (!dates.length || typeof value !== 'number' || Math.abs(value) > 3e6) return false
    const [, y, mo, d, h, mi, s] = /^(\d+)-(\d+)-(\d+)T(\d+):(\d+):(\d+)/.exec(new Date(Math.round((value - 25569 + (date1904 ? 1462 : 0)) * 86400) * 1000).toISOString()) ?? []
    return dates.some(a => units.every((u, i) => a[u] === undefined || +a[u] === +[y, mo, d, h, mi, s][i]))
  }
  test.cost = 1 + dates.length / 10
  return test
}

/** Items of a table column: { text, on, empty }. They are not stored, so they come from its cells and filters. */
function tableItems({ root, map, codes }, { column, sortOrder, customListSort = '1' }, date1904, budget) {
  const area = parseRange(root.attrs.ref ?? ''), at = kids(kid(root, 'tableColumns'), 'tableColumn').findIndex(c => c.attrs.id === column)
  if (!area || at < 0) return []
  const filters = kids(kid(root, 'autoFilter'), 'filterColumn').flatMap(c => { const test = readFilter(c, date1904); return test ? [[number(c.attrs.colId, -1), test]] : [] })
  const cell = (r, c) => {
    const key = r * 16384 + area.c + c, value = map.get(key) ?? '', text = display(value, codes.get(key) ?? 'General', date1904) || BLANK
    return [value, text]
  }
  const own = filters.find(([c]) => c === at)?.[1], others = filters.filter(([c]) => c !== at), items = new Map()
  const cost = 1 + filters.reduce((sum, [, test]) => sum + test.cost, 0), last = area.r2 - number(root.attrs.totalsRowCount, 0)
  for (let r = area.r + number(root.attrs.headerRowCount, 1); r <= last && budget.cells > 0; r++) {
    budget.cells -= cost
    const [value, text] = cell(r, at), key = text.toLowerCase()
    if (!items.has(key)) items.set(key, { value, text, on: !own || own(value, text), empty: true })
    const item = items.get(key)
    if (item.empty && others.every(([c, test]) => test(...cell(r, c)))) item.empty = false
  }
  return sortItems([...items.values()], sortOrder === 'descending', isOn(customListSort))
}

/** Items of a pivot table's slicer: the state is in the slicer cache, the text in the cache of the pivot table. */
function pivotItems(tabular, field, { codes }, date1904, unescape) {
  const code = codes[field?.attrs.numFmtId] ?? 'General'
  const shared = (kid(kid(field, 'fieldGroup'), 'groupItems') ?? kid(field, 'sharedItems'))?.kids ?? []
  return kids(kid(tabular, 'items'), 'i').flatMap(({ attrs }) => {
    const { name, attrs: { v, u } = {} } = shared[attrs.x] ?? {}
    if (!name || (isOn(u) && !isOn(tabular.attrs.showMissing ?? '1'))) return []
    const time = name === 'd' ? Date.parse(v?.replace(/Z?$/, 'Z')) / 864e5 + 25569 - (date1904 ? 1462 : 0) : NaN
    const text = name === 'm' ? '' : name === 'b' ? String(isOn(v)).toUpperCase() : name === 'n' ? display(number(v, 0), code, date1904)
      : Number.isFinite(time) ? display(time, code === 'General' ? codes[14] : code, date1904) : unescape(v ?? '')
    return [{ text: text || BLANK, on: isOn(attrs.s), empty: isOn(attrs.nd) }]
  })
}

/** Items of one level of an OLAP slicer, as far as they are cached. */
function olapItems(olap, level) {
  const picked = new Set(kids(kid(olap, 'selections'), 'selection').map(s => s.attrs.n))
  const items = kids(kid(level, 'ranges'), 'range').flatMap(r => kids(r, 'i')).map(i => ({
    text: i.attrs.c ?? i.attrs.n ?? '', on: picked.has(i.attrs.n) || kids(i, 'p').some(p => picked.has(p.attrs.n)), empty: isOn(i.attrs.nd)
  }))
  // Without a filter, the member above all others is selected.
  return items.some(i => i.on) ? items : items.map(i => ({ ...i, on: true }))
}

/**
 * Gives the slicers among the shapes their model. `sheetParts` and `bookParts` are relationships, `read` gives the text of a part,
 * `findTable` a table by id with the values of its sheet, and `styles` is the result of readStyles. Damaged parts are left out.
 */
export async function loadSlicers(shapes, { sheetParts, bookParts, read, warn, findTable, styles, date1904, unescape }) {
  const load = async (parts, type) => (await Promise.all(parts.filter(p => p.type === type).map(p => read(p.path).then(xml => xml && parseXml(xml)).catch(() => warn(`${p.path} is damaged and was left out`))))).filter(Boolean)
  const views = new Map((await load(sheetParts, 'slicer')).flatMap(root => kids(root, 'slicer')).map(s => [s.attrs.name, s.attrs]))
  const caches = new Map((await load(bookParts, 'slicerCache')).map(c => [c.attrs.name, c])), items = new Map(), looks = new Map()
  const budget = { cells: 2e6, buttons: 2e4 } // far more than real workbooks need, but it ends hostile ones
  let pivots
  const readItems = async (cache, level) => {
    const data = kid(cache, 'data'), tabular = kid(data, 'tabular'), olap = kid(data, 'olap'), table = extension(cache, 'tableSlicerCache')?.attrs
    let list = [], cross
    if (table) {
      const found = await findTable(table.tableId).catch(() => warn('the table of a slicer is damaged'))
      if (found) list = tableItems(found, table, date1904, budget)
      cross = table.crossFilter
    } else if (tabular) {
      pivots ??= await load(bookParts, 'pivotCacheDefinition')
      const field = p => kids(kid(p, 'cacheFields'), 'cacheField').find(f => f.attrs.name === cache.attrs.sourceName)
      const pivot = pivots.find(p => extension(p, 'pivotCacheDefinition')?.attrs.pivotCacheId === tabular.attrs.pivotCacheId) ?? pivots.find(field)
      list = pivotItems(tabular, field(pivot), styles, date1904, unescape)
      cross = tabular.attrs.crossFilter
    } else if (olap) {
      const found = kids(kid(olap, 'levels'), 'level')[number(level, 0)]
      list = olapItems(olap, found)
      cross = found?.attrs.crossFilter
    }
    if (extension(cache, 'slicerCacheHideItemsWithNoData')) list = list.filter(i => !i.empty)
    if (cross === 'none') return list.map(i => ({ ...i, empty: false }))
    return cross === 'showItemsWithNoData' ? list : [...list.filter(i => !i.empty), ...list.filter(i => i.empty)]
  }
  for (const s of shapes) {
    const view = views.get(s.slicer)
    if (!view) continue
    const key = `${view.level ?? 0} ${view.cache}`
    if (!items.has(key)) {
      const list = budget.cells > 0 ? await readItems(caches.get(view.cache), view.level) : []
      budget.cells -= list.length
      items.set(key, { items: list, filtered: list.some(i => !i.on) })
    }
    if (!looks.has(view.style)) looks.set(view.style, readStyle(view.style, styles))
    s.model = {
      caption: isOn(view.showCaption ?? '1') ? unescape(view.caption ?? view.name) : null, ...items.get(key), style: looks.get(view.style), font: styles.font, budget,
      columns: clamp(Math.trunc(number(view.columnCount, 1)), 1, 20000), first: clamp(Math.trunc(number(view.startItem, 0)), 0, 1e6),
      rowHeight: clamp(Math.trunc(number(view.rowHeight, 241300) / 9525), 4, 1000)
    }
  }
}

// ---- Drawing ----

// Distances in px, as measured in pictures of Excel for Windows at 100%.
const MARGIN = 9, GAP = 3, BAR = 17

const thick = line => line ? { medium: 2, thick: 3 }[line.style] ?? 1 : 0

/** Fills a box and draws its border inside; one that is equal on all sides may have round corners. */
function drawBox(ctx, { fill, stops, down, border = {} }, x, y, w, h, radius = 0) {
  if (w <= 0 || h <= 0) return
  const { left, right, top, bottom } = border, t = left && right && top && bottom ? thick(top) : 0
  if (stops) {
    fill = down ? ctx.createLinearGradient(0, y, 0, y + h) : ctx.createLinearGradient(x, 0, x + w, 0)
    for (const [at, color] of stops) fill.addColorStop(at, color)
  }
  ctx.beginPath()
  ctx.roundRect(x + t / 2, y + t / 2, Math.max(0, w - t), Math.max(0, h - t), radius)
  if (fill) { ctx.fillStyle = fill; ctx.fill() }
  if (t) {
    ctx.strokeStyle = top.color
    ctx.lineWidth = t
    ctx.stroke()
    return
  }
  for (const [line, ...box] of [[left, x, y, thick(left), h], [right, x + w - thick(right), y, thick(right), h], [top, x, y, w, thick(top)], [bottom, x, y + h - thick(bottom), w, thick(bottom)]]) {
    if (line) { ctx.fillStyle = line.color; ctx.fillRect(...box) }
  }
}

/** One line of text in the middle of a height, cut with "..." where it is wider than `room`. */
function drawLabel(ctx, font, text, x, y, h, room) {
  ctx.font = cssFont(font)
  text = text.slice(0, clamp(Math.ceil(room), 1, 1000)).replace(/\s+/g, ' ')
  const fits = s => ctx.measureText(s).width <= room
  if (!fits(text)) {
    let low = 0, high = text.length
    while (low < high) { const n = (low + high + 1) >> 1; if (fits(text.slice(0, n).trimEnd() + '...')) low = n; else high = n - 1 }
    text = text.slice(0, low).trimEnd() + '...'
  }
  const { width, fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText(text), base = Math.round(y + (h - ascent - descent) / 2 + ascent)
  ctx.textAlign = 'left'
  ctx.fillStyle = font.color
  ctx.fillText(text, x, base)
  drawLines(ctx, font, x, base, width)
}

/** The two buttons beside the caption: multi-select, and clear filter, which is grey without a filter. */
function drawIcons(ctx, x, y, filtered) {
  const lines = (color, ...paths) => {
    ctx.strokeStyle = color
    ctx.beginPath()
    for (const [a, b, ...rest] of paths) { ctx.moveTo(x + a, y + b); for (let i = 0; i < rest.length; i += 2) ctx.lineTo(x + rest[i], y + rest[i + 1]) }
  }
  ctx.lineWidth = 1
  for (const row of [0, 5, 10]) { lines('#414842', [0.5, row + 2, 2.5, row + 4, 6.5, row], [8, row + 3.5, 16, row + 3.5]); ctx.stroke() }
  lines(filtered ? '#414842' : '#999999', [37.5, 16, 37.5, 8.5, 31.5, 2.5, 31.5, 0.5, 46.5, 0.5, 46.5, 2.5, 40.5, 8.5])
  ctx.fillStyle = filtered ? '#f0f5fa' : '#f0f0f0'
  ctx.fill()
  ctx.stroke()
  lines(filtered ? '#dc8f39' : '#b9bac7', [40.5, 9.5, 46.5, 15.5], [46.5, 9.5, 40.5, 15.5])
  ctx.stroke()
}

export function drawSlicer(ctx, { caption, items, filtered, style, font, columns, first, rowHeight, budget }, w, h) {
  const { frame, header, buttons } = style, pen = el => ({ ...font, color: '#000000', ...el.font }), inner = w - 2 * MARGIN
  ctx.beginPath()
  ctx.rect(0, 0, w, h)
  ctx.clip()
  // A slicer without a fill still hides the cells below it.
  drawBox(ctx, { ...frame, fill: frame.fill ?? '#ffffff' }, 0, 0, w, h)
  let top = MARGIN
  if (caption !== null) {
    const f = pen(header), height = Math.round(shapeLineHeight(f)) + 8
    const { left, right, top: upper } = frame.border ?? {}, filled = header.fill || header.stops // as wide as the frame, or else a line between the margins
    if (filled) drawBox(ctx, header, thick(left), thick(upper), w - thick(left) - thick(right), height + 2 - thick(upper))
    else drawBox(ctx, header, MARGIN, 1, inner, height + 1)
    drawLabel(ctx, f, caption, MARGIN, 1, height, w - 72)
    drawIcons(ctx, w - 59, Math.round((height - 14) / 2), filtered)
    top = height + 6
  }

  const height = h - MARGIN - top, pitch = rowHeight + GAP
  if (height <= 0 || inner <= 0) return
  columns = Math.min(columns, Math.ceil(inner / (GAP + 1)))
  const rows = Math.ceil(items.length / columns), scrolls = rows * pitch - GAP > height
  const start = scrolls ? Math.min(Math.floor(first / columns), Math.ceil((rows * pitch - GAP - height) / pitch)) : 0
  const width = Math.floor(((scrolls ? inner - BAR - 5 : inner) - GAP * (columns - 1)) / columns)
  ctx.save()
  ctx.beginPath()
  ctx.rect(0, top, w, height)
  ctx.clip()
  const shown = items.slice(start * columns, start * columns + Math.max(0, Math.min(Math.floor(budget.buttons), Math.ceil(height / pitch) * columns)))
  for (const { text } of shown) budget.buttons -= 1 + Math.min(text.length, width) / 100
  shown.forEach(({ text, on, empty }, i) => {
    const look = buttons[(on ? 0 : 1) + (empty ? 2 : 0)], x = MARGIN + (i % columns) * (width + GAP), y = top + Math.floor(i / columns) * pitch
    drawBox(ctx, look, x, y, width, rowHeight, 2)
    if (width > 20) drawLabel(ctx, pen(look), text, x + 9, y, rowHeight, width - 20)
  })
  ctx.restore()
  if (!scrolls || inner < BAR) return
  const x = w - MARGIN - BAR, track = Math.max(0, height - 36), all = rows * pitch, thumb = Math.max(Math.min(track, 8), Math.floor(track * height / all))
  ctx.fillStyle = '#f0f0f0'
  ctx.fillRect(x, top, BAR, height)
  ctx.fillStyle = '#858684'
  ctx.fillRect(x + 7, top + 18 + Math.round(Math.min(track - thumb, track * start * pitch / all)), 3, thumb)
}
