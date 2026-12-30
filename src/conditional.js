import { layerFill } from './cellfill.js'
import { fillsCell, formatsZero, formatValue } from './format.js'
import { CellError, compare, compile, evaluate, parseRange, percentile } from './formula.js'
import { isOn, kid, kids, number } from './xml.js'

// ---- Reading ----

const descendant = (node, name) => { for (const k of node?.kids ?? []) { const hit = k.name === name ? k : descendant(k, name); if (hit) return hit } }
const limits = node => kids(node, 'cfvo').map(v => ({ type: v.attrs.type, value: v.attrs.val ?? kid(v, 'f')?.text, gte: isOn(v.attrs.gte ?? '1') }))

/** Rules of a <worksheet>, most important first. `readDxf` turns a <dxf> into a partial style. */
export function readRules(root, dxfs, color, readDxf) {
  const rules = [], later = new Map()
  const add = (group, sqref, extended) => {
    const areas = (sqref ?? '').trim().split(/\s+/).map(parseRange).filter(Boolean)
    for (const node of kids(group, 'cfRule')) {
      const a = node.attrs, formulas = kids(node, extended ? 'f' : 'formula').map(f => f.text)
      const bar = kid(node, 'dataBar'), scale = kid(node, 'colorScale'), icons = kid(node, 'iconSet')
      if (extended && bar && later.has(a.id)) { // Excel 2010 details of a bar that is also stored the old way
        Object.assign(later.get(a.id), { bar: readBar(bar, color, true, later.get(a.id).bar) })
        continue
      }
      const rule = {
        areas, type: a.type, priority: number(a.priority, 1e9), stop: isOn(a.stopIfTrue), attrs: a, formulas,
        style: extended ? kid(node, 'dxf') && readDxf(kid(node, 'dxf')) : dxfs[a.dxfId],
        bar: bar && readBar(bar, color, extended), scale: scale && { limits: limits(scale), colors: kids(scale, 'color').map(color) },
        icons: icons && {
          set: icons.attrs.iconSet ?? '3TrafficLights1', limits: limits(icons), reverse: isOn(icons.attrs.reverse), hide: !isOn(icons.attrs.showValue ?? '1'),
          custom: kids(icons, 'cfIcon').map(i => [i.attrs.iconSet, number(i.attrs.iconId, 0)])
        }
      }
      if (areas.length) rules.push(rule)
      const id = !extended && descendant(kid(node, 'extLst'), 'id')?.text
      if (id) later.set(id, rule)
    }
  }
  for (const group of kids(root, 'conditionalFormatting')) add(group, group.attrs.sqref, false)
  for (const ext of kids(kid(root, 'extLst'), 'ext')) {
    for (const group of kids(kid(ext, 'conditionalFormattings'), 'conditionalFormatting')) add(group, kid(group, 'sqref')?.text, true)
  }
  return rules.sort((a, b) => a.priority - b.priority)
}

function readBar(node, color, extended, old) {
  const a = node.attrs, fill = color(kid(node, extended ? 'fillColor' : 'color')) ?? old?.color ?? '#638ec6'
  return {
    // Some programs leave the value out in the newer copy of the rule.
    limits: limits(node).map((l, i) => l.value === undefined && !/min|max/i.test(l.type) ? old?.limits[i] ?? l : l), color: fill, hide: !isOn(a.showValue ?? '1'), low: number(a.minLength, extended ? 0 : 10) / 100, high: number(a.maxLength, extended ? 100 : 90) / 100,
    gradient: isOn(a.gradient ?? '1'), border: color(kid(node, 'borderColor')), axis: extended ? a.axisPosition ?? 'automatic' : 'none', rtl: { leftToRight: false, rightToLeft: true }[a.direction],
    negative: extended && !isOn(a.negativeBarColorSameAsPositive) ? color(kid(node, 'negativeFillColor')) ?? '#ff0000' : fill,
    negativeBorder: extended && !isOn(a.negativeBarBorderColorSameAsPositive ?? '1') ? color(kid(node, 'negativeBorderColor')) : color(kid(node, 'borderColor'))
  }
}

/** All formula texts of the rules, to find out which other sheets they read. */
export const formulaTexts = rules => rules.flatMap(r => [...r.formulas, ...[r.bar, r.scale, r.icons].flatMap(x => x ? x.limits.filter(l => l.type === 'formula').map(l => l.value ?? '') : [])])

// ---- Applying ----

const OPERATORS = {
  equal: (v, a) => compare(v, a) === 0, notEqual: (v, a) => compare(v, a) !== 0, lessThan: (v, a) => compare(v, a) < 0, greaterThan: (v, a) => compare(v, a) > 0,
  lessThanOrEqual: (v, a) => compare(v, a) <= 0, greaterThanOrEqual: (v, a) => compare(v, a) >= 0,
  between: (v, a, b) => { if (compare(a, b) > 0) [a, b] = [b, a]; return compare(v, a) >= 0 && compare(v, b) <= 0 },
  notBetween: (v, a, b) => !OPERATORS.between(v, a, b)
}
const TEXT_TESTS = {
  containsText: (s, t) => s.includes(t), notContainsText: (s, t) => !s.includes(t), beginsWith: (s, t) => s.startsWith(t), endsWith: (s, t) => s.endsWith(t),
  containsBlanks: s => !s.trim(), notContainsBlanks: s => !!s.trim()
}
const truthy = v => !(v instanceof CellError) && (typeof v === 'string' ? /^true$/i.test(v) : !!v)
const mix = (a, b, t) => '#' + [1, 3, 5].map(i => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, '0')).join('')

/** Test for one rule: (r, c, value) => whether it applies, or what to draw. */
function prepare(rule, book, name) {
  const { areas, type, attrs, formulas } = rule
  const base = { r: Math.min(...areas.map(a => a.r)), c: Math.min(...areas.map(a => a.c)) }
  const compiled = formulas.map(f => compile(f, base)), at = (i, r, c) => evaluate(compiled[i], book, name, r, c)

  if (type === 'cellIs') {
    const test = OPERATORS[attrs.operator ?? 'equal']
    return test && ((r, c, v) => {
      const [a, b] = compiled.map((_, i) => at(i, r, c))
      if ([v, a, b].some(x => x instanceof CellError)) return false
      return test(v, a, b)
    })
  }
  const data = book.values(name)
  const values = () => {
    const out = []
    for (const a of areas) {
      book.spend((Math.min(a.r2, data.rows) - a.r + 1) * (Math.min(a.c2, data.cols) - a.c + 1))
      for (let r = a.r; r <= Math.min(a.r2, data.rows - 1); r++) for (let c = a.c; c <= Math.min(a.c2, data.cols - 1); c++) { const v = data.map.get(r * 16384 + c); if (v !== undefined) out.push(v) }
    }
    return out
  }
  const sorted = () => values().filter(v => typeof v === 'number').sort((a, b) => a - b)

  if (type === 'duplicateValues' || type === 'uniqueValues') {
    const count = new Map(), key = v => typeof v === 'string' ? 's' + v.toLowerCase() : typeof v + String(v)
    for (const v of values()) count.set(key(v), (count.get(key(v)) ?? 0) + 1)
    return (r, c, v) => v !== null && !(v instanceof CellError) && (count.get(key(v)) > 1) === (type === 'duplicateValues')
  }
  if (type === 'top10') {
    const list = sorted(), rank = number(attrs.rank, 10), n = Math.max(1, Math.floor(isOn(attrs.percent) ? list.length * rank / 100 : rank))
    const limit = isOn(attrs.bottom) ? list[Math.min(n, list.length) - 1] : list[Math.max(0, list.length - n)]
    return (r, c, v) => typeof v === 'number' && (isOn(attrs.bottom) ? v <= limit : v >= limit)
  }
  if (type === 'aboveAverage') {
    const list = sorted(), mean = list.reduce((a, b) => a + b, 0) / list.length, above = isOn(attrs.aboveAverage ?? '1'), k = number(attrs.stdDev, 0)
    const deviation = k ? Math.sqrt(list.reduce((s, x) => s + (x - mean) ** 2, 0) / (list.length - 1)) * k : 0, limit = above ? mean + deviation : mean - deviation
    return (r, c, v) => typeof v === 'number' && (above ? v > limit : v < limit || false) || (isOn(attrs.equalAverage) && v === limit)
  }
  if (rule.bar || rule.scale || rule.icons) return measure(rule, sorted(), base, book, name)
  if (type === 'containsErrors' || type === 'notContainsErrors') return (r, c, v) => v instanceof CellError === (type === 'containsErrors')
  // Excel stores the formula of text and date rules too; only other programs leave it out.
  if (compiled.length) return (r, c) => truthy(at(0, r, c))
  const test = TEXT_TESTS[type]
  return test && ((r, c, v) => !(v instanceof CellError) && test(String(v ?? '').toLowerCase(), (attrs.text ?? '').toLowerCase()))
}

function measure({ bar, scale, icons }, list, base, book, name) {
  const lowest = list[0] ?? 0, highest = list.at(-1) ?? 0
  const limit = ({ type, value }) => {
    if (type === 'min') return lowest
    if (type === 'max') return highest
    if (type === 'autoMin') return Math.min(0, lowest)
    if (type === 'autoMax') return Math.max(0, highest)
    if (type === 'percentile') return list.length ? percentile(list, number(value, 0) / 100) : 0
    // A number may also be a formula, for example a reference to a cell.
    const n = value !== undefined && Number.isFinite(+value) ? +value : +evaluate(compile(value ?? '0', base), book, name, base.r, base.c)
    return type === 'percent' ? lowest + (highest - lowest) * n / 100 : n
  }
  const stops = (bar ?? scale ?? icons).limits.map(limit)
  if (stops.some(Number.isNaN)) return null

  if (scale) {
    const { colors } = scale
    if (stops.length < 2 || colors.length < stops.length || colors.includes(null)) return null
    return (r, c, v) => {
      if (typeof v !== 'number') return null
      let i = 0
      while (i < stops.length - 2 && v > stops[i + 1]) i++
      const span = stops[i + 1] - stops[i], t = span > 0 ? (v - stops[i]) / span : v >= stops[i + 1] ? 1 : 0
      return { fill: mix(colors[i], colors[i + 1], Math.min(1, Math.max(0, t))) }
    }
  }
  if (icons) {
    const set = Array.from({ length: stops.length }, (_, i) => icons.custom[i] ?? [icons.set, i])
    return (r, c, v) => {
      if (typeof v !== 'number') return null
      let i = stops.length - 1
      while (i > 0 && !(icons.limits[i].gte ? v >= stops[i] : v > stops[i])) i--
      return { icon: icons.custom.length ? set[i] : set[icons.reverse ? stops.length - 1 - i : i], hide: icons.hide }
    }
  }
  const [min, max] = stops, signed = bar.axis !== 'none' && min < 0
  const zero = !signed ? 0 : bar.axis === 'middle' ? 0.5 : max <= 0 ? 1 : -min / (max - min)
  return (r, c, v) => {
    if (typeof v !== 'number') return null
    const t = max > min ? Math.min(1, Math.max(0, (v - min) / (max - min))) : v >= max ? 1 : 0, negative = signed && v < 0
    let end = bar.low + t * (bar.high - bar.low)
    if (signed) end = bar.axis === 'middle' ? 0.5 + Math.min(1, Math.max(-1, v / Math.max(-min, max))) / 2 : max <= 0 ? Math.min(1, v / min) * -1 + 1 : t
    let from = Math.min(zero, end), to = Math.max(zero, end)
    if (bar.rtl) [from, to] = [1 - to, 1 - from]
    return {
      bar: { from, to, color: negative ? bar.negative : bar.color, border: negative ? bar.negativeBorder : bar.border, gradient: bar.gradient, back: negative !== bar.rtl, axis: signed && zero < 1 && zero > 0 ? bar.rtl ? 1 - zero : zero : null },
      hide: bar.hide
    }
  }
}

const NO_BORDER = { left: null, right: null, top: null, bottom: null }

/** Works the rules into the cells of a sheet; adds cells where only a rule gives the cell something to show. */
export function applyRules(sheet, rules, book, name, warn) {
  const { cells, rows, cols, blockers } = sheet, data = book.values(name), found = new Map()
  try {
    for (const rule of rules) {
      if (rule.bar) rule.bar.rtl ??= !!sheet.rtl // "context" follows the sheet
      let test
      try { test = prepare(rule, book, name) } catch (e) {
        if (e === book.exhausted) throw e
        warn(`conditional format skipped: ${e.message ?? e.code}`)
        continue
      }
      if (!test) { if (!TEXT_TESTS[rule.type] && !rule.bar && !rule.scale && !rule.icons) warn(`conditional format skipped: ${rule.type}`); continue }
      for (const area of rule.areas) {
        for (let r = area.r; r <= Math.min(area.r2, rows.length - 1); r++) {
          if (!rows[r]) continue
          for (let c = area.c; c <= Math.min(area.c2, cols.length - 1); c++) {
            if (!cols[c]) continue
            book.spend(1)
            const key = r * 16384 + c, state = found.get(key) ?? { r, c }
            if (state.stopped) continue
            const hit = test(r, c, data.map.get(key) ?? null)
            if (!hit) continue
            found.set(key, state)
            if (rule.stop) state.stopped = true
            const add = hit === true ? rule.style ?? {} : hit
            // The first rule to set something wins.
            state.font = { ...add.font, ...state.font }
            state.border = { ...add.border, ...state.border }
            for (const k of ['fill', 'code', 'bar', 'icon']) state[k] ??= add[k]
            state.hide ||= add.hide
          }
        }
      }
    }
  } catch (e) {
    if (e !== book.exhausted) throw e
    warn('conditional formats skipped: the rules take too long to work out')
  }

  const existing = new Map(cells.map(cell => [cell.r * 16384 + cell.c, cell]))
  for (const [key, state] of found) {
    let cell = existing.get(key)
    if (!cell) {
      if (!state.fill && !state.bar && !Object.values(state.border).some(Boolean)) continue
      cells.push(cell = { r: state.r, c: state.c, type: 's', text: '', style: { ...sheet.plain, fill: null, border: NO_BORDER } })
    }
    const { style } = cell, value = data.map.get(key)
    cell.style = { ...style, font: { ...style.font, ...state.font }, fill: layerFill(state.fill, style.fill), border: { ...style.border, ...state.border } }
    if (state.code && typeof value === 'number') { cell.text = formatValue(value, state.code, book.date1904); cell.filled = fillsCell(value, state.code); delete cell.value }
    if (state.code && 'hidden' in cell) cell.hidden = !formatsZero(state.code)
    if (state.hide && cell.text) { cell.text = ''; blockers.push({ r: state.r, c: state.c }) }
    cell.bar = state.bar
    cell.icon = state.icon
  }
}

// ---- Drawing ----

/** A data bar in the cell box x, y, w, h. */
export function drawBar(ctx, { from, to, color, border, gradient, back, axis }, x, y, w, h) {
  const left = x + 3 + from * (w - 5), width = (to - from) * (w - 5), top = y + 3, height = h - 5
  if (width > 0 && height > 0) {
    ctx.fillStyle = color
    if (gradient) {
      ctx.fillStyle = ctx.createLinearGradient(left, 0, left + width, 0)
      ctx.fillStyle.addColorStop(back ? 1 : 0, color)
      ctx.fillStyle.addColorStop(back ? 0 : 1, mix(color, '#ffffff', 0.85))
    }
    ctx.fillRect(left, top, width, height)
    if (border) { ctx.strokeStyle = border; ctx.lineWidth = 1; ctx.strokeRect(left + 0.5, top + 0.5, Math.max(0, width - 1), Math.max(0, height - 1)) }
  }
  if (axis !== null) {
    ctx.fillStyle = '#000000'
    for (let i = y + 1; i < y + h; i += 4) ctx.fillRect(x + 3 + axis * (w - 5), i, 1, 2)
  }
}

const RED = '#d65532', YELLOW = '#eac282', GREEN = '#68a490', GRAY = '#7f7f7f', BLACK = '#404040', PINK = '#f0a5a0', BLUE = '#4a7ebb'
// Each icon: [shape, colour, detail], lowest value first.
const ICONS = {
  '3Arrows': [['arrow', RED, 90], ['arrow', YELLOW, 0], ['arrow', GREEN, -90]], '3ArrowsGray': [90, 0, -90].map(a => ['arrow', GRAY, a]),
  '4Arrows': [['arrow', RED, 90], ['arrow', YELLOW, 45], ['arrow', YELLOW, -45], ['arrow', GREEN, -90]], '4ArrowsGray': [90, 45, -45, -90].map(a => ['arrow', GRAY, a]),
  '5Arrows': [['arrow', RED, 90], ['arrow', YELLOW, 45], ['arrow', YELLOW, 0], ['arrow', YELLOW, -45], ['arrow', GREEN, -90]], '5ArrowsGray': [90, 45, 0, -45, -90].map(a => ['arrow', GRAY, a]),
  '3Flags': [RED, YELLOW, GREEN].map(c => ['flag', c]), '3TrafficLights1': [RED, YELLOW, GREEN].map(c => ['circle', c]), '3TrafficLights2': [RED, YELLOW, GREEN].map(c => ['light', c]),
  '4TrafficLights': [BLACK, RED, YELLOW, GREEN].map(c => ['circle', c]), '4RedToBlack': [BLACK, '#b1b1b1', PINK, RED].map(c => ['circle', c]),
  '3Signs': [['diamond', RED], ['triangle', YELLOW], ['circle', GREEN]], '3Symbols': [['circle', RED, '✕'], ['circle', YELLOW, '!'], ['circle', GREEN, '✓']],
  '3Symbols2': [['mark', RED, '✕'], ['mark', YELLOW, '!'], ['mark', GREEN, '✓']], '3Triangles': [['triangle', RED, 180], ['dash', YELLOW], ['triangle', GREEN, 0]],
  '3Stars': [0, 0.5, 1].map(n => ['star', YELLOW, n]), '4Rating': [1, 2, 3, 4].map(n => ['bars', BLUE, n]), '5Rating': [0, 1, 2, 3, 4].map(n => ['bars', BLUE, n]),
  '5Quarters': [0, 1, 2, 3, 4].map(n => ['pie', BLACK, n / 4]), '5Boxes': [0, 1, 2, 3, 4].map(n => ['boxes', BLUE, n])
}

/** One icon of an icon set in a square of the given size. */
export function drawIcon(ctx, [set, index], x, y, size) {
  const [shape, color, detail] = ICONS[set]?.[index] ?? [] // NoIcons and unknown sets draw nothing
  if (!shape) return
  const path = points => { ctx.beginPath(); for (const [px, py] of points) ctx.lineTo(px, py); ctx.closePath(); ctx.fill() }
  const disc = (radius, from = 0, to = 2 * Math.PI) => { ctx.beginPath(); if (to - from < 6) ctx.moveTo(0, 0); ctx.arc(0, 0, radius, from, to); ctx.fill() }
  const mark = (s, fill) => { ctx.fillStyle = fill; ctx.font = 'bold 1.5px Arial, "Segoe UI Symbol", "Apple Symbols", sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(s, 0, 0.08) }
  ctx.save()
  ctx.translate(x + size / 2, y + size / 2)
  ctx.scale(size / 2, size / 2) // the icon now spans -1..1
  ctx.fillStyle = color
  if (shape === 'arrow') { ctx.rotate(detail * Math.PI / 180); path([[-0.85, -0.3], [0, -0.3], [0, -0.85], [0.9, 0], [0, 0.85], [0, 0.3], [-0.85, 0.3]]) }
  else if (shape === 'circle') { disc(0.85); if (detail) mark(detail, '#ffffff') }
  else if (shape === 'light') { ctx.fillStyle = BLACK; ctx.fillRect(-0.9, -0.9, 1.8, 1.8); ctx.fillStyle = color; disc(0.7) }
  else if (shape === 'flag') { path([[-0.5, -0.9], [0.9, -0.35], [-0.5, 0.2]]); ctx.fillStyle = BLACK; ctx.fillRect(-0.7, -0.9, 0.2, 1.8) }
  else if (shape === 'diamond') path([[0, -0.9], [0.9, 0], [0, 0.9], [-0.9, 0]])
  else if (shape === 'triangle') { ctx.rotate((detail ?? 0) * Math.PI / 180); path([[0, -0.75], [0.9, 0.7], [-0.9, 0.7]]) }
  else if (shape === 'dash') ctx.fillRect(-0.85, -0.2, 1.7, 0.4)
  else if (shape === 'mark') mark(detail, color)
  else if (shape === 'pie') { ctx.fillStyle = '#d9d9d9'; disc(0.85); ctx.fillStyle = color; if (detail) disc(0.85, -Math.PI / 2, -Math.PI / 2 + detail * 2 * Math.PI) }
  else if (shape === 'bars') for (let i = 0; i < 4; i++) { ctx.fillStyle = i < detail ? color : '#d0d0d0'; ctx.fillRect(-0.9 + i * 0.47, 0.5 - i * 0.45, 0.38, 0.4 + i * 0.45) }
  else if (shape === 'boxes') for (let i = 0; i < 4; i++) { ctx.fillStyle = i < detail ? color : '#d0d0d0'; ctx.fillRect(i % 2 ? 0.05 : -0.85, i < 2 ? 0.05 : -0.85, 0.8, 0.8) }
  else if (shape === 'star') {
    const points = Array.from({ length: 10 }, (_, i) => [Math.sin(i * Math.PI / 5) * (i % 2 ? 0.4 : 0.95), -Math.cos(i * Math.PI / 5) * (i % 2 ? 0.4 : 0.95)])
    ctx.fillStyle = '#d9d9d9'
    path(points)
    ctx.beginPath()
    ctx.rect(-1, -1, 2 * detail, 2)
    ctx.clip()
    ctx.fillStyle = color
    path(points)
  }
  ctx.restore()
}
