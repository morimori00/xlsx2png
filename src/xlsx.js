import { readCellPictures } from './cellpictures.js'
import { readCellFill } from './cellfill.js'
import { readChart, uncached } from './chart.js'
import { chartExFormulas, readChartEx } from './chartex.js'
import { loadChartShapes } from './chartshapes.js'
import { applyTint } from './color.js'
import { applyRules, formulaTexts, readRules } from './conditional.js'
import { readControls, readState } from './controls.js'
import { allShapes, readDrawing, readTheme } from './drawing.js'
import { readFilter } from './filter.js'
import { digitWidth } from './fonts.js'
import { builtinPivotStyle, paintPivot, readPivot } from './pivot.js'
import { loadSlicers } from './slicer.js'
import { readRuns, runFonts } from './rich.js'
import { builtinStyle, customStyles, paintTable, readTable } from './table.js'
import { fillSparklines, readSparklines, sparklineTexts } from './sparkline.js'
import { builtinFormats, fillsCell, formatColor, formatsZero, formatValue, general } from './format.js'
import { CellError, parseRange } from './formula.js'
import { readNotes } from './notes.js'
import { readUnderline } from './text.js'
import { flag, isOn, kid, kids, number, parseXml } from './xml.js'
import { loadDiagrams } from './smartart.js'

const MAX_PART = 256 * 1024 * 1024

// ---- ZIP ----

async function openZip(data) {
  const bytes = data instanceof Blob ? new Uint8Array(await data.arrayBuffer())
    : ArrayBuffer.isView(data) ? new Uint8Array(data.buffer, data.byteOffset, data.byteLength)
    : new Uint8Array(data)
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length > 8 && view.getUint32(0) === 0xd0cf11e0) {
    throw new Error('Legacy .xls or password-protected workbooks are not supported; save as an unprotected .xlsx')
  }
  let end = bytes.length - 22
  const lowest = Math.max(0, end - 65535)
  while (end >= lowest && view.getUint32(end, true) !== 0x06054b50) end--
  if (end < lowest) throw new Error('Not an .xlsx file (no ZIP directory found)')

  const entries = new Map(), decoder = new TextDecoder()
  let p = view.getUint32(end + 16, true)
  for (let n = view.getUint16(end + 10, true); n > 0; n--) {
    if (p + 46 > bytes.length || view.getUint32(p, true) !== 0x02014b50) throw new Error('Corrupt .xlsx file (bad ZIP directory)')
    const nameLength = view.getUint16(p + 28, true)
    const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLength))
    entries.set(name.replaceAll('\\', '/').replace(/^\//, '').toLowerCase(), {
      method: view.getUint16(p + 10, true), size: view.getUint32(p + 20, true), offset: view.getUint32(p + 42, true)
    })
    p += 46 + nameLength + view.getUint16(p + 30, true) + view.getUint16(p + 32, true)
  }

  /** Text (or bytes) of a part, or null if the archive has no such part. */
  return async (path, binary = false) => {
    const e = entries.get(path.toLowerCase())
    if (!e) return null
    if (e.offset + 30 > bytes.length) throw new Error(`Corrupt .xlsx file (${path})`)
    const start = e.offset + 30 + view.getUint16(e.offset + 26, true) + view.getUint16(e.offset + 28, true)
    const raw = bytes.subarray(start, start + e.size)
    if (e.method !== 0 && e.method !== 8) throw new Error(`Unsupported ZIP compression in ${path}`)
    let stream = new Blob([raw]).stream()
    if (e.method === 8) stream = stream.pipeThrough(new DecompressionStream('deflate-raw'))
    const text = new TextDecoder(), reader = stream.getReader()
    const chunks = []
    let out = '', total = 0
    try {
      for (let r; !(r = await reader.read()).done;) {
        if ((total += r.value.length) > MAX_PART) break
        if (binary) chunks.push(r.value)
        else out += text.decode(r.value, { stream: true })
      }
    } catch (cause) {
      throw new Error(`Corrupt .xlsx file (${path})`, { cause })
    }
    if (total > MAX_PART) {
      reader.cancel().catch(() => {})
      throw new Error(`${path} is too large`)
    }
    return binary ? new Uint8Array(await new Blob(chunks).arrayBuffer()) : out + text.decode()
  }
}

const unescape = s => s.replace(/_x([\da-f]{4})_/gi, (_, h) => String.fromCharCode(parseInt(h, 16))).replace(/\r\n?/g, '\n')
/** Text of <si>/<is>: its <t> plus those of the <r> runs; <rPh> (furigana) is skipped. */
const richText = node => unescape((node?.kids ?? []).map(k =>
  k.name === 't' ? k.text : k.name === 'r' ? kids(k, 't').map(t => t.text).join('') : '').join(''))

// ---- Relationships ----

function resolvePath(base, target) {
  const out = target.startsWith('/') ? [] : base.split('/').slice(0, -1)
  for (const part of target.split('/')) {
    if (part === '..') out.pop()
    else if (part && part !== '.') out.push(part)
  }
  return out.join('/')
}

/** Relationships of a part: [{ id, type (last URL segment), path }] */
async function relations(read, part) {
  const cut = part.lastIndexOf('/') + 1
  const xml = await read(`${part.slice(0, cut)}_rels/${part.slice(cut)}.rels`)
  return kids(xml && parseXml(xml), 'Relationship').filter(r => r.attrs.TargetMode !== 'External').map(({ attrs }) => ({
    id: attrs.Id, type: (attrs.Type ?? '').split('/').at(-1), path: resolvePath(part, attrs.Target ?? '')
  }))
}

// ---- Styles ----

const BASIC = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF'
const PALETTE = `${BASIC} ${BASIC} 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080
 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99
 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333 000000 FFFFFF`.split(/\s+/)

function readStyles(root, theme) {
  const custom = kids(kid(kid(root, 'colors'), 'indexedColors'), 'rgbColor').map(c => c.attrs.rgb?.slice(-6))
  const color = node => {
    const a = node?.attrs
    if (!a || isOn(a.auto)) return null
    const hex = a.rgb?.slice(-6) ?? (a.theme !== undefined ? theme[a.theme] : custom[a.indexed] ?? PALETTE[a.indexed])
    if (!/^[\da-f]{6}$/i.test(hex ?? '')) return null
    return '#' + (number(a.tint, 0) ? applyTint(hex, +a.tint) : hex).toLowerCase()
  }

  const fonts = kids(kid(root, 'fonts'), 'font').map(f => ({
    name: kid(f, 'name')?.attrs.val ?? 'Calibri', size: Math.min(409, number(kid(f, 'sz')?.attrs.val, 11)) || 11,
    bold: flag(f, 'b'), italic: flag(f, 'i'), strike: flag(f, 'strike'),
    underline: readUnderline(kid(f, 'u')), color: color(kid(f, 'color')) ?? '#000000',
    ...(/^(super|sub)script$/.test(kid(f, 'vertAlign')?.attrs.val) && { script: kid(f, 'vertAlign').attrs.val })
  }))
  if (!fonts.length) fonts.push({ name: 'Calibri', size: 11, bold: false, italic: false, strike: false, underline: false, color: '#000000' })
  const fills = kids(kid(root, 'fills'), 'fill').map(f => readCellFill(f, color))
  const readSide = (b, ...names) => {
    const s = names.map(n => kid(b, n)).find(Boolean), style = s?.attrs.style
    return style && style !== 'none' ? { style, color: color(kid(s, 'color')) ?? '#000000' } : null
  }
  const readBorder = b => ({ left: readSide(b, 'left', 'start'), right: readSide(b, 'right', 'end'), top: readSide(b, 'top'), bottom: readSide(b, 'bottom') })
  const borders = kids(kid(root, 'borders'), 'border').map(b => {
    const border = readBorder(b), diagonal = readSide(b, 'diagonal')
    if (diagonal && isOn(b.attrs.diagonalUp)) border.up = diagonal
    if (diagonal && isOn(b.attrs.diagonalDown)) border.down = diagonal
    return border
  })
  const codes = { ...builtinFormats }
  for (const { attrs } of kids(kid(root, 'numFmts'), 'numFmt')) codes[attrs.numFmtId] = attrs.formatCode

  /** Shrink to fit is for a single line that starts in its own cell. */
  const shrinks = a => isOn(a.shrinkToFit) && !isOn(a.wrapText) && /^(general|left|center|right)$/.test(a.horizontal ?? 'general') && !/^(justify|distributed)$/.test(a.vertical)
  /** "Justify distributed"; as in Excel's dialog, not together with an indent. */
  const evenEnds = a => isOn(a.justifyLastLine) && !number(a.indent, 0)
  const xfs = kids(kid(root, 'cellXfs'), 'xf').map(xf => {
    const { fontId, fillId, borderId, numFmtId } = xf.attrs, a = kid(xf, 'alignment')?.attrs ?? {}
    return {
      code: codes[numFmtId] ?? 'General',
      style: {
        font: fonts[fontId] ?? fonts[0], fill: fills[fillId] ?? null,
        border: borders[borderId] ?? { left: null, right: null, top: null, bottom: null },
        align: { h: a.horizontal ?? 'general', v: a.vertical ?? 'bottom', wrap: isOn(a.wrapText), indent: number(a.indent, 0), ...(number(a.textRotation, 0) && { rotation: +a.textRotation }), ...(shrinks(a) && { shrink: true }), ...(evenEnds(a) && { lastLine: true }), ...(/^[12]$/.test(a.readingOrder) && { readingOrder: +a.readingOrder }) }
      }
    }
  })
  if (!xfs.length) {
    xfs.push({ code: 'General', style: { font: fonts[0], fill: null, border: { left: null, right: null, top: null, bottom: null }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0 } } })
  }
  /** The part of a cell style that a conditional format or table style changes; `inner` are the lines between the cells of a table. */
  const readDxf = node => {
    const f = kid(node, 'font'), font = {}, border = {}
    for (const [key, tag] of [['bold', 'b'], ['italic', 'i'], ['strike', 'strike']]) if (kid(f, tag)) font[key] = flag(f, tag)
    if (kid(f, 'u')) font.underline = readUnderline(kid(f, 'u'))
    if (color(kid(f, 'color'))) font.color = color(kid(f, 'color'))
    for (const [side, line] of Object.entries(readBorder(kid(node, 'border')))) if (line) border[side] = line
    const inner = { vertical: readSide(kid(node, 'border'), 'vertical'), horizontal: readSide(kid(node, 'border'), 'horizontal') }
    const none = (kid(node, 'border')?.kids ?? []).filter(s => (s.attrs.style ?? 'none') === 'none').map(s => s.name) // <vertical/>: no line there
    return { font, border, inner, none, fill: readCellFill(kid(node, 'fill'), color, true) ?? undefined, code: kid(node, 'numFmt')?.attrs.formatCode }
  }
  const dxfs = kids(kid(root, 'dxfs'), 'dxf').map(readDxf), named = customStyles(root, dxfs)
  return { xfs, root, codes, font: fonts[0], digitWidth: digitWidth(fonts[0]), color, readDxf, dxfs, tableStyle: name => named.get(name) ?? builtinStyle(name, color) ?? builtinPivotStyle(name, color) }
}

// ---- Sheet ----

function parseRef(ref) {
  const m = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/i.exec(ref ?? '')
  if (!m) return null
  const c = [...m[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1, r = m[2] - 1
  return r >= 0 && r < 1048576 && c < 16384 ? { r, c } : null
}

/** Alignments that go on into the empty cells to the right with the same alignment. */
const ACROSS = /^(fill|centerContinuous)$/
// ponytail: a row formatted from end to end must not make the picture too wide
const MAX_ACROSS = 100

function readSheet(xml, { xfs, digitWidth, color, font }, strings, rich, date1904, shapes, tables, marks, pictures) {
  const cells = [], blockers = [], zeros = [], rowInfo = new Map(), blanks = new Map()
  let row = -1
  const root = parseXml(xml, 'row', node => {
    row = Math.min(1048575, Math.max(0, number(node.attrs.r, row + 2) - 1)) | 0
    rowInfo.set(row, node.attrs)
    let col = -1
    for (const c of kids(node, 'c')) {
      col = parseRef(c.attrs.r)?.c ?? col + 1
      let { code, style } = xfs[c.attrs.s] ?? xfs[0]
      const value = readValue(c, code, strings, date1904), tint = value.type === 'n' && code.includes('[') && formatColor(rawValue(c, strings, date1904), code)
      if (tint) style = { ...style, font: { ...style.font, color: '#' + PALETTE[tint + 7].toLowerCase() } }
      const cell = { r: row, c: col, ...value, style }
      if (col >= 16384) continue
      const picture = cell.type === 'e' && pictures.get(c.attrs.vm)
      if (picture) { cell.picture = picture; cell.text = '' }
      if (cell.type === 'n' && rawValue(c, strings, date1904) === 0) zeros.push([cell, code])
      // A number format that adds something to the text leaves no place for the runs.
      const at = c.attrs.t === 's' ? +kid(c, 'v')?.text : NaN
      const runs = rich.has(at) && cell.text === strings[at] ? rich.get(at) : c.attrs.t === 'inlineStr' && readRuns(kid(c, 'is'), cell.text, { color, font }, unescape)
      if (runs) cell.runs = runs
      if (cell.text || picture || style.fill || Object.values(style.border).some(Boolean)) cells.push(cell)
      // A formula giving "" looks empty but still stops text overflowing from its neighbours.
      if (!cell.text && (picture || kid(c, 'f'))) blockers.push(cell)
      if (ACROSS.test(style.align.h) && !kid(c, 'v') && !kid(c, 'is') && !kid(c, 'f')) blanks.set(row * 16384 + col, style.align.h)
    }
  })

  // A hidden zero keeps its text: it still stops the text of its neighbours and counts for the row height.
  // As in Excel, a number format with a section of its own for zeros still shows them.
  const view = kid(kid(root, 'sheetViews'), 'sheetView')?.attrs
  if (!isOn(view?.showZeros ?? '1')) for (const [cell, code] of zeros) cell.hidden = !formatsZero(code)

  for (const table of tables) styleTable(table, cells, rowInfo, xfs[0].style)

  for (const cell of cells) {
    if (!cell.text || !ACROSS.test(cell.style.align.h)) continue
    let c = cell.c
    while (c < Math.min(16383, cell.c + MAX_ACROSS) && blanks.get(cell.r * 16384 + c + 1) === cell.style.align.h) c++
    if (c > cell.c) cell.across = c
  }

  const sparklines = readSparklines(root, color)
  let lastRow = 0, lastCol = 0
  for (const { r, c, across = c } of [cells, marks, ...sparklines.map(g => g.items)].flat()) { lastRow = Math.max(lastRow, r); lastCol = Math.max(lastCol, across) }
  const merges = kids(kid(root, 'mergeCells'), 'mergeCell').flatMap(({ attrs }) => {
    const [a, b] = (attrs.ref ?? '').split(':').map(parseRef)
    if (!a || !b || a.r > lastRow || a.c > lastCol) return []
    return [{ r: Math.min(a.r, b.r), c: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) }]
  })
  if (cells.length || marks.length || sparklines.length) for (const m of merges) { lastRow = Math.max(lastRow, m.r2); lastCol = Math.max(lastCol, m.c2) }
  const format = kid(root, 'sheetFormatPr')?.attrs ?? {}
  const width = w => Math.trunc((256 * w + Math.trunc(128 / digitWidth)) / 256 * digitWidth)
  // Without an explicit default, Excel rounds "8 digits + 5px padding" up to a multiple of 8 px.
  const defaultWidth = format.defaultColWidth !== undefined ? width(number(format.defaultColWidth, 9))
    : Math.ceil((number(format.baseColWidth, 8) * digitWidth + 5) / 8) * 8
  const widths = Array(16384).fill(defaultWidth)
  for (const { attrs } of kids(kid(root, 'cols'), 'col')) {
    const px = isOn(attrs.hidden) ? 0 : attrs.width === undefined ? defaultWidth : Math.min(2000, Math.max(0, width(number(attrs.width, 9))))
    for (let c = Math.max(1, number(attrs.min, 1)); c <= Math.min(widths.length, number(attrs.max, 0)); c++) widths[c - 1] = px
  }
  const height = pt => Math.min(546, Math.max(0, Math.round(pt * 96 / 72)))
  const defaultHeight = isOn(format.zeroHeight) ? 0 : height(number(format.defaultRowHeight, 15))
  const heightOf = r => {
    const a = rowInfo.get(r), ht = number(a?.ht)
    return a && isOn(a.hidden) ? 0 : ht !== undefined ? height(ht) : a && !defaultHeight ? 20 : defaultHeight
  }
  /** Last index reached by `length` px from the start of index i; a shape ending exactly on an edge does not need the next one. */
  const reach = (i, length, size, limit) => { while (length > size(i) && i < limit) length -= size(i++); return i }
  for (const { from, to, shift, size } of shapes) {
    lastRow = Math.max(lastRow, from.r, to ? to.r - !to.dy : reach(from.r, from.dy + shift[1] + size[1], heightOf, 1048575))
    lastCol = Math.max(lastCol, from.c, to ? to.c - !to.dx : reach(from.c, from.dx + shift[0] + size[0], c => widths[c], 16383))
  }

  const rows = [], autoRows = []
  for (let r = 0; r <= lastRow; r++) {
    rows.push(heightOf(r))
    autoRows.push(number(rowInfo.get(r)?.ht) === undefined && rows[r] > 0)
  }
  return {
    root, cols: widths.slice(0, lastCol + 1), rows, autoRows, cells, merges, shapes, marks, sparklines, blockers: blockers.map(({ r, c }) => ({ r, c })), defaultCol: defaultWidth, plain: xfs[0].style,
    showGrid: isOn(view?.showGridLines ?? '1'), rtl: isOn(view?.rightToLeft)
  }
}

/** Puts a table style behind the formatting of the cells: what differs from the default style of the workbook stays. */
function styleTable(table, cells, rowInfo, plain) {
  const [a, b] = table.area ?? (table.ref ?? '').split(':').map(parseRef), rows = [], existing = new Map(cells.map(cell => [cell.r * 16384 + cell.c, cell]))
  if (!a || !b) return
  // ponytail: a table this long cannot be drawn anyway, and must not use up the memory
  const last = Math.min(b.r, a.r + 1e6 / (b.c - a.c + 1))
  for (let r = a.r; r <= last; r++) if (!isOn(rowInfo.get(r)?.hidden)) rows.push(r)
  const paint = table.layers ? paintPivot : paintTable
  paint(table, rows, a.c, b.c, (r, c, { font, fill, border }) => {
    const cell = existing.get(r * 16384 + c), own = cell?.style ?? { ...plain, fill: null, border: {} }
    const style = { ...own, font: { ...own.font }, fill: own.fill ?? fill ?? null, border: { ...own.border } }
    for (const key in font) if (own.font[key] === plain.font[key]) style.font[key] = font[key]
    for (const side of ['left', 'right', 'top', 'bottom']) style.border[side] = own.border[side] ?? border[side] ?? null
    if (cell) cell.style = style
    else if (style.fill || Object.values(style.border).some(Boolean)) cells.push({ r, c, type: 's', text: '', style })
  })
}

/** Stored value of a cell: number, string, boolean, CellError, or null when empty. */
function rawValue(c, strings, date1904) {
  const t = c.attrs.t ?? 'n'
  if (t === 'inlineStr') return richText(kid(c, 'is'))
  const v = kid(c, 'v')?.text
  if (v === undefined || (v === '' && t !== 'str')) return null
  if (t === 's') return strings[v] ?? ''
  if (t === 'str') return unescape(v)
  if (t === 'b') return isOn(v)
  if (t === 'e') return new CellError(v)
  const n = t === 'd' ? Date.parse(/T/.test(v) ? v.replace(/Z?$/, 'Z') : v) / 864e5 + 25569 - (date1904 ? 1462 : 0) : +v
  return Number.isFinite(n) ? n : v
}

function readValue(c, code, strings, date1904) {
  const v = rawValue(c, strings, date1904)
  if (v === null) return { type: 's', text: '' }
  if (typeof v === 'boolean') return { type: 'b', text: v ? 'TRUE' : 'FALSE' }
  if (v instanceof CellError) return { type: 'e', text: v.code }
  if (typeof v === 'string') return { type: 's', text: formatValue(v, code) }
  // `value` lets the renderer round General numbers to the column width, as Excel does.
  return /^general$/i.test(code) ? { type: 'n', text: general(v), value: v } : { type: 'n', text: formatValue(v, code, date1904), ...(fillsCell(v, code) && { filled: true }) }
}

/** The stored values and number formats of a sheet, for conditional formats and charts. */
function readValues(xml, { xfs }, strings, date1904) {
  const map = new Map(), codes = new Map(), hiddenRows = new Set()
  let row = -1, rows = 0, cols = 0
  const root = parseXml(xml, 'row', node => {
    row = Math.min(1048575, Math.max(0, number(node.attrs.r, row + 2) - 1)) | 0
    if (isOn(node.attrs.hidden)) hiddenRows.add(row)
    let col = -1
    for (const c of kids(node, 'c')) {
      col = parseRef(c.attrs.r)?.c ?? col + 1
      const v = rawValue(c, strings, date1904), key = row * 16384 + col
      if (v === null || col >= 16384) continue
      map.set(key, v)
      codes.set(key, xfs[c.attrs.s]?.code ?? 'General')
      rows = Math.max(rows, row + 1)
      cols = Math.max(cols, col + 1)
    }
  })
  const hiddenCols = new Uint8Array(16384)
  for (const { attrs } of kids(kid(root, 'cols'), 'col')) if (isOn(attrs.hidden)) hiddenCols.fill(1, Math.max(0, number(attrs.min, 1) - 1), Math.max(0, number(attrs.max, 0)))
  return { map, codes, rows, cols, isHidden: (r, c) => hiddenRows.has(r) || !!hiddenCols[c] }
}

/** Form controls and embedded objects of a sheet, by shape number. */
async function loadControls(read, related, sheetXml, theme, warn) {
  const all = new Map()
  let states
  for (const path of new Set(related.filter(r => r.type === 'vmlDrawing').map(r => r.path))) {
    try {
      const vml = await read(path)
      if (!vml || !/ObjectType\s*=\s*["'](?!Note)/.test(vml)) continue // most of these parts have only comments
      if (!states) {
        const parts = new Map()
        for (const r of related) if (r.type === 'ctrlProp') { const xml = await read(r.path); if (xml) parts.set(r.id, readState(parseXml(xml))) }
        states = new Map()
        for (const [tag] of sheetXml.matchAll(/<(?:\w+:)?control\s[^<>]*>/g)) {
          const { shapeId, id } = parseXml(tag.replace(/\/?>$/, '/>')).attrs
          if (parts.has(id)) states.set(shapeId, parts.get(id))
        }
      }
      // Its text is HTML, where Excel does not close <br>.
      const root = parseXml(vml.replace(/<br\s*\/?>/gi, '\v').replaceAll('&nbsp;', '\xa0')), targets = await relations(read, path)
      for (const [id, control] of readControls(root, states, theme)) {
        if (control.preview) control.preview = targets.find(r => r.id === control.preview)?.path
        all.set(id, control)
      }
    } catch { warn('form controls that cannot be read are not drawn') }
  }
  return all
}

// ---- Workbook ----

export async function readWorkbook(data) {
  const read = await openZip(data)
  const main = (await relations(read, '')).find(r => r.type === 'officeDocument')?.path ?? 'xl/workbook.xml'
  if (/\.bin$/i.test(main)) throw new Error('.xlsb workbooks are not supported; save as .xlsx')
  const xml = await read(main)
  if (xml === null) throw new Error('Not an .xlsx file (no workbook inside)')
  const workbook = parseXml(xml), rels = await relations(read, main)
  const date1904 = isOn(kid(workbook, 'workbookPr')?.attrs.date1904)
  const sheets = kids(kid(workbook, 'sheets'), 'sheet').flatMap(({ attrs }) => {
    const rel = rels.find(r => r.id === attrs.id)
    return rel?.type === 'worksheet' ? [{ name: attrs.name ?? '', path: rel.path }] : []
  })
  const names = sheets.map(s => s.name)
  const definedNames = kids(kid(workbook, 'definedNames'), 'definedName'), sheetIds = kids(kid(workbook, 'sheets'), 'sheet').map(s => s.attrs.name)
  const part = async type => {
    const path = rels.find(r => r.type === type)?.path
    return path ? read(path) : null
  }

  return {
    names,
    async sheet(which) {
      const target = typeof which === 'number' ? sheets[which] : sheets.find(s => s.name === which)
      if (!target) throw new Error(`Sheet ${JSON.stringify(which)} not found. Available: ${names.map(n => JSON.stringify(n)).join(', ') || '(none)'}`)
      const [sheetXml, stringsXml, stylesXml, themeXml] = await Promise.all([read(target.path), part('sharedStrings'), part('styles'), part('theme')])
      if (sheetXml === null) throw new Error(`Corrupt .xlsx file (${target.path} is missing)`)
      const theme = readTheme(themeXml && parseXml(themeXml)), styles = readStyles(stylesXml && parseXml(stylesXml), theme.colors)
      const strings = [], rich = new Map() // index of a string -> its runs, if it has several fonts
      if (stringsXml) parseXml(stringsXml, 'si', si => {
        const text = richText(si), runs = readRuns(si, text, styles, unescape)
        if (runs) rich.set(strings.length, runs)
        strings.push(text)
      })
      const warned = new Set(), warn = message => { if (!warned.has(message)) console.warn(`xlsx2png: ${message}`); warned.add(message) }

      const related = await relations(read, target.path), drawing = related.find(r => r.type === 'drawing')?.path, drawingXml = drawing && await read(drawing)
      if (drawingXml) theme.excel2007 = /<AppVersion>12\./.test(await read('docProps/app.xml') ?? '')
      const controls = theme.controls = await loadControls(read, related, sheetXml, theme, warn), drawn = drawingXml ? readDrawing(parseXml(drawingXml), theme) : []
      const shapes = [...drawn, ...[...controls.values()].filter(s => s.from)], every = [...allShapes(shapes), ...theme.pictures], charts = [], newer = [], loaded = new Map() // one picture is often used many times
      const picture = async path => {
        if (path && !loaded.has(path)) loaded.set(path, await read(path, true).catch(() => warn(`${path} is damaged and was left out`)))
        return loaded.get(path)
      }
      if (every.some(s => s.picture || s.chart)) {
        const targets = await relations(read, drawing), parsed = new Map()
        const part = async p => {
          if (p && !parsed.has(p)) parsed.set(p, await read(p).then(xml => xml && parseXml(xml)).catch(() => warn(`${p} is damaged and was left out`)))
          return parsed.get(p)
        }
        for (const s of every) {
          const path = targets.find(r => r.id === (s.picture ?? s.chart))?.path
          if (s.chart && /\/chartex$/.test(s.uri ?? '')) {
            const near = path ? await relations(read, path) : [], chart = await part(path)
            if (chart) newer.push([s, { chart, style: await part(near.find(r => r.type === 'chartStyle')?.path), colors: await part(near.find(r => r.type === 'chartColorStyle')?.path) }])
          } else if (s.chart && !/\/chart$/.test(s.uri ?? '')) warn('a chart of an unknown kind is not drawn')
          else if (s.chart) { const root = await part(path); if (root) charts.push([s, root, path]) }
          if (s.picture) s.picture = await picture(path)
        }
      }

      const texts = async type => (await Promise.all(related.filter(r => r.type === type).map(r => read(r.path).catch(() => null)))).filter(Boolean)
      const { marks, boxes } = readNotes({ comments: await texts('comments'), threads: await texts('threadedComment'), drawings: await texts('vmlDrawing') },
        { color: styles.color, plain: styles.xfs[0].style.font, unescape, parseRef, warn })
      for (const box of boxes) shapes.push(box)
      for (const s of every) if (s.preview) s.picture = await picture(s.preview)
      await loadDiagrams(every.filter(s => s.diagram), drawing, { read, relations, theme, warn })
      /** What `use` makes of the parts of a type. They only decorate the sheet, so a damaged one is left out. */
      const decorations = async (type, use) => (await Promise.all(related.filter(r => r.type === type).map(async r => {
        try {
          const xml = await read(r.path)
          return xml ? use(parseXml(xml)) ?? [] : []
        } catch {
          warn(`${r.path} is damaged and was left out`)
          return []
        }
      }))).flat()
      const tableRoots = await decorations('table', root => root), tables = tableRoots.flatMap(root => readTable(root, styles.tableStyle) ?? [])
      const pivots = await decorations('pivotTable', root => readPivot(root, styles.tableStyle))
      const inCells = /\svm\s*=/.test(sheetXml) ? await readCellPictures(rels, { read, relations }).catch(() => { warn('the pictures in cells are damaged and were left out'); return new Map() }) : new Map()
      const sheet = readSheet(sheetXml, styles, strings, rich, date1904, shapes, [...tables, ...pivots], marks, inCells), rules = readRules(sheet.root, styles.dxfs, styles.color, styles.readDxf)
      const background = related.find(r => r.type === 'image' && r.id === (kid(sheet.root, 'picture')?.attrs.id ?? ''))
      sheet.filters = [sheet.root, ...tableRoots].flatMap(root => readFilter(root, sheet.rows, sheet.cols))
      delete sheet.root
      // Lists take their items from cells: from the first column of the range, on this sheet if it names none.
      const lists = every.filter(s => s.range), local = `'${target.name.replaceAll("'", "''")}'!`
      for (const s of lists) s.range = (s.range.includes('!') ? '' : local) + s.range.replace(/^=|^\[0\]!/g, '').replace(/(\$?[A-Z]{1,3})(\$?\d{1,7}):\$?[A-Z]{1,3}(\$?\d{1,7})$/i, '$1$2:$1$3')
      const book = await makeBook(target, [...new Set(lists.map(s => s.range)), ...formulaTexts(rules), ...charts.flatMap(([, root]) => uncached(root)), ...newer.flatMap(([, parts]) => chartExFormulas(parts.chart)), ...sparklineTexts(sheet.sparklines)], rules.length > 0 || sheet.sparklines.length > 0, xml => readValues(xml, styles, strings, date1904))
      if (rules.length) applyRules(sheet, rules, book, target.name, warn)
      sheet.sparklines = fillSparklines(sheet.sparklines, book, target.name, warn)
      const embed = async (list, targets) => { for (const s of list) if (s.picture) s.picture = await picture(targets.find(r => r.id === s.picture)?.path) }, inCharts = new Set()
      for (const [s, root, chart] of charts) {
        let from = theme.pictures.length
        s.model = readChart(root, theme, ref => cellsOf(ref, book), warn)
        const fills = theme.pictures.slice(from), targets = fills.length || kid(root, 'userShapes') ? await relations(read, chart) : []
        await embed(fills, targets)
        from = theme.pictures.length
        const inside = await loadChartShapes(root, targets, inCharts, { read, theme }).catch(() => warn('damaged shapes in a chart are not drawn'))
        if (!inside) continue
        s.kids = inside.shapes
        await embed([...allShapes(s.kids), ...theme.pictures.slice(from)], await relations(read, inside.path))
      }
      for (const [s, parts] of newer) s.model = readChartEx(parts, theme, ref => cellsOf(ref, book), warn)
      sheet.pictures = theme.pictures.filter(f => typeof f.picture !== 'string')
      const sources = new Map() // the pictures in cells of this sheet by path
      for (const { picture: found } of sheet.cells) {
        if (!found || found.source) continue
        if (!sources.has(found.path)) sources.set(found.path, { picture: await picture(found.path) })
        found.source = sources.get(found.path)
      }
      sheet.pictures.push(...sources.values())
      if (background) sheet.pictures.push(sheet.background = { picture: await picture(background.path) })
      const slicers = every.filter(s => s.kind === 'slicer')
      if (slicers.length) {
        await loadSlicers(slicers, { sheetParts: related, bookParts: rels, read, warn, findTable: tableFinder(xml => readValues(xml, styles, strings, date1904)), styles, date1904, unescape })
        for (const { font } of slicers.flatMap(s => s.model ? [s.model, s.model.style.header, ...s.model.style.buttons] : [])) if (font?.name) theme.fonts.add(font.name)
      }
      let room = 1e6 // items in all lists together, against hostile files
      const listed = new Map() // items by range
      for (const s of lists) {
        if (!listed.has(s.range)) {
          const cells = room > 0 && cellsOf(book.names.get(s.range.split('!').at(-1).toLowerCase()) ?? s.range, book)
          room -= cells ? cells.values.length : 1
          listed.set(s.range, cells ? cells.values.map((v, i) => v === null ? '' : typeof v === 'boolean' ? String(v).toUpperCase() : formatValue(v, cells.codes[i], date1904)) : null)
        }
        s.items = listed.get(s.range) ?? s.items
      }
      sheet.fonts = new Set([...sheet.cells.map(c => c.style.font.name), ...runFonts(sheet.cells), ...boxes.flatMap(b => b.text.flatMap(p => p.runs.map(r => r.font.name))), ...theme.fonts])
      return sheet
    }
  }

  /** Gives a function that finds a table by id, on any sheet: { root, map, codes }, or null. */
  function tableFinder(readValues) {
    let tables
    const values = new Map()
    return async id => {
      if (!tables) {
        tables = new Map()
        for (const s of sheets) for (const { type, path } of await relations(read, s.path)) {
          const xml = type === 'table' && await read(path), root = xml && parseXml(xml)
          if (root) tables.set(root.attrs.id, { root, sheet: s.path })
        }
      }
      const table = tables.get(id)
      if (!table) return null
      if (!values.has(table.sheet)) values.set(table.sheet, readValues(await read(table.sheet) ?? '<worksheet/>'))
      return { root: table.root, ...values.get(table.sheet) }
    }
  }

  /** What formulas can see: values of the sheets they name, and defined names. */
  async function makeBook(target, texts, own, readValues) {
    const names = new Map(), loaded = new Map(), exhausted = new Error('too much work')
    for (const local of [false, true]) {
      for (const { attrs, text } of definedNames) {
        if (local ? sheetIds[attrs.localSheetId] === target.name : attrs.localSheetId === undefined) names.set((attrs.name ?? '').toLowerCase(), text)
      }
    }
    const all = new Set(texts)
    for (const text of all) for (const [name, formula] of names) if (text.toLowerCase().includes(name)) all.add(formula) // also visits what it adds
    for (const s of sheets) {
      const quoted = s.name.replaceAll("'", "''").toLowerCase()
      if ((own && s === target) || [...all].some(t => t.toLowerCase().includes(`${quoted}!`) || t.toLowerCase().includes(`${quoted}'!`))) {
        const sheetXml = await read(s.path)
        if (sheetXml !== null) loaded.set(s.name.toLowerCase(), readValues(sheetXml))
      }
    }
    let budget = 5e7 // cells looked at; far more than real workbooks need, but it ends hostile ones
    return { names, date1904, cache: new Map(), exhausted, values: name => loaded.get(name.toLowerCase()), spend(n) { if ((budget -= n) < 0) throw exhausted } }
  }
}

/** { values, codes, cols } of the cells a chart reference such as Sheet1!$B$2:$B$9 names, or null; cols is the width of a single block. */
function cellsOf(ref, book) {
  const values = [], codes = []
  let cols = 1
  for (const part of ref.replace(/^\(|\)$/g, '').match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? []) {
    const [, sheet = '', cells] = /^(?:(.*)!)?(.*)$/s.exec(part), area = parseRange(cells)
    if (!area) { const formula = book.names.get(cells.toLowerCase()); if (formula && formula !== ref && parseRange(formula.split('!').at(-1))) return cellsOf(formula, book); continue }
    const data = book.values(sheet.replace(/^'|'$/g, '').replaceAll("''", "'"))
    if (!data) continue
    cols = values.length ? 1 : Math.min(area.c2, Math.max(data.cols - 1, area.c)) - area.c + 1
    for (let r = area.r; r <= Math.min(area.r2, Math.max(data.rows - 1, area.r)); r++) {
      for (let c = area.c; c <= Math.min(area.c2, Math.max(data.cols - 1, area.c)); c++) {
        if (values.length >= 1e5) return { values, codes, cols }
        const v = data.map.get(r * 16384 + c) ?? null
        values.push(v instanceof CellError ? null : v)
        codes.push(data.codes.get(r * 16384 + c) ?? 'General')
      }
    }
  }
  return values.length ? { values, codes, cols } : null
}
