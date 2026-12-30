const JA_ERA = '[$-411]ge.m.d', JA_LONG = '[$-411]ggge"年"m"月"d"日"', JA_YM = 'yyyy"年"m"月"', JA_MD = 'm"月"d"日"'

// Ids 14 and 22 follow the system locale in Excel; year-first is used here because it is unambiguous.
export const builtinFormats = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
  5: '"$"#,##0;-"$"#,##0', 6: '"$"#,##0;[Red]-"$"#,##0', 7: '"$"#,##0.00;-"$"#,##0.00', 8: '"$"#,##0.00;[Red]-"$"#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'yyyy/m/d', 15: 'd-mmm-yy', 16: 'd-mmm',
  17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy/m/d h:mm',
  27: JA_ERA, 28: JA_LONG, 29: JA_LONG, 30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"', 32: 'h"時"mm"分"', 33: 'h"時"mm"分"ss"秒"',
  34: JA_YM, 35: JA_MD, 36: JA_ERA, 37: '#,##0;-#,##0', 38: '#,##0;[Red]-#,##0', 39: '#,##0.00;-#,##0.00',
  40: '#,##0.00;[Red]-#,##0.00', 41: '_ * #,##0_ ;_ * -#,##0_ ;_ * "-"_ ;_ @_ ',
  42: '_ "$"* #,##0_ ;_ "$"* -#,##0_ ;_ "$"* "-"_ ;_ @_ ', 43: '_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * "-"??_ ;_ @_ ',
  44: '_ "$"* #,##0.00_ ;_ "$"* -#,##0.00_ ;_ "$"* "-"??_ ;_ @_ ', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0',
  48: '##0.0E+0', 49: '@',
  50: JA_ERA, 51: JA_LONG, 52: JA_YM, 53: JA_MD, 54: JA_LONG, 55: JA_YM, 56: JA_MD, 57: JA_ERA, 58: JA_LONG
}

const trimZeros = s => s.includes('.') ? s.replace(/\.?0+$/, '') : s
const exponential = (x, digits) => {
  const [m, e] = x.toExponential(digits).split('e')
  return `${trimZeros(m)}E${e[0]}${e.slice(1).padStart(2, '0')}`
}

/** The "General" format: at most 11 significant characters, as Excel shows it in a wide enough cell. */
export function general(v) {
  if (!Number.isFinite(v)) return String(v)
  if (v < 0) return '-' + general(-v)
  if (v === 0) return '0'
  const mag = +v.toExponential().split('e')[1]
  if (mag >= -4 && mag <= -1) return trimZeros(v.toPrecision(10 + mag))
  if (mag === 10) return trimZeros(v.toPrecision(11))
  if (Math.abs(mag) > 9) return exponential(v, 5)
  const plain = trimZeros(v.toFixed(12))
  return plain.length <= 11 ? plain : mag >= 0 ? trimZeros(v.toPrecision(10)) : exponential(v, 5)
}

/** Decimal digits of x >= 0 rounded half-up to d places from Excel's 15 significant digits: [integer, fraction]. */
function fixed(x, d) {
  const [m, e] = x.toExponential(14).split('e')
  const digits = m.replace('.', ''), shift = +e - 14 + d
  let n
  if (shift >= 0) n = digits + '0'.repeat(shift)
  else {
    const keep = 15 + shift
    n = keep < 0 ? '0' : String(BigInt(digits.slice(0, keep) || 0) + (digits[keep] >= '5' ? 1n : 0n))
  }
  n = n.replace(/^0+/, '').padStart(d + 1, '0')
  return [n.slice(0, n.length - d), n.slice(n.length - d)]
}

const TOKEN = /"([^"]*)"?|\\([\s\S])|_[\s\S]|\*[\s\S]|\[([^\]]*)\]|(General)|(AM\/PM|A\/P)|(E[+-])|([\s\S])/giu

/** [{ k: kind, v: text }]; kinds: lit, tag, gen, ampm, exp, chr */
function tokenize(section) {
  const out = []
  for (const t of section.matchAll(TOKEN)) {
    if (t[1] !== undefined) out.push({ k: 'lit', v: t[1] })
    else if (t[2]) out.push({ k: 'lit', v: t[2] })
    else if (t[3] !== undefined) {
      if (t[3][0] === '$') out.push({ k: 'lit', v: t[3].slice(1).split('-')[0] })
      else if (/^(h+|m+|s+)$/i.test(t[3])) out.push({ k: 'tag', v: t[3].toLowerCase() })
    } else if (t[4]) out.push({ k: 'gen' })
    else if (t[5]) out.push({ k: 'ampm', v: t[5] })
    else if (t[6]) out.push({ k: 'exp', v: t[6] })
    else if (t[7]) out.push({ k: 'chr', v: t[7] })
    else if (t[0][0] === '_') out.push({ k: 'lit', v: ' ' })
  }
  return out
}

/** Excel allows 255 characters; the time for a much longer code would grow with its square. */
function splitSections(code) {
  const out = ['']
  for (const [t] of code.slice(0, 1000).matchAll(/"[^"]*"?|\\[\s\S]|_[\s\S]|\*[\s\S]|\[[^\]]*\]|[\s\S]/gu)) {
    if (t === ';') out.push('')
    else out[out.length - 1] += t
  }
  return out
}

/** Whether a format code has a section of its own for zeros. */
export const formatsZero = code => splitSections(code).length > 2

const CONDITION = /\[(<=|>=|<>|<|>|=)\s*(-?[\d.]+)\]/
const holds = (v, [, op, n]) =>
  ({ '<': v < +n, '>': v > +n, '=': v === +n, '<=': v <= +n, '>=': v >= +n, '<>': v !== +n })[op]

/** Picks the section for a number: [section, value to print]. */
function pick(v, sections) {
  const s = sections.slice(0, 3), conds = s.map(x => CONDITION.exec(x))
  if (conds.some(Boolean)) {
    const i = s.findIndex((_, i) => conds[i] ? holds(v, conds[i]) : i === s.length - 1 || (i === 1 && v < 0))
    return i < 0 ? ['General', v] : [s[i], i === 1 && !conds[1] ? Math.abs(v) : v]
  }
  if (v < 0 && s.length > 1) return [s[1], -v]
  return [v === 0 && s.length > 2 ? s[2] : s[0], v]
}

const COLORS = ['black', 'white', 'red', 'green', 'blue', 'yellow', 'magenta', 'cyan']
/** Number 1-56 of the colour that a format code such as "0;[Red]-0" gives to a number, or 0. */
export function formatColor(value, code) {
  const [, name, n] = /\[(?:(black|white|red|green|blue|yellow|magenta|cyan)|color\s*(\d+))\]/i.exec(pick(value, splitSections(code))[0]) ?? []
  return name ? COLORS.indexOf(name.toLowerCase()) + 1 : n <= 56 ? +n : 0
}

/** Whether the format code of a number repeats a character to fill the cell, as "$* 0" does. */
export const fillsCell = (value, code) => /\*[\s\S]/.test(pick(value, splitSections(code))[0].replace(/"[^"]*"?|[\\_][\s\S]|\[[^\]]*\]/g, ''))

/** Formats a cell value with an Excel number format code. Never throws; unsupported codes fall back to General. */
export function formatValue(value, code, date1904 = false) {
  const sections = splitSections(code || 'General')
  if (typeof value === 'string') {
    const literal = sections.length === 1 && tokenize(sections[0]).every(t => t.k === 'lit') ? sections[0] : undefined
    const text = sections[3] ?? sections.find(s => tokenize(s).some(t => t.v === '@' && t.k === 'chr')) ?? literal
    return text === undefined ? value : tokenize(text).map(t => t.k === 'chr' && t.v === '@' ? value : t.v ?? '').join('')
  }
  try {
    const [section, v] = pick(value, sections)
    const tokens = tokenize(section)
    if (tokens.some(t => t.k === 'tag' || t.k === 'ampm' || (t.k === 'chr' && /[ymdhsge]/i.test(t.v))) || /aaa/i.test(section)) {
      return formatDate(v, tokens, date1904, /\[\$[^\]]*-(?:[\da-f]*0)?411\]/i.test(section), numerals(section))
    }
    return formatNumber(v, section, tokens)
  } catch {
    return general(value)
  }
}

// The number signs of [DBNum1] to [DBNum3], as Excel for Mac shows them: digits, units within 10000, and units of 10000 each.
// `one` puts a 1 before every unit, `gap` a zero where digits in between are left out.
const JA = [['〇一二三四五六七八九', '十百千', '万億'], ['〇壱弐参四伍六七八九', '拾百阡', '萬億', { one: true }], ['０１２３４５６７８９', '十百千', '万億']]
const OTHERS = {
  804: [['○一二三四五六七八九', '十百千', '万亿', { one: true, gap: true }], ['零壹贰叁肆伍陆柒捌玖', '拾佰仟', '万亿', { one: true, gap: true }], ['０１２３４５６７８９', '十百千', '万亿', { one: true, gap: true }]],
  404: [['○一二三四五六七八九', '十百千', '萬億', { one: true, gap: true }], ['零壹貳參肆伍陸柒捌玖', '拾佰仟', '萬億', { one: true, gap: true }], ['０１２３４５６７８９', '十百千', '萬億', { one: true, gap: true }]],
  412: [['０一二三四五六七八九', '十百千', '万億', { one: true }], ['零壹貳參四伍六七八九', '拾百阡', '萬億', { one: true }], JA[2]]
}

/** How the numbers of a section are written, or null: { digits: one sign per digit, words: with units, plain: General, short: numbers in dates }. */
function numerals(section) {
  const kind = /\[DBNum([123])\]/i.exec(section)?.[1]
  if (!kind) return null
  const [signs, small, large, { one, gap } = {}] = (OTHERS[/\[\$[^\]]*-(?:[\da-f]*0)?([48]04|412)\]/i.exec(section)?.[1]] ?? JA)[kind - 1]
  const digits = text => text.replace(/\d/g, d => signs[d])
  /** Up to 999999999999. */
  const words = text => {
    const [int, rest] = text.split(/(?=\.)/)
    let out = ''
    for (let i = 0; i < int.length; i++) {
      const place = int.length - 1 - i, d = int[i]
      if (d !== '0') {
        if (gap && int[i - 1] === '0' && place % 4 < 3) out += signs[0]
        out += (d === '1' && place % 4 && !one ? '' : signs[d]) + (place % 4 ? small[place % 4 - 1] : '')
      }
      if (place && place % 4 === 0 && +int.slice(Math.max(0, i - 3), i + 1)) out += large[place / 4 - 1]
    }
    return (out || signs[0]) + digits(rest ?? '')
  }
  /** The General format; Excel has no signs for more than twelve digits. */
  const plain = x => x >= 1e12 ? hide(general(x)) : words(trimZeros(x < 1 ? x.toFixed(14) : x.toPrecision(15)))
  return { digits, words, plain, short: kind === '3' ? digits : text => words(text).replace(/^一(?=十)/, '') }
}

const HIDE = 0xe000 // digits in quotes are kept out of the way as other characters
const hide = text => text.replace(/\d/g, d => String.fromCharCode(HIDE + +d)), show = text => text.replace(/[\ue000-\ue009]/g, c => c.charCodeAt(0) - HIDE)

const isDigit = t => t.k === 'chr' && /[0#?]/.test(t.v)
const isChar = (t, c) => t.k === 'chr' && t.v === c

function formatNumber(v, section, tokens) {
  const signs = numerals(section)
  if (!signs) return plainNumber(v, section, tokens)
  return show(signs.digits(plainNumber(v, section, tokens.map(t => t.k === 'lit' ? { ...t, v: hide(t.v) } : t), signs.plain)))
}

function plainNumber(v, section, tokens, standard = general) {
  const sign = v < 0 ? '-' : ''
  let x = Math.abs(v)
  if (tokens.some(t => t.k === 'gen' || isChar(t, '@'))) {
    return sign + tokens.map(t => t.k === 'gen' ? standard(x) : isChar(t, '@') ? (standard === general ? general(x) : hide(general(x))) : t.v).join('')
  }
  if (!tokens.some(isDigit)) return sign && tokens.length ? sign + tokens.map(t => t.v).join('') : tokens.map(t => t.v).join('')

  const frac = /(?:([#0?]+)(\s+))?([#0?]+)\/([#0?]+|\d+)/.exec(section)
  if (frac) {
    const literal = s => tokenize(s).map(t => t.v).join('')
    return sign + literal(section.slice(0, frac.index)) + fraction(x, frac) + literal(section.slice(frac.index + frac[0].length))
  }

  const expAt = tokens.findIndex(t => t.k === 'exp')
  const mantissaEnd = expAt < 0 ? tokens.length : expAt
  let dot = tokens.findIndex((t, i) => i < mantissaEnd && isChar(t, '.'))
  if (dot < 0) dot = mantissaEnd
  const at = (from, to) => tokens.map((t, i) => i).filter(i => i >= from && i < to && isDigit(tokens[i]))
  const ints = at(0, dot), decs = at(dot, mantissaEnd)
  const lastDigit = [...ints, ...decs].at(-1)
  let grouped = false
  tokens.forEach((t, i) => {
    if (isChar(t, '%')) x *= 100
    if (!isChar(t, ',')) return
    if (ints.length && i > ints[0] && i < ints.at(-1)) grouped = true
    else if ((ints.length && i > ints.at(-1) && i < dot) || i > lastDigit) x /= 1000
  })

  let exponent = 0
  let parts = fixed(x, decs.length)
  if (expAt >= 0 && x > 0) {
    const step = Math.max(ints.length, 1), [m, e] = x.toExponential(14).split('e')
    exponent = Math.floor(+e / step) * step
    parts = fixed(+`${m}e${+e - exponent}`, decs.length)
    if (parts[0].length > step) parts = fixed(+`${m}e${+e - (exponent += step)}`, decs.length)
  }

  const out = tokens.map(t => isChar(t, ',') ? '' : t.v)
  // Integer digits go in from the right; the leftmost placeholder takes whatever is left.
  let rest = parts[0] === '0' ? '' : parts[0], placed = 0
  const put = d => (grouped && placed && placed++ % 3 === 0 ? d + ',' : (placed ||= 1, d))
  for (let i = ints.length - 1; i >= 0; i--) {
    let s = ''
    do {
      const d = rest.at(-1) ?? { 0: '0', '?': ' ', '#': '' }[tokens[ints[i]].v]
      rest = rest.slice(0, -1)
      if (d) s = (d === ' ' ? d : put(d)) + s
    } while (i === 0 && rest)
    out[ints[i]] = s
  }
  if (!ints.length && rest) out[dot] = rest + (out[dot] ?? '')
  let significant = false
  for (let i = decs.length - 1; i >= 0; i--) {
    const d = parts[1][i], hold = tokens[decs[i]].v
    significant ||= d !== '0' || hold === '0'
    out[decs[i]] = significant ? d : hold === '?' ? ' ' : ''
  }
  if (expAt >= 0) {
    const slots = at(expAt, tokens.length)
    out[expAt] = tokens[expAt].v[0] + (exponent < 0 ? '-' : tokens[expAt].v[1] === '+' ? '+' : '')
    slots.forEach((i, n) => { out[i] = n ? '' : String(Math.abs(exponent)).padStart(slots.length, '0') })
  }
  return (/[1-9]/.test(parts.join('')) ? sign : '') + out.join('') // as in Excel, -0.3 is 0 and not -0 without decimals
}

function fraction(x, [, int, gap = '', num, den]) {
  let whole = int ? Math.floor(x) : 0
  const target = x - whole
  let best = [0, 1]
  if (/^\d*[1-9]\d*$/.test(den)) best = [Math.round(target * den), +den]
  else {
    let error = Infinity
    for (let d = 1; d < 10 ** Math.min(den.length, 4); d++) {
      const n = Math.round(target * d), e = Math.abs(target - n / d)
      if (e < error - 1e-12) [best, error] = [[n, d], e]
    }
  }
  if (int && best[0] === best[1]) { whole++; best = [0, best[1]] }
  if (int && !best[0] && !num.includes('0')) return whole + ' '.repeat(gap.length + num.length + 1 + den.length)
  const shown = whole || (int?.includes('0') ? '0' : '')
  const head = int && (shown || num[0] === '?') ? shown + gap : ''
  return head + String(best[0]).padStart(num.length) + '/' + String(best[1]).padEnd(den.length)
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
const ERAS = [[20190501, '令和', 'R'], [19890108, '平成', 'H'], [19261225, '昭和', 'S'], [19120730, '大正', 'T'], [18680101, '明治', 'M']]

function formatDate(serial, tokens, date1904, japanese, signs) {
  if (serial < 0 && tokens.some(t => t.k === 'tag')) return '-' + formatDate(-serial, tokens, false, japanese, signs)
  if (date1904) serial += 1462
  if (serial < 0 || serial >= 2958466) return '########'

  // Join runs of one letter ("yyyy"), then decide which m means minutes.
  const parts = []
  for (const t of tokens) {
    const v = t.v?.toLowerCase(), last = parts.at(-1)
    if (t.k === 'chr' && /[ymdhsgea]/.test(v)) {
      if (last?.k === 'date' && last.v[0] === v) last.v += v
      else parts.push({ k: 'date', v })
    } else if (isChar(t, '0') && (last?.k === 'sub' || (last && isChar(last, '.') && /^s/.test(parts.at(-2)?.v)))) {
      if (last.k === 'sub') last.v += '0'
      else parts[parts.length - 1] = { k: 'sub', v: '0' }
    } else parts.push({ ...t })
  }
  const fields = parts.filter(p => p.k === 'date' || p.k === 'tag')
  fields.forEach((p, i) => {
    if (p.k === 'date' && /^mm?$/.test(p.v) && (/^[hs]/.test(fields[i - 1]?.v) || /^s/.test(fields[i + 1]?.v))) p.k = 'min'
  })

  const places = Math.max(0, ...parts.filter(p => p.k === 'sub').map(p => p.v.length)), unit = 10 ** Math.min(places, 6)
  const ticks = Math.round(serial * 86400 * unit), seconds = Math.floor(ticks / unit)
  const day = Math.floor(seconds / 86400), hour = Math.floor(seconds / 3600) % 24
  const minute = Math.floor(seconds / 60) % 60, second = seconds % 60
  // Excel's calendar has a 1900-02-29 (serial 60) and a 1900-01-00 (serial 0).
  let y = 1900, m = 1, d = 0
  if (day === 60) [m, d] = [2, 29]
  else if (day > 0) {
    const date = new Date(Date.UTC(1899, 11, 30 + day + (day < 60 ? 1 : 0)))
    ;[y, m, d] = [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate()]
  }
  const weekday = (day + 6) % 7
  const era = ERAS.find(([from]) => y * 10000 + m * 100 + d >= from) ?? ERAS.at(-1)
  const eraYear = String(y - Math.floor(era[0] / 10000) + 1)
  const useEra = japanese || parts.some(p => p.k === 'date' && p.v[0] === 'g')
  const twelve = parts.some(p => p.k === 'ampm')
  const pad = (n, len) => String(n).padStart(Math.min(len, 2), '0')

  const field = ({ k, v }) => {
    if (k === 'ampm') return v.length === 3 ? v[hour < 12 ? 0 : 2] : hour < 12 ? 'AM' : 'PM'
    if (k === 'sub') return '.' + String(ticks % unit).padStart(Math.min(places, 6), '0').slice(0, v.length)
    if (k === 'min') return pad(minute, v.length)
    if (k === 'tag') return String(Math.floor(seconds / { h: 3600, m: 60, s: 1 }[v[0]])).padStart(v.length, '0')
    if (k !== 'date') return v ?? ''
    const n = v.length
    switch (v[0]) {
      case 'y': return n < 3 ? pad(y % 100, 2) : String(y)
      case 'm': return n < 3 ? pad(m, n) : n === 3 ? MONTHS[m - 1].slice(0, 3) : n === 5 ? MONTHS[m - 1][0] : MONTHS[m - 1]
      case 'd': return n < 3 ? pad(d, n) : n === 3 ? DAYS[weekday].slice(0, 3) : DAYS[weekday]
      case 'h': return pad(twelve ? hour % 12 || 12 : hour, n)
      case 's': return pad(second, n)
      case 'g': return n === 1 ? era[2] : n === 2 ? era[1][0] : era[1]
      case 'e': return useEra ? eraYear.padStart(Math.min(n, 2), '0') : String(y)
      case 'a': return n < 3 ? v : '日月火水木金土'[weekday] + (n > 3 ? '曜日' : '')
    }
  }
  // Months, days, hours and years of an era are written with units, unless they have a leading zero.
  return parts.map(part => {
    const text = field(part)
    if (!signs || !['date', 'min', 'tag', 'sub'].includes(part.k)) return text
    if (!/^([1-9]\d*|0)$/.test(text) || text.length > 12) return signs.digits(text)
    return part.k === 'tag' ? signs.words(text) : text.length < 3 ? signs.short(text) : signs.digits(text)
  }).join('')
}
