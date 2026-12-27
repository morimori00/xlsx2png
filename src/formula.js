import { formatValue, general } from './format.js'

// A small evaluator for the formulas of conditional formats. Not a recalculation engine: cells give their stored values.

/** An Excel error value such as #N/A. Thrown while evaluating, stored as is in cells and arrays. */
export class CellError {
  constructor(code) { this.code = code }
}
const fail = code => { throw new CellError(code) }

const REF = String.raw`\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d{1,7}:\$?\d{1,7}`
const TOKEN = new RegExp(String.raw`\s*(?:("(?:[^"]|"")*")|((?:'(?:[^']|'')+'|[^\s'"!(){},;:+\-*\/^&=<>%#]+)!)?(${REF})(?![\p{L}\p{N}_.(])|(#(?:N\/A|[A-Z0-9\/]+[!?]))|(\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?)|([\p{L}_][\p{L}\p{N}_.]*)(\s*\()?|(<=|>=|<>|[-+*\/^&=<>%(),;{}]))`, 'iuy')

/** 0-based { r, c, r2, c2 } plus which parts are absolute, for "A1", "$A:$B", "1:3"... */
export function parseRange(text) {
  const [a, b = a] = text.split(':').map(s => /^(\$?)([A-Z]*)(\$?)(\d*)$/i.exec(s))
  if (!a || !b) return null
  const col = s => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  const fixed = m => ({ c: m[2] ? !!m[1] : true, r: m[2] ? !!m[3] : !!(m[1] || m[3]) })
  return {
    r: a[4] ? a[4] - 1 : 0, c: a[2] ? col(a[2]) : 0, r2: b[4] ? b[4] - 1 : 1048575, c2: b[2] ? col(b[2]) : 16383,
    absolute: [{ ...fixed(a), r: a[4] ? fixed(a).r : true }, { ...fixed(b), r: b[4] ? fixed(b).r : true }]
  }
}

// ---- Values: number, string, boolean, null (empty), CellError, Ref, or an array of rows ----

class Ref {
  constructor(sheet, r, c, r2, c2) { Object.assign(this, { sheet, r: Math.min(r, r2), c: Math.min(c, c2), r2: Math.max(r, r2), c2: Math.max(c, c2) }) }
}

/** Rows of values of a range, cut to the used part of its sheet. */
function matrix(v, env) {
  if (!(v instanceof Ref)) return Array.isArray(v) ? v : [[v]]
  const { book } = env, data = book.values(v.sheet) ?? fail('#REF!'), key = [v.sheet, v.r, v.c, v.r2, v.c2].join()
  let rows = book.cache.get(key)
  if (rows) return rows
  rows = []
  const r2 = Math.max(v.r, Math.min(v.r2, data.rows - 1)), c2 = Math.max(v.c, Math.min(v.c2, data.cols - 1))
  book.spend((r2 - v.r + 1) * (c2 - v.c + 1))
  for (let r = v.r; r <= r2; r++) {
    const row = []
    for (let c = v.c; c <= c2; c++) row.push(data.map.get(r * 16384 + c) ?? null)
    rows.push(row)
  }
  if (rows.length * rows[0].length > 1) book.cache.set(key, rows)
  return rows
}
const good = v => v instanceof CellError ? fail(v.code) : v
const scalar = (v, env) => good(v instanceof Ref || Array.isArray(v) ? matrix(v, env)[0][0] : v)
const flat = (v, env) => matrix(v, env).flat()

/** Applies f to scalars; with array arguments, element by element. */
function spread(f, args, env) {
  const many = args.map(v => v instanceof Ref || Array.isArray(v) ? matrix(v, env) : null)
  const big = many.filter(m => m && (m.length > 1 || m[0].length > 1))
  if (!big.length) return f(...args.map((v, i) => good(many[i] ? many[i][0][0] : v)))
  const rows = Math.max(...big.map(m => m.length)), cols = Math.max(...big.map(m => m[0].length))
  env.book.spend(rows * cols)
  return Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => {
    try {
      return f(...args.map((v, i) => good(many[i] ? many[i][many[i].length > 1 ? r : 0]?.[many[i][0].length > 1 ? c : 0] ?? null : v)))
    } catch (e) {
      if (e instanceof CellError) return e
      throw e
    }
  }))
}

function parseNumber(s) {
  const t = s.normalize('NFKC').trim(), date = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(t)
  if (date) return Date.UTC(date[1], date[2] - 1, date[3]) / 864e5 + 25569
  const n = t.endsWith('%') ? t.slice(0, -1) / 100 : +t.replace(/^[¥$]/, '').replace(/,(?=\d{3})/g, '')
  return t && Number.isFinite(n) ? n : null
}
const num = v => typeof v === 'number' ? v : typeof v === 'boolean' ? +v : v === null || v === undefined ? 0 : parseNumber(v) ?? fail('#VALUE!')
const str = v => typeof v === 'number' ? general(v) : typeof v === 'boolean' ? String(v).toUpperCase() : v ?? ''
const bool = v => typeof v === 'string' ? /^true$/i.test(v) || (/^false$/i.test(v) ? false : fail('#VALUE!')) : !!v

const rank = v => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2
/** Order of two values as in Excel: numbers < text < logical, text without case, empty like 0, "" or FALSE. */
export function compare(a, b) {
  a ??= typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
  b ??= typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
  if (rank(a) !== rank(b)) return rank(a) - rank(b)
  if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase() }
  return a < b ? -1 : a > b ? 1 : 0
}
const TESTS = { '=': n => n === 0, '<>': n => n !== 0, '<': n => n < 0, '>': n => n > 0, '<=': n => n <= 0, '>=': n => n >= 0 }

const wildcard = (s, whole = true) => new RegExp((whole ? '^' : '') +
  s.replace(/~([*?~])|([*?])|[\\^$.|+()[\]{}]/g, (m, lit, w) => lit ? '\\' + lit : w === '*' ? '[^]*' : w ? '[^]' : '\\' + m) + (whole ? '$' : ''), 'i')

/** Predicate for a COUNTIF-style criterion. */
function criterion(c) {
  if (c === null) c = 0
  if (typeof c !== 'string') return v => v !== null && !(v instanceof CellError) && rank(v) === rank(c) && compare(v, c) === 0
  const [, op = '=', text] = /^(<=|>=|<>|=|<|>)?([^]*)$/.exec(c), n = parseNumber(text), test = TESTS[op]
  if (n !== null) return v => { const x = typeof v === 'string' ? parseNumber(v) : v; return typeof x === 'number' ? test(compare(x, n)) : op === '<>' }
  if (op === '=' || op === '<>') {
    const re = wildcard(text), hit = v => text === '' ? v === null || (v === '' && c === '') : typeof v === 'string' && re.test(v)
    return v => hit(v) === (op === '=')
  }
  return v => typeof v === 'string' && test(compare(v, text))
}

// ---- Dates (serial numbers of the 1900 system) ----

const toDate = n => { n = Math.floor(num(n)); return n < 0 ? fail('#NUM!') : new Date((n - 25569 + (n < 60)) * 864e5) }
const toSerial = (y, m, d) => { const n = Date.UTC(y < 1900 ? y + 1900 : y, m, d) / 864e5 + 25569; return n < 61 ? n - 1 : n }
const today = () => { const d = new Date(); return toSerial(d.getFullYear(), d.getMonth(), d.getDate()) }
const addMonths = (n, k) => {
  const d = toDate(n), y = d.getUTCFullYear(), m = d.getUTCMonth() + Math.trunc(num(k))
  return toSerial(y, m, Math.min(d.getUTCDate(), new Date(Date.UTC(y, m + 1, 0)).getUTCDate()))
}
/** 0 = Sunday */
const dayOf = n => (Math.floor(n) + 6) % 7
const isoWeek = n => { const thursday = Math.floor(n) - (dayOf(n) + 6) % 7 + 3; return Math.floor((thursday - toSerial(toDate(thursday).getUTCFullYear(), 0, 1)) / 7) + 1 }

const roundWith = f => (x, d = 0) => { const k = 10 ** Math.trunc(num(d)); x = num(x); return Math.sign(x) * f(+(Math.abs(x) * k).toPrecision(15)) / k }
const each = f => (args, env) => spread(f, args, env)

/** Numbers of the arguments: all numeric cells of ranges, and single values converted. */
const numbers = (args, env) => args.flatMap(v => v instanceof Ref || Array.isArray(v)
  ? flat(v, env).map(good).filter(x => typeof x === 'number') : [num(v)])
const truths = (args, env) => args.flatMap(v => v instanceof Ref || Array.isArray(v)
  ? flat(v, env).map(good).filter(x => typeof x === 'number' || typeof x === 'boolean').map(Boolean) : [bool(v)])

/** Positions that meet every (range, criterion) pair. */
function matches(pairs, env) {
  const key = pairs.map(v => v instanceof Ref ? [v.sheet, v.r, v.c, v.r2, v.c2].join() : typeof v + JSON.stringify(scalar(v, env))).join('|')
  let hits = env.book.cache.get(key)
  if (hits) return hits
  const tests = []
  for (let i = 0; i < pairs.length; i += 2) tests.push([flat(pairs[i], env), criterion(scalar(pairs[i + 1], env))])
  env.book.spend(tests[0][0].length * tests.length)
  hits = tests[0][0].flatMap((_, i) => tests.every(([values, test]) => test(values[i] ?? null)) ? [i] : [])
  env.book.cache.set(key, hits)
  return hits
}
const pick = (range, hits, env) => { const values = flat(range, env); return hits.map(i => values[i]).filter(x => typeof x === 'number') }
const sum = a => a.reduce((x, y) => x + y, 0)
const mean = a => a.length ? sum(a) / a.length : fail('#DIV/0!')

/** Position in a list: type 0 exact (with wildcards), 1 last value <= x, -1 last value >= x. */
function position(x, list, type) {
  if (type === 0) {
    const re = typeof x === 'string' && /[*?~]/.test(x) ? wildcard(x) : null
    const i = list.findIndex(v => v !== null && !(v instanceof CellError) && (re ? typeof v === 'string' && re.test(v) : rank(v) === rank(x ?? 0) && compare(v, x) === 0))
    return i < 0 ? fail('#N/A') : i
  }
  let found = -1
  for (const [i, v] of list.entries()) {
    if (v === null || v instanceof CellError || rank(v) !== rank(x ?? 0)) continue
    if (compare(v, x) * type > 0) break
    found = i
  }
  return found < 0 ? fail('#N/A') : found
}

/** The value at `p` (0..1) of a sorted list, as PERCENTILE.INC. */
export function percentile(sorted, p) {
  if (!sorted.length || !(p >= 0 && p <= 1)) fail('#NUM!')
  const i = p * (sorted.length - 1), low = Math.floor(i)
  return sorted[low] + (sorted[Math.min(low + 1, sorted.length - 1)] - sorted[low]) * (i - low)
}

const ascending = (args, env) => numbers(args, env).sort((a, b) => a - b)
const nth = (list, k) => list[k - 1] ?? fail('#NUM!')
const workdays = (from, to, holidays) => {
  const off = new Set(holidays), step = to < from ? -1 : 1
  if (Math.abs(to - from) > 1e5) fail('#NUM!')
  let n = 0
  for (let d = from; step > 0 ? d <= to : d >= to; d += step) if (dayOf(d) % 6 && !off.has(d)) n += step
  return n
}
const kind = test => each(v => test(v))

const FUNCTIONS = {
  AND: (a, e) => truths(a, e).every(Boolean), OR: (a, e) => truths(a, e).some(Boolean), XOR: (a, e) => truths(a, e).filter(Boolean).length % 2 === 1,
  NOT: each(v => !bool(v)), TRUE: () => true, FALSE: () => false, NA: () => fail('#N/A'), N: each(v => typeof v === 'string' ? 0 : num(v)), T: each(v => typeof v === 'string' ? v : ''),
  ISBLANK: kind(v => v === null), ISNUMBER: kind(v => typeof v === 'number'), ISTEXT: kind(v => typeof v === 'string'),
  ISNONTEXT: kind(v => typeof v !== 'string'), ISLOGICAL: kind(v => typeof v === 'boolean'),
  ISODD: each(v => Math.abs(Math.trunc(num(v))) % 2 === 1), ISEVEN: each(v => Math.trunc(num(v)) % 2 === 0),

  SUM: (a, e) => sum(numbers(a, e)), AVERAGE: (a, e) => mean(numbers(a, e)), COUNT: (a, e) => a.flatMap(v => flat(v, e)).filter(x => typeof x === 'number').length,
  COUNTA: (a, e) => a.flatMap(v => flat(v, e)).filter(x => x !== null).length,
  COUNTBLANK: (a, e) => a[0] instanceof Ref ? (a[0].r2 - a[0].r + 1) * (a[0].c2 - a[0].c + 1) - flat(a[0], e).filter(x => x !== null && x !== '').length : fail('#VALUE!'),
  MAX: (a, e) => ascending(a, e).at(-1) ?? 0, MIN: (a, e) => ascending(a, e)[0] ?? 0,
  MEDIAN: (a, e) => percentile(ascending(a, e), 0.5), LARGE: ([v, k], e) => nth(ascending([v], e).reverse(), num(scalar(k, e))),
  SMALL: ([v, k], e) => nth(ascending([v], e), num(scalar(k, e))), PERCENTILE: ([v, p], e) => percentile(ascending([v], e), num(scalar(p, e))),
  QUARTILE: ([v, q], e) => percentile(ascending([v], e), num(scalar(q, e)) / 4),
  RANK: ([x, v, up = 0], e) => { const n = num(scalar(x, e)), list = numbers([v], e); return list.includes(n) ? 1 + list.filter(y => num(scalar(up, e)) ? y < n : y > n).length : fail('#N/A') },
  STDEV: (a, e) => { const v = numbers(a, e), m = mean(v); return v.length > 1 ? Math.sqrt(sum(v.map(x => (x - m) ** 2)) / (v.length - 1)) : fail('#DIV/0!') },
  STDEVP: (a, e) => { const v = numbers(a, e), m = mean(v); return Math.sqrt(mean(v.map(x => (x - m) ** 2))) },
  SUBTOTAL: ([n, ...a], e) => FUNCTIONS[{ 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 9: 'SUM' }[num(scalar(n, e)) % 100]]?.(a, e) ?? fail('#VALUE!'),
  SUMPRODUCT: (a, e) => { const lists = a.map(v => flat(v, e).map(good)); return sum(lists[0].map((_, i) => lists.reduce((p, l) => p * (typeof l[i] === 'number' ? l[i] : 0), 1))) },
  COUNTIF: (a, e) => matches(a, e).length, COUNTIFS: (a, e) => matches(a, e).length,
  SUMIF: ([v, c, s = v], e) => sum(pick(s, matches([v, c], e), e)), SUMIFS: ([s, ...a], e) => sum(pick(s, matches(a, e), e)),
  AVERAGEIF: ([v, c, s = v], e) => mean(pick(s, matches([v, c], e), e)), AVERAGEIFS: ([s, ...a], e) => mean(pick(s, matches(a, e), e)),

  ABS: each(x => Math.abs(num(x))), INT: each(x => Math.floor(num(x))), SIGN: each(x => Math.sign(num(x))), SQRT: each(x => num(x) < 0 ? fail('#NUM!') : Math.sqrt(num(x))),
  MOD: each((a, b) => num(b) ? num(a) - num(b) * Math.floor(num(a) / num(b)) : fail('#DIV/0!')), POWER: each((a, b) => num(a) ** num(b)), PI: () => Math.PI,
  ROUND: each(roundWith(Math.round)), ROUNDUP: each(roundWith(Math.ceil)), ROUNDDOWN: each(roundWith(Math.floor)), TRUNC: each(roundWith(Math.floor)),
  QUOTIENT: each((a, b) => num(b) ? Math.trunc(num(a) / num(b)) : fail('#DIV/0!')),
  FLOOR: each((x, s = 1) => num(s) ? Math.floor(num(x) / num(s)) * num(s) : fail('#DIV/0!')), CEILING: each((x, s = 1) => num(s) ? Math.ceil(num(x) / num(s)) * num(s) : 0),

  LEN: each(s => str(s).length), LEFT: each((s, n = 1) => str(s).slice(0, Math.max(0, num(n)))), MID: each((s, i, n) => str(s).substr(num(i) - 1, num(n))),
  RIGHT: each((s, n = 1) => num(n) > 0 ? str(s).slice(-num(n)) : ''), TRIM: each(s => str(s).trim().replace(/ +/g, ' ')), CLEAN: each(s => str(s).replace(/[\0-\x1f]/g, '')),
  UPPER: each(s => str(s).toUpperCase()), LOWER: each(s => str(s).toLowerCase()), EXACT: each((a, b) => str(a) === str(b)), VALUE: each(num), CHAR: each(n => String.fromCharCode(num(n))),
  ASC: each(s => str(s).replace(/[！-～]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xfee0)).replace(/　/g, ' ')),
  REPT: each((s, n) => str(s).length * num(n) > 32767 ? fail('#VALUE!') : str(s).repeat(num(n))), TEXT: (a, e) => spread((v, f) => formatValue(v ?? 0, str(f), e.book.date1904), a, e),
  FIND: each((a, b, i = 1) => { const p = str(b).indexOf(str(a), num(i) - 1); return p < 0 ? fail('#VALUE!') : p + 1 }),
  SEARCH: each((a, b, i = 1) => { const from = num(i) - 1, p = str(b).slice(from).search(wildcard(str(a), false)); return p < 0 ? fail('#VALUE!') : p + from + 1 }),
  SUBSTITUTE: each((s, a, b) => str(a) ? str(s).replaceAll(str(a), () => str(b)) : str(s)),
  CONCATENATE: (a, e) => a.map(v => str(scalar(v, e))).join(''), CONCAT: (a, e) => a.flatMap(v => flat(v, e)).map(v => str(good(v))).join(''),

  TODAY: (a, e) => today() - e.shift, NOW: (a, e) => { const d = new Date(); return today() - e.shift + (d - new Date(d.getFullYear(), d.getMonth(), d.getDate())) / 864e5 },
  DATE: (a, e) => spread((y, m, d) => toSerial(num(y), num(m) - 1, num(d)) - e.shift, a, e), DATEVALUE: (a, e) => spread(s => num(s) - e.shift, a, e),
  TIME: each((h, m, s) => (num(h) * 3600 + num(m) * 60 + num(s)) / 86400 % 1),
  YEAR: (a, e) => spread(n => toDate(num(n) + e.shift).getUTCFullYear(), a, e), MONTH: (a, e) => spread(n => toDate(num(n) + e.shift).getUTCMonth() + 1, a, e),
  DAY: (a, e) => spread(n => toDate(num(n) + e.shift).getUTCDate(), a, e), HOUR: each(n => Math.floor(num(n) * 24 + 1e-9) % 24),
  MINUTE: each(n => Math.floor(num(n) * 1440 + 1e-7) % 60), SECOND: each(n => Math.round(num(n) * 86400) % 60),
  WEEKDAY: (a, e) => spread((n, type = 1) => {
    const d = dayOf(num(n) + e.shift), t = num(type), first = { 1: 0, 2: 1, 3: 1 }[t] ?? (t >= 11 && t <= 17 ? (t - 10) % 7 : fail('#NUM!'))
    return (d - first + 7) % 7 + (t === 3 ? 0 : 1)
  }, a, e),
  ISOWEEKNUM: (a, e) => spread(n => isoWeek(num(n) + e.shift), a, e),
  WEEKNUM: (a, e) => spread((n, type = 1) => {
    n = Math.floor(num(n)) + e.shift
    if (num(type) === 21) return isoWeek(n)
    const jan1 = toSerial(toDate(n).getUTCFullYear(), 0, 1)
    return Math.floor((n - jan1 + (dayOf(jan1) - (num(type) === 2 ? 1 : 0) + 7) % 7) / 7) + 1
  }, a, e),
  EDATE: (a, e) => spread((n, k) => addMonths(num(n) + e.shift, k) - e.shift, a, e),
  EOMONTH: (a, e) => spread((n, k) => { const d = toDate(num(n) + e.shift); return toSerial(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(num(k)) + 1, 0) - e.shift }, a, e),
  DAYS: each((a, b) => Math.floor(num(a)) - Math.floor(num(b))),
  DATEDIF: (args, e) => spread((a, b, unit) => {
    const x = toDate(num(a) + e.shift), y = toDate(num(b) + e.shift), u = str(unit).toLowerCase()
    if (y < x) fail('#NUM!')
    if (u === 'd') return (y - x) / 864e5
    const months = (y.getUTCFullYear() - x.getUTCFullYear()) * 12 + y.getUTCMonth() - x.getUTCMonth() - (y.getUTCDate() < x.getUTCDate())
    return u === 'm' ? months : u === 'y' ? Math.floor(months / 12) : u === 'ym' ? months % 12 : fail('#NUM!')
  }, args, e),
  NETWORKDAYS: ([a, b, h], e) => workdays(Math.floor(num(scalar(a, e))) + e.shift, Math.floor(num(scalar(b, e))) + e.shift, h === undefined ? [] : numbers([h], e).map(n => n + e.shift)),
  WORKDAY: ([a, b, h], e) => {
    const off = new Set(h === undefined ? [] : numbers([h], e)), k = Math.trunc(num(scalar(b, e)))
    let d = Math.floor(num(scalar(a, e)))
    if (Math.abs(k) > 1e5) fail('#NUM!')
    for (let left = Math.abs(k); left > 0;) { d += Math.sign(k); if (dayOf(d + e.shift) % 6 && !off.has(d)) left-- }
    return d
  },

  ROWS: ([v], e) => v instanceof Ref ? v.r2 - v.r + 1 : matrix(v, e).length, COLUMNS: ([v], e) => v instanceof Ref ? v.c2 - v.c + 1 : matrix(v, e)[0].length,
  ROW: ([v], e) => v === undefined ? e.r + 1 : v instanceof Ref ? v.r + 1 : fail('#VALUE!'), COLUMN: ([v], e) => v === undefined ? e.c + 1 : v instanceof Ref ? v.c + 1 : fail('#VALUE!'),
  MATCH: ([x, v, type = 1], e) => position(scalar(x, e), flat(v, e), Math.sign(num(scalar(type, e)))) + 1,
  INDEX: ([v, r = 0, c], e) => {
    const m = matrix(v, e)
    let i = num(scalar(r, e)), j = c === undefined ? 0 : num(scalar(c, e))
    if (c === undefined && m.length === 1) [i, j] = [1, i]
    const row = m[Math.max(1, i) - 1]
    return row ? row[Math.max(1, j) - 1] ?? null : null
  },
  VLOOKUP: ([x, v, k, near = true], e) => { const m = matrix(v, e), i = position(scalar(x, e), m.map(row => row[0]), bool(scalar(near, e)) ? 1 : 0); return m[i][num(scalar(k, e)) - 1] ?? null },
  HLOOKUP: ([x, v, k, near = true], e) => { const m = matrix(v, e), i = position(scalar(x, e), m[0], bool(scalar(near, e)) ? 1 : 0); return m[num(scalar(k, e)) - 1]?.[i] ?? null },
  XLOOKUP: ([x, v, w, other], e) => { try { return flat(w, e)[position(scalar(x, e), flat(v, e), 0)] ?? null } catch (err) { if (err instanceof CellError && other !== undefined) return other; throw err } },
  OFFSET: ([v, dr, dc, h, w], e) => {
    if (!(v instanceof Ref)) fail('#VALUE!')
    const r = v.r + num(scalar(dr, e)), c = v.c + num(scalar(dc, e)), size = (x, old) => x === undefined ? old : num(scalar(x, e))
    const rows = size(h, v.r2 - v.r + 1), cols = size(w, v.c2 - v.c + 1)
    return r < 0 || c < 0 || rows < 1 || cols < 1 ? fail('#REF!') : new Ref(v.sheet, r, c, r + rows - 1, c + cols - 1)
  },
  INDIRECT: ([v], e) => { let f; try { f = compile(str(scalar(v, e)), { r: e.r, c: e.c }) } catch { fail('#REF!') } const ref = f(e); return ref instanceof Ref ? ref : fail('#REF!') }
}
for (const [alias, name] of [['STDEV.S', 'STDEV'], ['STDEV.P', 'STDEVP'], ['PERCENTILE.INC', 'PERCENTILE'], ['QUARTILE.INC', 'QUARTILE'], ['RANK.EQ', 'RANK'], ['JIS', 'T'], ['CEILING.MATH', 'CEILING'], ['FLOOR.MATH', 'FLOOR']]) FUNCTIONS[alias] = FUNCTIONS[name]

const caught = (f, env) => { try { return scalar(f(env), env) } catch (e) { if (e instanceof CellError) return e; throw e } }
// These choose which arguments to evaluate, or look at errors, so they get their arguments unevaluated.
const LAZY = {
  IF: ([test, yes, no], e) => bool(scalar(test(e), e)) ? yes ? yes(e) : true : no ? no(e) : false,
  IFS: (a, e) => { for (let i = 0; i + 1 < a.length; i += 2) if (bool(scalar(a[i](e), e))) return a[i + 1](e); return fail('#N/A') },
  SWITCH: ([x, ...a], e) => {
    const v = scalar(x(e), e)
    for (let i = 0; i + 1 < a.length; i += 2) if (compare(v, scalar(a[i](e), e)) === 0) return a[i + 1](e)
    return a.length % 2 ? a.at(-1)(e) : fail('#N/A')
  },
  CHOOSE: ([k, ...a], e) => a[num(scalar(k(e), e)) - 1]?.(e) ?? fail('#VALUE!'),
  IFERROR: ([a, b], e) => { const v = caught(a, e); return v instanceof CellError ? b(e) : v },
  IFNA: ([a, b], e) => { const v = caught(a, e); return v instanceof CellError ? v.code === '#N/A' ? b(e) : fail(v.code) : v },
  ISERROR: ([a], e) => caught(a, e) instanceof CellError,
  ISNA: ([a], e) => { const v = caught(a, e); return v instanceof CellError && v.code === '#N/A' },
  ISERR: ([a], e) => { const v = caught(a, e); return v instanceof CellError && v.code !== '#N/A' }
}

const OPERATORS = {
  '+': (a, b) => num(a) + num(b), '-': (a, b) => num(a) - num(b), '*': (a, b) => num(a) * num(b), '/': (a, b) => num(b) ? num(a) / num(b) : fail('#DIV/0!'),
  '^': (a, b) => num(a) ** num(b), '&': (a, b) => str(a) + str(b)
}
for (const [op, test] of Object.entries(TESTS)) OPERATORS[op] = (a, b) => test(compare(a, b))
const LEVELS = [['=', '<>', '<', '>', '<=', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']]

/**
 * Compiles a formula whose relative references are written for the cell `base`. Returns env => value.
 * Throws an Error for anything not supported.
 */
export function compile(text, base) {
  const tokens = []
  for (TOKEN.lastIndex = 0; TOKEN.lastIndex < text.trimEnd().length;) {
    const t = TOKEN.exec(text)
    if (!t) throw new Error(`Cannot read the formula ${text}`)
    tokens.push({ text: t[1], sheet: t[2]?.slice(0, -1).replace(/^'|'$/g, '').replaceAll("''", "'"), ref: t[3], error: t[4], number: t[5], name: t[6], call: !!t[7], op: t[8] })
  }
  let i = 0, depth = 0
  const is = op => tokens[i]?.op === op
  const expect = op => { if (!is(op)) throw new Error(`Cannot read the formula ${text}`); i++ }

  const binary = level => {
    if (level === LEVELS.length) return unary()
    let left = binary(level + 1)
    while (LEVELS[level].includes(tokens[i]?.op)) {
      const f = OPERATORS[tokens[i++].op], a = left, b = binary(level + 1)
      left = env => spread(f, [a(env), b(env)], env)
    }
    return left
  }
  const unary = () => {
    if (is('+')) { i++; return unary() }
    if (is('-')) { i++; const a = unary(); return env => spread(x => -num(x), [a(env)], env) }
    let v = primary()
    while (is('%')) { i++; const a = v; v = env => spread(x => num(x) / 100, [a(env)], env) }
    return v
  }
  const primary = () => {
    const t = tokens[i++]
    if (!t || ++depth > 2000) throw new Error(`Cannot read the formula ${text}`)
    if (t.text !== undefined) { const s = t.text.slice(1, -1).replaceAll('""', '"'); return () => s }
    if (t.number !== undefined) return () => +t.number
    if (t.error) return () => fail(t.error.toUpperCase())
    if (t.ref) return reference(t)
    if (t.op === '(') { const v = binary(0); expect(')'); return v }
    if (t.op === '{') {
      const rows = [[]]
      while (!is('}')) {
        if (is(',')) i++
        else if (is(';')) { i++; rows.push([]) } else rows.at(-1).push(unary()())
      }
      i++
      return () => rows
    }
    if (!t.name) throw new Error(`Cannot read the formula ${text}`)
    const name = t.name.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, '')
    if (!t.call) return name === 'TRUE' ? () => true : name === 'FALSE' ? () => false : env => named(t.name, env)
    const args = []
    while (!is(')')) {
      args.push(is(',') ? () => null : binary(0))
      if (is(',')) { i++; if (is(')')) args.push(() => null) } else if (!is(')')) expect(')')
    }
    i++
    if (LAZY[name]) return env => LAZY[name](args, env)
    const f = Object.hasOwn(FUNCTIONS, name) && FUNCTIONS[name]
    if (!f) throw new Error(`The function ${name} is not supported`)
    return env => f(args.map(a => a(env)), env)
  }
  const reference = ({ ref, sheet }) => {
    const p = parseRange(ref), [a, b] = p.absolute
    const move = (n, by, fixed, size) => fixed ? n : (n + by + size) % size
    return env => {
      const dr = env.r - base.r, dc = env.c - base.c
      return new Ref(sheet ?? env.sheet, move(p.r, dr, a.r, 1048576), move(p.c, dc, a.c, 16384), move(p.r2, dr, b.r, 1048576), move(p.c2, dc, b.c, 16384))
    }
  }
  const result = binary(0)
  if (i < tokens.length) throw new Error(`Cannot read the formula ${text}`)
  return result
}

function named(name, env) {
  const formula = env.book.names.get(name.toLowerCase()), level = (env.level ?? 0) + 1
  if (formula === undefined || level > 20) fail('#NAME?')
  return compile(formula, { r: 0, c: 0 })({ ...env, level })
}

/** Value of a compiled formula for the cell (r, c), or a CellError. */
export function evaluate(f, book, sheet, r, c) {
  const env = { book, sheet, r, c, shift: book.date1904 ? 1462 : 0 }
  return caught(() => f(env), env)
}
