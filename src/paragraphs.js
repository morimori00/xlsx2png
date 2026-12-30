import { formatValue } from './format.js'
import { kid, number } from './xml.js'

const clamp = (n, low, high) => Math.min(high, Math.max(low, n))

// Symbol fonts have no Unicode letters, and are missing on many systems: their usual bullets as other characters.
const SYMBOLS = {
  wingdings: { l: '●', n: '■', u: '◆', v: '❖', q: '❑', o: '□', p: '❐', w: '⬥', s: '⬧', t: '⧫', '§': '▪', '¡': '○', '¨': '◻', 'Ø': '➢', 'ü': '✓', 'û': '✗', 'à': '→', 'è': '➔', 'ð': '⇨', 'Ü': '➲', 'þ': '☑', 'J': '☺', '«': '★', '¶': '✰' },
  symbol: { '·': '•', '¨': '♦', '®': '→', 'Þ': '⇒' }
}

const roman = n => [['m', 1000], ['cm', 900], ['d', 500], ['cd', 400], ['c', 100], ['xc', 90], ['l', 50], ['xl', 40], ['x', 10], ['ix', 9], ['v', 5], ['iv', 4], ['i', 1]].reduce((s, [r, v]) => { while (n >= v) { s += r; n -= v } return s }, '')
const letters = n => String.fromCharCode(97 + (n - 1) % 26).repeat(Math.min(30, Math.ceil(n / 26)))
const circled = (n, first) => n <= 20 ? String.fromCodePoint(first + n - 1) : String(n)
const kanji = n => formatValue(n, '[DBNum1][$-411]General')
const SIGNS = {
  arabic: String, alphaLc: letters, alphaUc: n => letters(n).toUpperCase(), romanLc: roman, romanUc: n => roman(n).toUpperCase(),
  circleNumDb: n => circled(n, 0x2460), circleNumWdWhite: n => circled(n, 0x2460), circleNumWdBlack: n => n <= 10 ? String.fromCodePoint(0x2775 + n) : circled(n, 0x24eb - 10),
  arabicDb: n => formatValue(n, '[DBNum3]0'), ea1JpnChsDb: kanji, ea1JpnKor: kanji, ea1Chs: kanji, ea1Cht: kanji
}
const ENDS = { Period: ['', '.'], ParenR: ['', ')'], ParenBoth: ['(', ')'], Minus: ['- ', ' -'], Plain: ['', ''] }

/** The sign of number n in a list of the given type, such as "arabicPeriod". */
export function listNumber(type, n) {
  const [, name, end] = /^(.*?)(Period|ParenR|ParenBoth|Minus|Plain)$/.exec(type) ?? [, 'arabic', 'Period'], [before, after] = ENDS[end]
  return before + (SIGNS[name] ?? String)(n) + (after === '.' && /Db$/.test(name) ? '．' : after)
}

/** What <a:lnSpc>, <a:spcBef> or <a:spcAft> say: { times } of the height of a line or { px }. */
function readSpace(node) {
  const times = kid(node, 'spcPct')?.attrs.val, points = kid(node, 'spcPts')?.attrs.val
  if (times !== undefined) return { times: clamp(/%$/.test(times) ? number(times.slice(0, -1), 100) / 100 : number(times, 100000) / 100000, 0, 132) }
  return points === undefined ? null : { px: clamp(number(points, 0) / 100 * 96 / 72, 0, 2112) }
}

/**
 * Reads the paragraphs of one text body, one after the other. Each call gives how a paragraph is laid out: { left, right, indent (of
 * its first line) in px, space (between lines), before, after, bullet: font => { text, font } }. What it leaves out comes from its level.
 */
export function paragraphReader(body, theme, readFill) {
  const levels = kid(body, 'lstStyle'), fit = kid(kid(body, 'bodyPr'), 'normAutofit')?.attrs ?? {}, counts = []
  const share = (value, rest) => value === undefined ? rest : clamp(/%$/.test(value) ? number(value.slice(0, -1), 0) / 100 : number(value, 0) / 100000, 0, 1)
  const less = share(fit.lnSpcReduction, 0), scale = Math.max(0.01, share(fit.fontScale, 1))
  const read = (props, hasText) => {
    const at = clamp(Math.trunc(number(props?.attrs.lvl, 0)), 0, 8), level = kid(levels, `lvl${at + 1}pPr`), attr = name => props?.attrs[name] ?? level?.attrs[name]
    const find = name => kid(props, name) ?? kid(level, name), length = name => clamp(number(attr(name), 0) / 9525, -5000, 5000)
    // Of a group of elements that exclude each other, the paragraph has its own or takes that of its level.
    const choice = names => [props, level].flatMap(node => node?.kids.filter(k => names.includes(k.name)) ?? [])[0]
    let space = readSpace(find('lnSpc'))
    if (less && !space?.px) space = { times: Math.max(0.1, (space?.times ?? 1) - less) }
    const kind = choice(['buNone', 'buAutoNum', 'buChar', 'buBlip'])
    let sign = null
    if (hasText) {
      if (kind?.name === 'buAutoNum') {
        const type = kind.attrs.type ?? 'arabicPeriod', start = clamp(Math.trunc(number(kind.attrs.startAt, 1)), 1, 32767), old = counts[at]
        counts.length = at + 1
        counts[at] = { type, start, n: old?.type === type && old.start === start ? old.n + 1 : start }
        sign = listNumber(type, counts[at].n)
      } else {
        counts.length = Math.min(counts.length, at)
        if (kind && kind.name !== 'buNone') sign = [...kind.attrs.char || '•'].slice(0, 2).join('').replace(/[\uf020-\uf0ff]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xf000)) // as symbol fonts are often written
      }
    }
    const face = choice(['buFont', 'buFontTx']), color = choice(['buClr', 'buClrTx']), size = choice(['buSzPct', 'buSzPts', 'buSzTx'])
    const bullet = sign && (font => {
      const typeface = face?.name === 'buFont' && face.attrs.typeface, symbols = typeface && SYMBOLS[typeface.toLowerCase()]
      // As in Excel, numbers keep the font of the text, and characters of another font are never bold.
      const own = !typeface || kind.name === 'buAutoNum' ? {} : { bold: false, italic: false, ...!symbols && { latin: theme.font(typeface, 'lt'), ea: theme.font(typeface, 'lt') } }
      const points = size?.name === 'buSzPts' ? number(size.attrs.val, 1000) / 100 : font.size * (size?.name === 'buSzPct' ? readSpace({ kids: [{ ...size, name: 'spcPct' }] }).times : 1)
      return { text: symbols ? symbols[sign] ?? '•' : sign, font: { ...font, ...own, underline: false, strike: false, size: clamp(points, 1, 409), color: color?.name === 'buClr' ? readFill(color, font.color) : font.color } }
    })
    return { level, attr, look: { left: length('marL'), right: length('marR'), indent: length('indent'), space, before: readSpace(find('spcBef')), after: readSpace(find('spcAft')), bullet } }
  }
  return { read, scale }
}
