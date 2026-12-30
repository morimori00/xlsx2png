import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { listNumber } from '../src/paragraphs.js'
import { parseXml } from '../src/xml.js'

const PT = 96 / 72
const p = (text, props = '', kids = '', run = '', size = 2000) => `<p><pPr ${props}>${kids}</pPr><r><rPr sz="${size}" ${run}><latin typeface="Arial"/></rPr><t>${text}</t></r></p>`
/** What a shape of 300 x 300 px draws as text: [{ text, x, y (base line), font, color, spacing }], with x and y in points from its corner. */
const draw = (paragraphs, { body = '', fit = '', styles = '' } = {}) => {
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><sp><spPr><prstGeom prst="rect"/></spPr>
    <txBody><bodyPr ${body}>${fit}</bodyPr><lstStyle>${styles}</lstStyle>${paragraphs}</txBody></sp></twoCellAnchor></wsDr>`), readTheme(null))
  const ctx = createCanvas(300, 300).getContext('2d'), drawn = []
  const fillText = ctx.fillText.bind(ctx)
  ctx.fillText = (text, x, y) => { drawn.push({ text, x: x / PT, y: y / PT, font: ctx.font, color: ctx.fillStyle, spacing: ctx.letterSpacing }); fillText(text, x, y) }
  drawShape(ctx, shape, 0, 0, 300, 300)
  return drawn
}
const near = (a, b, tolerance = 0.1) => assert.ok(Math.abs(a - b) <= tolerance, `${a} is not near ${b}`)
const HANG = 'marL="342900" indent="-342900"', DOT = '<buChar char="•"/>'

test('a bullet hangs before its paragraph, and lines go on at the margin', () => {
  const [dot, first, second, plain] = draw(p('Several words that wrap onto the next line', HANG, DOT) + p('plain'))
  assert.equal(dot.text, '•')
  near(dot.x, 7.2); near(first.x, 34.2); near(second.x, 34.2)
  assert.equal(dot.y, first.y)
  assert.equal(draw(p('Several words that wrap onto the next line', HANG, DOT) + p('plain')).at(-1).x, 7.2)
  assert.ok(plain)
  // Without a margin, the text comes right after it.
  const [mark, text] = draw(p('Text', '', DOT))
  near(mark.x, 7.2); assert.ok(text.x > 10 && text.x < 20)
  near(draw(p('Text', 'indent="342900"'))[0].x, 34.2)
})

test('numbers go on after deeper levels and empty paragraphs, and start again after other ones', () => {
  const number = (type, more = '') => `<buAutoNum type="${type}" ${more}/>`, item = (type, props = HANG, more) => p('x', props, number(type, more))
  const signs = paragraphs => draw(paragraphs).map(d => d.text).filter(t => t !== 'x')
  const one = item('arabicPeriod'), sub = item('alphaLcParenR', 'lvl="1" marL="685800" indent="-342900"')
  assert.deepEqual(signs(one + one + sub + sub + one + sub + p('x') + one), ['1.', '2.', 'a)', 'b)', '3.', 'a)', '1.'])
  assert.deepEqual(signs(one + `<p><pPr ${HANG}>${number('arabicPeriod')}</pPr></p>` + one), ['1.', '2.'])
  assert.deepEqual(signs(item('romanUcPeriod', HANG, 'startAt="4"').repeat(2)), ['IV.', 'V.'])
  assert.deepEqual(['circleNumDbPlain', 'arabicParenBoth', 'alphaUcPeriod', 'arabicDbPlain', 'unknown'].map(t => listNumber(t, 12)), ['⑫', '(12)', 'L.', '１２', '12.'])
  assert.equal(listNumber('ea1JpnChsDbPeriod', 12), '十二．')
  assert.equal(listNumber('alphaLcPeriod', 28), 'bb.')
  assert.ok(listNumber('alphaLcPeriod', 32767).length < 40)
})

test('bullets have their own colour, size and font, and symbols of Wingdings a character that every font has', () => {
  const [red] = draw(p('x', HANG, `<buClr><srgbClr val="FF0000"/></buClr><buSzPct val="150000"/>${DOT}`))
  assert.equal(red.color.toLowerCase(), '#ff0000'); assert.match(red.font, /40px/)
  const [check] = draw(p('x', HANG, '<buFont typeface="Wingdings"/><buChar char="ü"/>', 'b="1"'))
  assert.equal(check.text, '✓'); assert.doesNotMatch(check.font, /bold/)
  const [number] = draw(p('x', HANG, '<buFont typeface="+mj-lt"/><buAutoNum type="arabicPeriod"/>', 'b="1"'))
  assert.match(number.font, /bold.*Arial/)
})

test('lines with a height of their own have their base line at three quarters of it', () => {
  const lines = kids => draw(p('H', '', kids).repeat(2)).map(d => d.y)
  // Excel for Mac 16.94: 21.5 and 45.5 pt, 33.5 and 73.5 pt.
  for (const height of [24, 40]) { const [a, b] = lines(`<lnSpc><spcPts val="${height * 100}"/></lnSpc>`); near(a, 3.6 + height * 0.75); near(b - a, height) }
  const [a, b] = lines(''), one = b - a
  for (const times of [0.8, 1.5]) { const [a, b] = lines(`<lnSpc><spcPct val="${times * 100000}"/></lnSpc>`); near(b - a, one * times); near(a, 3.6 + one * times * 0.75) }
  const low = kids => draw(p('H', '', kids).repeat(2), { body: 'anchor="b"' }).at(-1).y
  near(low('<lnSpc><spcPct val="150000"/></lnSpc>'), low(''), 1)
})

test('spaces before and after a paragraph, not above the first and below the last one', () => {
  const y = (...kids) => draw(kids.map(k => p('H', '', k)).join('')).map(d => d.y), [a, b] = y('', ''), one = b - a
  const before = y('<spcBef><spcPts val="1200"/></spcBef>', '<spcBef><spcPts val="1200"/></spcBef>')
  near(before[0], a); near(before[1] - before[0], one + 12)
  const after = y('<spcAft><spcPct val="50000"/></spcAft>', '')
  near(after[1] - after[0], one * 1.5)
})

test('letters stand apart, and the canvas is left as it was', () => {
  const [wide, plain] = draw(p('HHHH', '', '', 'spc="300"') + p('HHHH'))
  assert.equal(wide.spacing, '4px'); assert.equal(plain.spacing, '0px')
  const x = spc => draw(p('HHHH', 'algn="r"', '', `spc="${spc}"`))[0].x
  near(x(0) - x(300), 12, 0.5)
})

test('text that has shrunk to fit is drawn in whole points, with less space between its lines', () => {
  const texts = fit => draw(p('H').repeat(2), { fit })
  const [a, b] = texts('<normAutofit fontScale="62500" lnSpcReduction="20000"/>'), [c, d] = draw(p('H', '', '', '', 1300).repeat(2))
  assert.equal(a.font, c.font) // 12.5 pt
  near(b.y - a.y, (d.y - c.y) * 0.8)
  assert.match(texts('<normAutofit/>')[0].font, /26\.6/)
})

test('levels of the shape give what a paragraph leaves out', () => {
  const styles = `<lvl1pPr ${HANG} algn="r"><lnSpc><spcPts val="4000"/></lnSpc>${DOT}<defRPr b="1"/></lvl1pPr>`
  const [dot, text, plain] = draw(p('x') + p('x', 'algn="l"', '<buNone/>'), { styles })
  assert.equal(dot.text, '•'); assert.ok(text.x > 200); assert.match(text.font, /bold/); near(text.y, 33.6)
  assert.equal(plain.text, 'x'); near(plain.x, 7.2)
})

test('odd values do no harm', () => {
  for (const props of ['marL="99999999" indent="-99999999"', 'marL="x" lvl="99"', 'marR="99999999"']) {
    assert.ok(draw(p('some words', props, '<lnSpc><spcPct val="x"/></lnSpc><spcBef><spcPts val="-5"/></spcBef><buSzPts val="0"/><buChar/>')).length)
  }
})

test('the sample is drawn', async () => {
  assert.ok((await sheetToPng(await readFile(new URL('samples/paragraphs.xlsx', import.meta.url)))).length > 10000)
})
