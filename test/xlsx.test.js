import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { imageSize } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const file = await readFile(new URL('fixture.xlsx', import.meta.url))
const at = (sheet, r, c) => sheet.cells.find(x => x.r === r && x.c === c)

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/relationships/${type}" Target="${target}"/>`
const book = (sheetXml, extra = {}, wb = '') => zip({
  'folder/': '', '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', '/xl/wb.xml')}</Relationships>`,
  'xl/wb.xml': `<?xml version="1.0"?><x:workbook xmlns:x="m">${wb}<x:sheets><x:sheet name="Chart" r:id="r9"/><x:sheet name="A &amp; B" r:id="r1"/></x:sheets></x:workbook>`,
  'xl/_rels/wb.xml.rels': `<Relationships>${rel('r9', 'chartsheet', 'c.xml')}${rel('r1', 'worksheet', '../data/any.xml')}${rel('r2', 'sharedStrings', '/xl/ss.xml')}${rel('r3', 'styles', 'st.xml')}</Relationships>`,
  'data/any.xml': sheetXml, ...extra
}, true)
const first = async (...a) => (await readWorkbook(book(...a))).sheet(0)

test('fixture', async () => {
  const wb = await readWorkbook(file)
  assert.deepEqual(wb.names, ['見積書', 'Second', 'Empty'])
  const s = await wb.sheet('見積書')
  assert.deepEqual(s.merges, [{ r: 0, c: 0, r2: 0, c2: 5 }])
  assert.deepEqual([s.rows.length, s.cols.length, s.rows[0], s.autoRows[0], s.autoRows[3]], [16, 6, 48, false, true])
  assert.deepEqual(s.cols, [42, 196, 70, 84, 98, 140])
  const text = (r, c) => at(s, r, c)?.text
  assert.equal(text(0, 0), '御見積書 & Quote')
  assert.deepEqual([text(3, 3), text(5, 3), text(4, 4), text(6, 4)], ['¥158,000', '-¥240,000', '¥444,012', '2,100,012'])
  assert.deepEqual([text(8, 2), text(9, 2), text(13, 1), text(13, 2)], ['2026/12/27', '12.3%', 'TRUE', '#N/A'])
  assert.deepEqual([at(s, 13, 1).type, at(s, 13, 2).type, at(s, 3, 0).type], ['b', 'e', 'n'])
  assert.deepEqual(at(s, 2, 0).style.border.top, { style: 'medium', color: '#000000' })
  assert.deepEqual([at(s, 2, 0).style.fill, at(s, 2, 0).style.font.color], ['#4f81bd', '#ffffff'])
  // Excel shows #e6b8b7; its integer HSL rounding may differ from ours by one step per channel.
  const channels = hex => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16)), want = channels('#e6b8b7')
  assert.ok(channels(at(s, 14, 1).style.fill).every((v, i) => Math.abs(v - want[i]) <= 1), at(s, 14, 1).style.fill)
  const { italic, underline, strike, color } = at(s, 15, 1).style.font
  assert.deepEqual([italic, underline, strike, color], [true, true, true, '#c00000'])
  assert.deepEqual(at(s, 3, 5).style.align, { h: 'general', v: 'top', wrap: true, indent: 0 })
  const second = await wb.sheet(1)
  assert.deepEqual([second.cols[0], second.showGrid, s.showGrid], [0, false, true])
  const empty = await wb.sheet(2)
  assert.deepEqual([empty.rows.length, empty.cols.length, empty.cells], [1, 1, []])
  await assert.rejects(wb.sheet('nope'), /"見積書", "Second", "Empty"/)
})

test('input types', async () => {
  const padded = new Uint8Array(file.length + 7)
  padded.set(file, 7)
  for (const data of [new Blob([file]), padded.slice(7).buffer, padded.subarray(7)]) assert.equal((await readWorkbook(data)).names.length, 3)
})

test('prefixes, missing refs, strings, chartsheets', async () => {
  const wb = await readWorkbook(book(`<x:worksheet><x:sheetData><x:row><x:c t="s"><x:v>0</x:v></x:c><x:c t="inlineStr"><x:is><x:t>a_x000D_&#10;b&#x3042;</x:t></x:is></x:c></x:row>
    <x:row><x:c r="C2" t="str"><x:v>f</x:v></x:c><x:c><x:v>0.5</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
  { 'xl/ss.xml': '<sst><si><r><t>漢</t></r><r><t xml:space="preserve">字 </t></r><rPh sb="0" eb="1"><t>かんじ</t></rPh></si></sst>' }))
  assert.deepEqual(wb.names, ['A & B'])
  assert.deepEqual((await wb.sheet(0)).cells.map(({ r, c, text }) => [r, c, text]), [[0, 0, '漢字 '], [0, 1, 'a\nbあ'], [1, 2, 'f'], [1, 3, '0.5']])
})

test('formulas giving "" are reported as blockers and do not extend the range', async () => {
  const s = await first('<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" t="str"><f>""</f><v></v></c><c r="C1"/></row></sheetData></worksheet>')
  assert.deepEqual([s.blockers, s.cols.length], [[{ r: 0, c: 1 }], 1])
})

test('default column width follows the default font', async () => {
  const one = '<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'
  assert.equal((await first(one)).cols[0], 64)
  assert.equal((await first(one, { 'xl/st.xml': '<styleSheet><fonts><font><sz val="11"/><name val="游ゴシック"/></font></fonts></styleSheet>' })).cols[0], 72)
})

test('styled defaults do not blow up the range; far cells and merges stay bounded', async () => {
  const s = await first(`<worksheet><cols><col min="1" max="16384" width="10" style="1"/></cols><sheetData><row r="1"><c r="B1"><v>1</v></c></row>
    <row r="1048576" s="1" customFormat="1"/></sheetData><mergeCells><mergeCell ref="D9:XFD9"/><mergeCell ref="bad"/></mergeCells></worksheet>`)
  assert.deepEqual([s.rows.length, s.cols.length, s.merges.length], [1, 2, 0])
})

test('clear errors for bad files', async () => {
  await assert.rejects(readWorkbook(Buffer.from('hello, not a zip')), /Not an \.xlsx/)
  await assert.rejects(readWorkbook(new Uint8Array()), /Not an \.xlsx/)
  await assert.rejects(readWorkbook(Buffer.from('d0cf11e0a1b11ae10000', 'hex')), /Legacy \.xls or password/)
  await assert.rejects(readWorkbook(zip({ 'a.txt': 'x' })), /no workbook/)
  for (const xml of ['<worksheet><sheetData>', '</a>', '<a b="', '<!DOCTYPE x>', '<a><!-- ']) await assert.rejects(first(xml), /Corrupt/)
  const cut = Buffer.from(file)
  cut.fill(0, 40, 900)
  await assert.rejects(readWorkbook(cut).then(w => w.sheet(0)), Error)
})

test('shapes: position, theme colours, line style and text', async () => {
  const at = (tag, c, r, d) => `<d:${tag}><d:col>${c}</d:col><d:colOff>${d}</d:colOff><d:row>${r}</d:row><d:rowOff>${d}</d:rowOff></d:${tag}>`
  const anchor = (to, body) => `<d:twoCellAnchor>${at('from', 1, 1, 9525)}${at('to', ...to)}${body}</d:twoCellAnchor>`
  const style = '<d:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></d:style>'
  const s = await first('<worksheet><sheetData/></worksheet>', {
    'data/_rels/any.xml.rels': `<Relationships>${rel('d', 'drawing', 'dr.xml')}</Relationships>`,
    'data/dr.xml': `<d:wsDr xmlns:d="d" xmlns:a="a">${anchor([3, 4, 0], `<d:sp><d:spPr><a:prstGeom prst="roundRect"/></d:spPr>${style}<d:txBody><a:bodyPr anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1100" b="1"/><a:t>DX支援</a:t></a:r></a:p></d:txBody></d:sp>`)
    }${anchor([5, 2, 9525], '<d:cxnSp><d:spPr><a:xfrm flipH="1"/><a:prstGeom prst="straightConnector1"/><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></d:spPr></d:cxnSp>')
    }${anchor([900, 900, 0], '<d:sp><d:nvSpPr><d:cNvPr hidden="1"/></d:nvSpPr><d:spPr/></d:sp>')}${anchor([900, 900, 0], '<d:graphicFrame/>')}</d:wsDr>`
  })
  const [box, arrow] = s.shapes
  assert.deepEqual([s.shapes.length, s.rows.length, s.cols.length], [2, 4, 6])
  assert.deepEqual([box.kind, box.fill, box.line, box.valign, box.from], ['roundRect', '#4472c4', '#172c51', 'center', { c: 1, dx: 1, r: 1, dy: 1 }])
  assert.deepEqual(box.text[0].runs.map(r => [r.text, r.font.name, r.font.size, r.font.bold, r.font.color]), [['DX', 'Calibri', 11, true, '#ffffff'], ['支援', 'Yu Gothic', 11, true, '#ffffff']])
  assert.deepEqual([arrow.kind, arrow.fill, arrow.line, arrow.lineWidth, arrow.flipH, arrow.head, arrow.tail], ['line', null, '#ff0000', 2, true, false, { type: 'triangle', w: 1, len: 1 }])
})

test('pictures: bytes, crop and size', async () => {
  const pic = (id, extra = '') => `<d:twoCellAnchor><d:from/><d:to><d:col>1</d:col><d:row>1</d:row></d:to><d:pic><d:blipFill><a:blip r:embed="${id}"/>${extra}</d:blipFill><d:spPr/></d:pic></d:twoCellAnchor>`
  const s = await first('<worksheet><sheetData/></worksheet>', {
    'data/_rels/any.xml.rels': `<Relationships>${rel('d', 'drawing', 'dr.xml')}</Relationships>`,
    'data/_rels/dr.xml.rels': `<Relationships>${rel('p', 'image', '../media/i.png')}</Relationships>`,
    'data/dr.xml': `<d:wsDr>${pic('p', '<a:srcRect l="25000" b="-5"/>')}${pic('p')}${pic('gone')}</d:wsDr>`, 'media/i.png': Buffer.from([1, 0, 255])
  })
  assert.deepEqual(s.shapes.map(x => x.picture && [...x.picture]), [[1, 0, 255], [1, 0, 255], undefined])
  assert.deepEqual(s.shapes[0].crop, [0.25, 0, 0, 0])
  const { createCanvas } = await import('@napi-rs/canvas')
  for (const type of ['image/png', 'image/jpeg']) assert.deepEqual(imageSize(createCanvas(30, 20).toBuffer(type)), [30, 20])
  assert.equal(imageSize(Buffer.from('not a picture, but long enough')), null)
  assert.equal(imageSize(Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0, 0, 0, 0, 0, 0, 0, 0])), null)
})
