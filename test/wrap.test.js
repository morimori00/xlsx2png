import test from 'node:test'
import assert from 'node:assert/strict'
import { layoutText, readText, readTheme } from '../src/drawing.js'
import { wrap } from '../src/text.js'
import { parseXml } from '../src/xml.js'

// A font without files: 10 px for every East Asian character, 5 px for the others.
const ctx = { font: '', measureText(t) { const size = +/([\d.]+)px/.exec(this.font)[1]; return { width: [...t].reduce((w, ch) => w + (ch > '\u2fff' ? 1 : 0.5), 0) * size } } }
const font = { name: 'Calibri', size: 7.5 }
const box = (width, ...runs) => layoutText(ctx, [{ align: 'left', runs: runs.map(text => ({ text, font: { ...font } })) }], width).map(l => l.parts.map(p => p.text).join(''))

// What Excel does, read from Excel for Mac 16.94 through AppleScript.
test('lines break where Excel breaks them', () => {
  const cases = [
    [58, ['スケジュール'], ['スケジュー', 'ル']], [48, ['スケジュール'], ['スケ', 'ジュール']], [60, ['スケジュール'], ['スケジュール']],
    [41, ['あいうえ、おか'], ['あいうえ、', 'おか']], [41, ['あいうえ！'], ['あいう', 'え！']], [31, ['終わり。」次'], ['終わ', 'り。」', '次']], [41, ['あいう（え'], ['あいう', '（え']], [41, ['あいうえ…'], ['あいうえ', '…']],
    [52, ['12月25日(金)の予定'], ['12月25日', '(金)の予定']], [50, ['See Internationalization'], ['See ', 'Internatio', 'nalization']], [48, ['state-of-the-art'], ['state-of-', 'the-art']], [30, ['foo/bar'], ['foo/ba', 'r']],
    [29, ['100%増、50℃'], ['100%', '増、', '50℃']], [45, ['資料(仮)abcd'], ['資料', '(仮)abcd']]
  ]
  for (const [width, runs, want] of cases) assert.deepEqual(box(width, ...runs), want, runs.join('|'))
})

test('a change of font inside a word or before its punctuation is no place to break', () => {
  assert.deepEqual(box(45, 'Sche', 'dule', ' view'), ['Schedule ', 'view'])
  assert.deepEqual(box(30, 'ABCDEF', '、GHI'), ['ABCDEF、', 'GHI'])
})

test('widths leave out trailing spaces, and lines are as high as their font', () => {
  const [line] = layoutText(ctx, [{ align: 'left', runs: [{ text: 'ab  ', font }] }], 100)
  assert.deepEqual([line.width, line.height], [10, 10 * 1.221])
  assert.equal(layoutText(ctx, [{ align: 'left', runs: [{ text: 'あ', font: { ...font, name: '游ゴシック' } }] }], 100)[0].height, 16.73)
})

test('symbols that both fonts have use the one Office picks', () => {
  const theme = readTheme(null), base = { latin: 'L', ea: 'E', size: 11 }
  const fonts = text => readText(parseXml(`<b><p><r><t>${text}</t></r></p></b>`), theme, base)[0].runs.map(r => r.font.name + r.text)
  assert.deepEqual(fonts('5℃×α“x”…'), ['L5℃', 'E×', 'Lα', 'E“', 'Lx', 'E”', 'L…'])
})

test('cells use the same places to break', () => {
  ctx.font = '10px x'
  assert.deepEqual(wrap(ctx, '12月25日(金)', 50), ['12月25日', '(金)'])
  assert.deepEqual(wrap(ctx, 'a state-of-it', 45), ['a state-', 'of-it'])
})

test('long texts are measured in linear time, also on a line without an end', () => {
  for (const [text, width] of [['漢'.repeat(20000), Infinity], ['ab '.repeat(7000), Infinity], ['漢'.repeat(20000), 5000], ['a'.repeat(20000), 30]]) {
    let measured = 0
    const counting = { measureText: t => { measured += t.length; return { width: [...t].reduce((w, ch) => w + (ch > '\u2fff' ? 10 : 5), 0) } } }
    const lines = wrap(counting, text, width)
    assert.equal(lines.join('').replaceAll(' ', ''), text.replaceAll(' ', ''))
    assert.ok(measured < text.length * 40, `${measured} characters measured for ${text.length}`)
  }
})

test('the end of a broken word stays whole if it fits, although a part of it does not', () => {
  // As joined emoji and Arabic letters do: "xyz" is narrower than "xy".
  const joining = { measureText: t => ({ width: t.replaceAll('xyz', 'x').length * 10 }) }
  assert.deepEqual(wrap(joining, 'abcxyz', 30), ['abc', 'xyz'])
  assert.deepEqual(wrap(joining, 'abcxyz', 15), ['a', 'b', 'c', 'xyz'])
})
