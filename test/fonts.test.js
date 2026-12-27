import test from 'node:test'
import assert from 'node:assert/strict'
import { existsSync } from 'node:fs'
import { GlobalFonts, createCanvas } from '@napi-rs/canvas'
import { cssFont } from '../src/text.js'
import { digitWidth, lineHeight, loadOfficeFonts, resolveFont } from '../src/fonts.js'

test('localized names and weights', () => {
  const cases = { '游ゴシック': ['Yu Gothic', 400], '游ゴシック Light': ['Yu Gothic', 300], 'Yu Gothic Medium': ['Yu Gothic', 500], 'ＭＳ Ｐゴシック': ['MS PGothic', 400],
    'メイリオ': ['Meiryo', 400], 'HGP創英角ｺﾞｼｯｸUB': ['HGPSoeiKakugothicUB', 400], 'Calibri Light': ['Calibri', 300], 'Light': ['Light', 400], 'Foo': ['Foo', 400], '': ['', 400] }
  for (const [name, [family, weight]] of Object.entries(cases)) assert.deepEqual(resolveFont(name), { family, weight })
})

test('column unit and row height match Excel on Windows', () => {
  for (const [name, size, digit, line] of [['Calibri', 11, 7, 20], ['Aptos Narrow', 11, 7, 20], ['游ゴシック', 11, 8, 25], ['ＭＳ Ｐゴシック', 11, 8, 18], ['Arial', 10, 7, 17]]) {
    assert.deepEqual([digitWidth({ name, size }), lineHeight({ name, size })], [digit, line], name)
  }
})

const office = existsSync('/Applications/Microsoft Excel.app/Contents/Resources/DFonts')
test('Office fonts load, with weights and the inner faces of collections', { skip: !office && 'needs Office for Mac' }, async () => {
  const plain = ['游ゴシック', '游明朝', 'メイリオ', 'Calibri', 'Aptos Narrow'], inner = ['ＭＳ Ｐゴシック', 'MS UI Gothic', 'ＭＳ Ｐ明朝', 'Meiryo UI', 'Yu Gothic UI']
  const hg = ['P', 'S'].flatMap(p => ['創英角ｺﾞｼｯｸUB', 'ｺﾞｼｯｸE', '明朝E'].map(n => `HG${p}${n}`))
  await loadOfficeFonts(GlobalFonts, [...plain, ...inner, ...hg])
  const ctx = createCanvas(200, 60).getContext('2d')
  const look = (name, text = '図ァリト12', style = {}) => {
    ctx.font = cssFont({ name, size: 24, ...style })
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, 200, 60)
    ctx.fillStyle = '#000'; ctx.fillText(text, 5, 42)
    return { ink: ctx.getImageData(0, 0, 200, 60).data.reduce((a, v) => a - v, 255 * 4 * 200 * 60), width: ctx.measureText(text).width }
  }
  const missing = look('No Such Font').ink, seen = new Set()
  for (const n of [...plain, ...inner, ...hg]) {
    const { ink } = look(n)
    assert.notEqual(ink, missing, `${n} is a fallback`)
    assert.ok(!seen.has(ink), `${n} looks like another font`)
    seen.add(ink)
    assert.ok(look(n, '図ァリト12', { bold: true }).ink > ink * 1.1, `${n} bold is heavier`)
  }
  for (const [a, b, c] of [['游ゴシック Light', '游ゴシック', '游ゴシック Medium']]) assert.ok(look(a).ink < look(b).ink && look(b).ink < look(c).ink)
  for (const [proportional, fixed] of [['ＭＳ Ｐゴシック', 'ＭＳ ゴシック'], ['Meiryo UI', 'メイリオ'], ['HGP創英角ｺﾞｼｯｸUB', 'HG創英角ｺﾞｼｯｸUB'], ['ＭＳ Ｐ明朝', 'ＭＳ 明朝']]) {
    assert.ok(look(proportional, 'ァィゥリト').width < look(fixed, 'ァィゥリト').width, proportional)
  }
})
