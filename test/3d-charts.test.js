import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { parseXml } from '../src/xml.js'

const solid = color => `<spPr><solidFill><srgbClr val="${color}"/></solidFill></spPr>`
const cache = (tag, values) => `<${tag}><numRef><numCache><ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></${tag}>`
const ser = (i, color, values, more = '') => `<ser><idx val="${i}"/><order val="${i}"/><tx><v>S${i}</v></tx>${solid(color)}${more}${cache('val', values)}</ser>`
const view = (x, y, right = 1, more = '') => `<view3D><rotX val="${x}"/><rotY val="${y}"/><rAngAx val="${right}"/>${more}</view3D>`
const axes = (value = '<scaling><min val="0"/><max val="10"/></scaling>', hidden = 1) => `<catAx><axId val="1"/><axPos val="b"/><delete val="${hidden}"/></catAx><valAx><axId val="2"/><axPos val="l"/>${value}<delete val="${hidden}"/></valAx>`
/** A 200 x 100 chart that is all plot, and its pixels. */
const chart = (type, look, body, ax = axes(), w = 200, h = 100) => {
  const warnings = [], root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/>${look}<plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout><${type}>${body}<axId val="1"/><axId val="2"/><axId val="3"/></${type}>${ax}</plotArea></chart></chartSpace>`)
  const model = readChart(root, Object.assign(readTheme(null), { excel2007: true }), () => null, m => warnings.push(m)), canvas = createCanvas(w, h), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, w, h)
  drawChart(ctx, model, w, h)
  const { data } = ctx.getImageData(0, 0, w, h), at = (x, y) => '#' + [...data.subarray((y * w + x) * 4, (y * w + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('')
  /** Bounding box of a colour. */
  const box = color => { let b = [w, h, -1, -1]; for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (at(x, y) === color) b = [Math.min(b[0], x), Math.min(b[1], y), Math.max(b[2], x), Math.max(b[3], y)]; return b }
  const count = color => { let n = 0; for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (at(x, y) === color) n++; return n }
  return { model, warnings, at, box, count }
}
const near = (got, want, slack = 2) => got.forEach((v, i) => assert.ok(Math.abs(v - want[i]) <= slack, `${got} is not near ${want}`))
const [FRONT, TOP, SIDE] = ['#ff0000', '#d90000', '#b30000']
const column = '<barDir val="col"/><grouping val="clustered"/>', noGap = '<gapWidth val="0"/><gapDepth val="0"/>'

test('a column has a front, a top and a side, and nothing is reported', () => {
  // As deep as it is wide (100%), so with right angles the back is moved by sin(30) of the width in both directions.
  const { box, warnings } = chart('bar3DChart', view(30, 30), column + ser(0, 'FF0000', [10]) + noGap)
  assert.deepEqual(warnings, [])
  const [left, , right, bottom] = box(FRONT), wide = right - left
  near([left, right, bottom], [0, 133, 99])
  near(box(SIDE), [133, 0, 199, 99])
  near(box(TOP), [0, 0, 199, wide / 2], 3)
})
test('rotation shows the other side, a view from below the underside', () => {
  const body = column + ser(0, 'FF0000', [10]) + noGap
  assert.ok(chart('bar3DChart', view(30, 330), body).box(SIDE)[0] < 3)
  assert.ok(chart('bar3DChart', view(-30, 30), body).box(TOP)[3] > 97)
  // Without an angle only the front is left.
  near(chart('bar3DChart', view(0, 0), body).box(FRONT), [0, 0, 199, 99])
})
test('perspective makes what is far away smaller, and height is a share of the width', () => {
  const body = '<barDir val="col"/><grouping val="standard"/>' + ser(0, 'FF0000', [10]) + ser(1, '0000FF', [10]) + '<gapWidth val="100"/>', { box } = chart('bar3DChart', view(20, 0, 0, '<perspective val="120"/>'), body)
  const [a, , b] = box('#0000ff'), [c, , d] = box(FRONT)
  assert.ok(b - a < (d - c) * 0.95)
  const flat = chart('bar3DChart', `<view3D><rotX val="0"/><hPercent val="25"/><rotY val="0"/><rAngAx val="1"/></view3D>`, column + ser(0, 'FF0000', [10]) + noGap).box(FRONT)
  near(flat, [0, 25, 199, 74])
})
test('series stand one behind the other, the first one in front', () => {
  const { at, box } = chart('bar3DChart', view(0, 0), '<barDir val="col"/><grouping val="standard"/>' + ser(0, 'FF0000', [5]) + ser(1, '0000FF', [10]) + noGap)
  assert.deepEqual([at(100, 75), at(100, 25)], [FRONT, '#0000ff'])
  near(box('#0000ff'), [0, 0, 199, 49])
})
test('cones and pyramids get narrower, up to the value or to the largest one', () => {
  const widths = shape => { const { at } = chart('bar3DChart', view(0, 0), column + ser(0, 'FF0000', [10, 5], `<shape val="${shape}"/>`) + noGap); return [2, 48, 55, 97].flatMap(y => [0, 1].map(k => { let n = 0; for (let x = k * 100; x < k * 100 + 100; x++) if (at(x, y) !== '#ffffff') n++; return n })) }
  near(widths('pyramid'), [2, 0, 48, 0, 55, 10, 97, 94], 5)
  near(widths('pyramidToMax'), [2, 0, 48, 0, 55, 55, 97, 97], 5)
  near(widths('coneToMax'), [2, 0, 48, 0, 55, 55, 97, 97], 5)
  near(widths('cylinder'), [100, 0, 100, 0, 100, 100, 100, 100], 5)
})
test('bars lie, lines are ribbons with the fill of the series, areas are slabs', () => {
  const bar = chart('bar3DChart', view(0, 0), '<barDir val="bar"/><grouping val="clustered"/>' + ser(0, 'FF0000', [5]) + noGap)
  near(bar.box(FRONT), [0, 0, 99, 99])
  const line = chart('line3DChart', view(90, 0, 0, '<perspective val="0"/>'), '<grouping val="standard"/>' + ser(0, 'FF0000', [5, 5]) + '<gapDepth val="0"/>')
  near([line.box(TOP)[0], line.box(TOP)[2]], [50, 149])
  assert.ok(chart('line3DChart', view(0, 0), '<grouping val="standard"/>' + ser(0, 'FF0000', [5, null, 5])).count(TOP) === 0)
  const area = chart('area3DChart', view(0, 0), '<grouping val="standard"/>' + ser(0, 'FF0000', [5, 5]))
  near(area.box(FRONT), [50, 50, 149, 99])
  assert.ok(chart('area3DChart', view(30, 30), '<grouping val="standard"/>' + ser(0, 'FF0000', [5, 5])).count(SIDE) > 20)
})
test('pies are discs with a rim in front, and start at the angle of rotation', () => {
  const body = `<varyColors val="1"/><ser><idx val="0"/><dPt><idx val="0"/>${solid('FF0000')}</dPt><dPt><idx val="1"/>${solid('0000FF')}</dPt>${cache('val', [1, 1])}</ser>`
  const pie = chart('pie3DChart', view(30, 0, 0), body, ''), turned = chart('pie3DChart', view(30, 90, 0), body, '')
  assert.deepEqual([pie.at(130, 40), pie.at(70, 40)], ['#ff0000', '#0000ff'])
  assert.deepEqual([turned.at(100, 60), turned.at(100, 20)], ['#ff0000', '#0000ff'])
  const top = turned.box('#ff0000'), rim = turned.box('#bf0000')
  assert.ok(rim[3] > top[3] + 5 && turned.box('#0000bf')[2] === -1)
  near(chart('pie3DChart', view(90, 0, 0), body, '', 200, 200).box('#ff0000'), [101, 2, 198, 198])
})
test('walls and floor are drawn behind, the floor where the category axis crosses', () => {
  const walls = `<floor>${solid('00FF00')}</floor><sideWall>${solid('00FFFF')}</sideWall><backWall>${solid('FFFF00')}</backWall>`
  const { box, count } = chart('bar3DChart', view(30, 30) + walls, column + ser(0, 'FF0000', [5, -5]), axes('<scaling><min val="-10"/><max val="10"/></scaling>'))
  assert.ok(count('#00ffff') > 100 && count('#ffff00') > 100)
  const [, top, , bottom] = box('#00ff00')
  assert.ok(top > 25 && bottom < 75)
})
test('without values on both sides of zero the axis ends at the last value', () => {
  // KB 214075: only 2-D charts keep 5% free there.
  const top = values => chart('bar3DChart', view(0, 0), column + ser(0, 'FF0000', values), axes('', 1)).box(FRONT)[1]
  assert.ok(top([10, 5]) < 2)
  assert.ok(top([10, -5]) > 5)
})
test('bad values end in a chart, not in an error', () => {
  const look = (x, y, more) => `<view3D><rotX val="${x}"/><rotY val="${y}"/>${more}</view3D>`
  for (const type of ['bar3DChart', 'line3DChart', 'area3DChart', 'pie3DChart']) {
    for (const v of ['', look('x', -5, '<perspective val="999"/>'), look(1e9, 'NaN', '<rAngAx val="0"/><perspective val="240"/>'), look(-90, 270, '<hPercent val="0"/><depthPercent val="1e99"/><rAngAx val="0"/>')]) {
      for (const values of [[], [null], [0, 0], [1e300, -1e300], [1, null, 3]]) {
        for (const more of ['<grouping val="standard"/>', '<grouping val="percentStacked"/><gapDepth val="-9"/><shape val="cone"/>', '<barDir val="bar"/><shape val="nonsense"/>']) {
          for (const ax of [axes('', 0), axes('<scaling><orientation val="maxMin"/><min val="2"/><max val="1"/></scaling>', 0), '']) chart(type, v, more + ser(0, 'FF0000', values), ax, 60, 40)
        }
      }
    }
  }
})
test('names that only look like a 3-D chart are reported', () => {
  for (const name of ['scatter3DChart', 'bubble3DChart', '3Dbar3DChart', 'doughnut3DChart', '__proto__3DChart']) {
    const warnings = []
    assert.equal(readChart(parseXml(`<chartSpace><chart><plotArea><${name.replace(/^\W*(3|_)/, 'x$1')}>${ser(0, 'FF0000', [1])}</${name.replace(/^\W*(3|_)/, 'x$1')}></plotArea></chart></chartSpace>`), readTheme(null), () => null, m => warnings.push(m)), null)
    assert.match(warnings[0], /not supported/)
  }
})
test('there is a limit to the solids of a chart, and its data table is reported', () => {
  const values = Array.from({ length: 2e4 }, () => 1), warnings = []
  const model = readChart(parseXml(`<chartSpace><chart>${view(15, 20)}<plotArea><bar3DChart><grouping val="stacked"/>${`<ser>${'<val><numRef><f>A</f></numRef></val>'}</ser>`.repeat(40)}<axId val="1"/><axId val="2"/></bar3DChart>${axes()}<dTable/></plotArea></chart></chartSpace>`), readTheme(null), () => ({ values, codes: [] }), m => warnings.push(m))
  assert.deepEqual(warnings, ['the data table of a 3-D chart is not drawn'])
  const ctx = createCanvas(200, 100).getContext('2d'), { fill } = ctx
  let faces = 0
  ctx.fill = () => { faces++; if (faces % 1000 === 0) fill.call(ctx) }
  drawChart(ctx, model, 200, 100)
  assert.ok(faces > 1000 && faces <= 600010, String(faces))
})
