import test from 'node:test'
import assert from 'node:assert/strict'
import { CellError, compile, evaluate } from '../src/formula.js'

const cells = { A1: 5, B1: -3, A2: '完了', B2: 10, A3: 46382 /* 2026-12-26, a Saturday */, B3: 'abc', A5: new CellError('#N/A') }
const map = new Map(Object.entries(cells).map(([k, v]) => [(k[1] - 1) * 16384 + k.charCodeAt(0) - 65, v]))
const sheets = { S: { map, rows: 5, cols: 2 }, "O'Neil 表": { map: new Map([[0, 46382]]), rows: 1, cols: 1 } }
const book = { cache: new Map(), names: new Map([['祝日', "'O''Neil 表'!$A:$A"]]), spend() {}, values: name => sheets[name] }
const run = (formula, r = 0, c = 0) => { const v = evaluate(compile(formula, { r: 0, c: 0 }), book, 'S', r, c); return v instanceof CellError ? v.code : v }

test('operators, comparison and errors', () => {
  const cases = { '-2^2': 4, '1+2*3%': 1.06, '"a"="A"': true, 'A4=""': true, 'A4=0': true, '1<"a"': true, 'A1&"x"': '5x', 'A2+1': '#VALUE!', '1/0': '#DIV/0!', 'Nope!A1': '#REF!', '名前なし': '#NAME?', 'A5=1': '#N/A' }
  for (const [formula, want] of Object.entries(cases)) assert.equal(run(formula), want, formula)
})

test('references move with the cell unless fixed', () => {
  assert.deepEqual([run('A1', 1), run('$A$1', 1), run('A$1', 1, 1), run('ROW()', 6), run('COLUMN(B1)')], [run('A2'), 5, -3, 7, 2])
})

test('functions used in conditional formats', () => {
  const cases = {
    'AND(A1>=0,B1<0)': true, 'COUNTIF(祝日,$A3)>0': true, 'COUNTIF(A1:B3,">4")': 3, 'COUNTIF(B:B,"a*")': 1, 'WEEKDAY(A3)': 7, 'WEEKDAY(A3,2)>5': true, 'OR(WEEKDAY(A3)={1,7})': true,
    'TEXT(A3,"yyyy/m/d")': '2026/12/26', 'IFERROR(1/0,"x")': 'x', 'ISERROR(SEARCH("z",A2))': true, 'NOT(ISERROR(SEARCH("完",A2)))': true, 'LEN(TRIM(A4))=0': true, 'SUMPRODUCT((A1:B2>0)*1)': 3,
    'VLOOKUP("完了",A1:B3,2,FALSE)': 10, 'MATCH(10,B1:B3,0)': 2, 'EOMONTH(A3,0)': 46387, 'NETWORKDAYS(A3,A3+6)': 5, 'DATE(2024,2,30)': 45352, 'ROUND(2.345,2)': 2.35, 'INDIRECT("B2")': 10, 'MAX(A4:B4)': 0,
    'IF(A1>3,"a","b")': 'a', 'MOD(-1,3)': 2, 'DATEDIF(DATE(2024,1,31),DATE(2024,3,1),"m")': 1, 'ISNA(A5)': true
  }
  for (const [formula, want] of Object.entries(cases)) assert.equal(run(formula), want, formula)
  const now = new Date()
  assert.equal(run('YEAR(TODAY())*100+MONTH(TODAY())'), now.getFullYear() * 100 + now.getMonth() + 1)
})

test('anything unsupported is an Error, not a wrong answer', () => {
  for (const formula of ['FOO(1)', '1+', '(1', 'A1:B2:C3 D4', '[1]Sheet1!A1+', '"open']) assert.throws(() => compile(formula, { r: 0, c: 0 }), Error, formula)
})
