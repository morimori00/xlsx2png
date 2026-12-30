import test from 'node:test'
import assert from 'node:assert/strict'
import { formatValue } from '../src/format.js'

// The results are the texts of cells in Excel for Mac 16.94.
const check = rows => { for (const [code, value, want] of rows) assert.equal(formatValue(value, code), want, `${code} ${value}`) }

test('numbers in kanji, formal kanji and full-width digits', () => check([
  ['[DBNum1]General', 0, '〇'], ['[DBNum1]General', 10, '十'], ['[DBNum1][$-411]General', 1234567, '百二十三万四千五百六十七'], ['[DBNum1]General', 10000, '一万'],
  ['[DBNum1]General', 10000000, '千万'], ['[DBNum1]General', 999999999999, '九千九百九十九億九千九百九十九万九千九百九十九'], ['[DBNum1]"金"General"円"', -123, '-金百二十三円'],
  ['[DBNum1]General', 123456789.123, '一億二千三百四十五万六千七百八十九.一二三'], ['[DBNum1]General', 0.00001234, '〇.〇〇〇〇一二三四'],
  ['[DBNum1]0', 100, '一〇〇'], ['[DBNum1]#,##0', 1234567, '一,二三四,五六七'], ['[DBNum1]0.00', 123.456, '一二三.四六'], ['[DBNum1]0"m2"', 12, '一二m2'],
  ['[DBNum2]General', 11, '壱拾壱'], ['[DBNum2]General', 1234567890, '壱拾弐億参阡四百伍拾六萬七阡八百九拾'], ['[DBNum2]0', 123, '壱弐参'],
  ['[DBNum3]General', 11, '十１'], ['[DBNum3]General', 10500, '１万５百'], ['[DBNum3]#,##0', 1234, '１,２３４'],
  ['[DBNum1]0;[DBNum3](0)', -12, '(１２)'], ['[DBNum4]General', 12, '12'], ['[DBNum1]@', 12, '12'], ['@', 12, '12'], ['[DBNum1]General', 1e12, '1E+12']
]))

test('dates and times in kanji', () => check([
  ['[DBNum1][$-411]ggge"年"m"月"d"日"', 46386, '令和八年十二月三十日'], ['[DBNum1][$-411]ggge"年"mm"月"dd"日"', 43586, '令和一年〇五月〇一日'], ['[DBNum1]yyyy"年"m"月"', 46386, '二〇二六年十二月'],
  ['[DBNum2][$-411]m"月"d"日"', 45310, '壱月壱拾九日'], ['[DBNum3][$-411]yyyy/mm/dd', 46386, '２０２６/１２/３０'], ['[DBNum1]yy"年"', 38353, '〇五年'],
  ['[DBNum1]h"時"mm"分"', 0, '〇時〇〇分'], ['[DBNum1][h]:mm', 100, '二千四百:〇〇'], ['[DBNum3][h]:mm', 100, '２千４百:００'], ['[DBNum1]mm:ss.00', 0.300123, '十二:十.六三']
]))

test('Chinese and Korean', () => check([
  ['[DBNum1][$-804]General', 1001, '一千○一'], ['[DBNum1][$-804]General', 101000, '一十万一千'], ['[DBNum1][$-804]General', 100010000, '一亿○一万'], ['[DBNum2][$-804]General', 1234, '壹仟贰佰叁拾肆'],
  ['[DBNum1][$-804]m"月"', 46386, '十二月'], ['[DBNum2][$-804]m"月"', 46386, '壹拾贰月'], ['[DBNum1][$-404]General', 10010, '一萬○一十'], ['[DBNum3][$-404]General', 1001, '１千０１'], ['[DBNum1][$-412]General', 1001, '一千一']
]))
