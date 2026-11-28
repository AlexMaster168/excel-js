import {describe, expect, it} from 'vitest'
import {createEvaluator} from '@core/formula/evaluator'
import {formatValue, parseDateText, dateToSerial} from '@core/formula/values'
import {SheetDisplay} from '@core/format/display'
import {formatNumber, setFormatLocale, changeDecimals, formatKind} from '@core/format/numfmt'

type Data = Record<string, string>

/** Книга из листов {имя: {A1: '...'}} в формате стора (ключи row:col). */
function book(sheets: Record<string, Record<string, string>>) {
  return Object.entries(sheets).map(([name, cells]) => {
    const dataState: Data = {}
    for (const [ref, v] of Object.entries(cells)) {
      const m = /^([A-Z]+)(\d+)$/.exec(ref)!
      let col = 0
      for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64
      dataState[`${+m[2] - 1}:${col - 1}`] = v
    }
    return {name, dataState, stylesState: {} as Record<string, {numFmt?: string}>}
  })
}

function calc(cells: Record<string, string>, ref = 'Z99', formula?: string, extra: Record<string, Record<string, string>> = {}) {
  const sheets = book({Main: formula ? {...cells, [ref]: formula} : cells, ...extra})
  const ev = createEvaluator(sheets)
  const m = /^([A-Z]+)(\d+)$/.exec(ref)!
  let col = 0
  for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64
  return formatValue(ev.cell(0, +m[2] - 1, col - 1))
}

const fruits = {
  A1: 'Товар', B1: 'Цена', C1: 'Кол-во',
  A2: 'Яблоки', B2: '10', C2: '4',
  A3: 'Груши', B3: '20', C3: '5',
  A4: 'Сливы', B4: '30', C4: '6'
}

describe('поиск', () => {
  it('VLOOKUP точный и приблизительный', () => {
    expect(calc(fruits, 'E1', '=VLOOKUP("Груши",A2:C4,2,FALSE)')).toBe('20')
    expect(calc(fruits, 'E1', '=VLOOKUP("Киви",A2:C4,2,FALSE)')).toBe('#N/A')
    expect(calc({A1: '0', B1: 'F', A2: '50', B2: 'C', A3: '90', B3: 'A'}, 'E1', '=VLOOKUP(75,A1:B3,2)')).toBe('C')
  })
  it('INDEX/MATCH, XLOOKUP, HLOOKUP', () => {
    expect(calc(fruits, 'E1', '=INDEX(C2:C4,MATCH("Сливы",A2:A4,0))')).toBe('6')
    expect(calc(fruits, 'E1', '=XLOOKUP("Груши",A2:A4,C2:C4)')).toBe('5')
    expect(calc(fruits, 'E1', '=XLOOKUP("Киви",A2:A4,C2:C4,"нет")')).toBe('нет')
    expect(calc(fruits, 'E1', '=HLOOKUP("Цена",A1:C4,3,FALSE)')).toBe('20')
  })
  it('ROW/COLUMN/ROWS/OFFSET/INDIRECT', () => {
    expect(calc({}, 'C5', '=ROW()*10+COLUMN()')).toBe('53')
    expect(calc(fruits, 'E1', '=ROWS(A1:C4)*COLUMNS(A1:C4)')).toBe('12')
    expect(calc(fruits, 'E1', '=SUM(OFFSET(B1,1,0,3,1))')).toBe('60')
    expect(calc(fruits, 'E1', '=INDIRECT("B"&3)')).toBe('20')
  })
})

describe('условные агрегаты', () => {
  it('COUNTIF/SUMIF/AVERAGEIF с операторами и масками', () => {
    expect(calc(fruits, 'E1', '=COUNTIF(B2:B4,">15")')).toBe('2')
    expect(calc(fruits, 'E1', '=SUMIF(A2:A4,"Г*",B2:B4)')).toBe('20')
    expect(calc(fruits, 'E1', '=AVERAGEIF(C2:C4,"<>5")')).toBe('5')
    expect(calc(fruits, 'E1', '=COUNTIF(A1:A4,"сливы")')).toBe('1')
  })
  it('SUMIFS/COUNTIFS/MAXIFS', () => {
    expect(calc(fruits, 'E1', '=SUMIFS(B2:B4,C2:C4,">=5",A2:A4,"<>Сливы")')).toBe('20')
    expect(calc(fruits, 'E1', '=COUNTIFS(B2:B4,">5",C2:C4,"<6")')).toBe('2')
    expect(calc(fruits, 'E1', '=MAXIFS(B2:B4,C2:C4,"<6")')).toBe('20')
  })
  it('массивы: SUMPRODUCT с условием и SUM по произведению', () => {
    expect(calc(fruits, 'E1', '=SUMPRODUCT(B2:B4,C2:C4)')).toBe('320')
    expect(calc(fruits, 'E1', '=SUMPRODUCT((B2:B4>15)*C2:C4)')).toBe('11')
    expect(calc(fruits, 'E1', '=SUM(B2:B4*C2:C4)')).toBe('320')
    expect(calc({}, 'E1', '=SUM({1,2;3,4})')).toBe('10')
  })
  it('открытые диапазоны A:A', () => {
    expect(calc(fruits, 'E1', '=SUM(B:B)')).toBe('60')
    expect(calc(fruits, 'E1', '=COUNTA(A:A)')).toBe('4')
  })
})

describe('ошибки и логика', () => {
  it('IFERROR/IFNA/ISERROR ловят ошибки как значения', () => {
    expect(calc({}, 'A1', '=IFERROR(1/0,"нет")')).toBe('нет')
    expect(calc(fruits, 'E1', '=IFNA(VLOOKUP("x",A2:C4,2,0),0)')).toBe('0')
    expect(calc({}, 'A1', '=ISERROR(1/0)')).toBe('TRUE')
    expect(calc({A2: '=1/0'}, 'A1', '=SUM(A2:A3)')).toBe('#DIV/0!')
    expect(calc({}, 'A1', '=ISBLANK(B5)')).toBe('TRUE')
  })
  it('IF ленивый, IFS/SWITCH/CHOOSE', () => {
    expect(calc({B1: '0'}, 'A1', '=IF(B1=0,0,10/B1)')).toBe('0')
    expect(calc({B1: '7'}, 'A1', '=IFS(B1>10,"big",B1>5,"mid",TRUE,"small")')).toBe('mid')
    expect(calc({}, 'A1', '=SWITCH(2,1,"a",2,"b","z")')).toBe('b')
    expect(calc({}, 'A1', '=CHOOSE(3,"a","b","c")')).toBe('c')
  })
  it('пустая ссылка в формуле показывает 0', () => {
    expect(calc({}, 'A1', '=B7')).toBe('0')
  })
})

describe('ссылки на другие листы', () => {
  it('Лист!A1, \'имя с пробелом\'!A1:B2', () => {
    const extra = {'Мой лист': {A1: '5', B2: '7'}}
    expect(calc({}, 'A1', "='Мой лист'!A1*2", extra)).toBe('10')
    expect(calc({}, 'A1', "=SUM('Мой лист'!A1:B2)", extra)).toBe('12')
    expect(calc({}, 'A1', '=Нет!A1', extra)).toBe('#REF!')
  })
})

describe('даты — серийные номера', () => {
  it('ввод даты и арифметика', () => {
    expect(parseDateText('10.01.2024')).toBe(dateToSerial(2024, 1, 10))
    expect(calc({A1: '10.01.2024'}, 'B1', '=A1+30')).toBe(String(dateToSerial(2024, 2, 9)))
    expect(calc({A1: '10.01.2024', A2: '01.03.2024'}, 'B1', '=A2-A1')).toBe('51')
  })
  it('YEAR/MONTH/DAY/EOMONTH/DATEDIF/WEEKDAY', () => {
    expect(calc({A1: '29.02.2024'}, 'B1', '=YEAR(A1)*10000+MONTH(A1)*100+DAY(A1)')).toBe('20240229')
    expect(calc({}, 'B1', '=DAY(EOMONTH(DATE(2024,1,15),1))')).toBe('29')
    expect(calc({}, 'B1', '=DATEDIF(DATE(2020,5,10),DATE(2024,5,9),"Y")')).toBe('3')
    expect(calc({}, 'B1', '=WEEKDAY(DATE(2024,1,1),2)')).toBe('1')
    expect(calc({}, 'B1', '=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7))')).toBe('5')
  })
})

describe('текст', () => {
  it('TEXT/SEARCH/SUBSTITUTE/PROPER', () => {
    setFormatLocale({})
    expect(calc({}, 'A1', '=TEXT(1234.5,"#,##0.00")')).toBe('1,234.50')
    expect(calc({}, 'A1', '=TEXT(DATE(2024,3,5),"dd.mm.yyyy")')).toBe('05.03.2024')
    expect(calc({}, 'A1', '=SEARCH("в*д","Привет, дом")')).toBe('4')
    expect(calc({}, 'A1', '=SUBSTITUTE("a-b-c","-","+",2)')).toBe('a-b+c')
    expect(calc({}, 'A1', '=PROPER("иван петров")')).toBe('Иван Петров')
  })
})

describe('производительность', () => {
  it('цепочка из 3000 формул считается быстро (мемоизация)', () => {
    const cells: Record<string, string> = {A1: '1'}
    for (let r = 2; r <= 3000; r++) cells[`A${r}`] = `=A${r - 1}+1`
    cells.B1 = '=SUM(A1:A3000)'
    const sheets = book({Main: cells})
    const ev = createEvaluator(sheets)
    const t = Date.now()
    // как в таблице: считаем сверху вниз
    for (let r = 0; r < 3000; r++) ev.cell(0, r, 0)
    expect(formatValue(ev.cell(0, 0, 1))).toBe(String(3000 * 3001 / 2))
    expect(Date.now() - t).toBeLessThan(1500)
  })
})

describe('форматы чисел', () => {
  it('числа, проценты, валюта, экспонента', () => {
    setFormatLocale({decimal: ',', group: ' '})
    expect(formatNumber(1234.5, '#,##0.00').text).toBe('1 234,50')
    expect(formatNumber(10.5, '#,##0.00" ₽"').text).toBe('10,50 ₽')
    expect(formatNumber(0.081, '0.0%').text).toBe('8,1%')
    expect(formatNumber(-5, '0.00;[Red]0.00')).toEqual({text: '5,00', color: '#FF0000'})
    expect(formatNumber(-5, '0.00').text).toBe('-5,00')
    expect(formatNumber(12345, '0.00E+00').text).toBe('1,23E+04')
    expect(formatNumber(1234567, '#,##0,"K"').text).toBe('1 235K')
    setFormatLocale({})
    expect(formatNumber(1234.5, '[$$-409]#,##0.00').text).toBe('$1,234.50')
  })
  it('даты и время', () => {
    setFormatLocale({})
    const s = dateToSerial(2024, 3, 5, 14, 7, 9)
    expect(formatNumber(s, 'dd.mm.yyyy hh:mm').text).toBe('05.03.2024 14:07')
    expect(formatNumber(s, 'd mmmm yyyy').text).toBe('5 March 2024')
    expect(formatNumber(s, 'h:mm AM/PM').text).toBe('2:07 PM')
    expect(formatNumber(1.5, '[h]:mm').text).toBe('36:00')
  })
  it('увеличение/уменьшение разрядности и вид формата', () => {
    expect(changeDecimals('0.00', 1)).toBe('0.000')
    expect(changeDecimals('#,##0.0 "₽"', -1)).toBe('#,##0 "₽"')
    expect(changeDecimals('0%', 1)).toBe('0.0%')
    expect(changeDecimals(undefined, 1, 2.5)).toBe('0.00')
    expect(formatKind('#,##0.00 "₽"')).toBe('currency')
    expect(formatKind('dd.mm.yyyy')).toBe('date')
    expect(formatKind('0.0%')).toBe('percent')
  })
})

describe('отображение ячеек', () => {
  it('автоформат результата и выравнивание', () => {
    setFormatLocale({decimal: ',', group: ' ', dateOrder: 'dmy'})
    const sheets = book({Main: {A1: '10.01.2024', A2: '=A1+1', B1: '10.5', B2: '=B1*2', C1: '=TODAY()', D1: "'007", D2: 'привет'}})
    sheets[0].stylesState['0:1'] = {numFmt: '#,##0.00 "₽"'}
    const d = new SheetDisplay(sheets)
    // автоформат предлагается при вводе формулы
    expect(d.formatForFormula('=A1+1', 0)).toBe('dd.mm.yyyy')
    expect(d.formatForFormula('=B1*2', 0)).toBe('#,##0.00 "₽"')
    expect(d.formatForFormula('=TODAY()', 0)).toBe('dd.mm.yyyy')
    expect(d.formatForFormula('=A1-A1', 0)).toBeUndefined()
    expect(d.cell(0, 0, 1).text).toBe('10,50 ₽')
    sheets[0].stylesState['1:1'] = {numFmt: '#,##0.00 "₽"'}
    expect(new SheetDisplay(sheets).cell(0, 1, 1).text).toBe('21,00 ₽')
    expect(d.cell(0, 1, 0).text).toBe(String(dateToSerial(2024, 1, 11)))
    expect(d.cell(0, 0, 3)).toMatchObject({text: '007', align: 'left'})
    expect(d.cell(0, 1, 1).align).toBe('right')
    setFormatLocale({})
  })
})
