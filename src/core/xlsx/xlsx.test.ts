import {describe, expect, it} from 'vitest'
import {readFileSync} from 'node:fs'
import {resolve} from 'node:path'
import {exportXlsxBuffer, sheetToCsv, toExcelFormula} from '@core/xlsx/export'
import {parseSpreadsheetFile, stripXlfn} from '@core/xlsx/import'
import {parseCsv} from '@core/xlsx/csv'
import {applyTint, parseThemeColors, resolveColor} from '@core/xlsx/theme'
import {emptySheet} from '@/redux/initialState'
import type {AppState, SheetState} from '@/redux/types'
import {SheetDisplay} from '@core/format/display'
import {setFormatLocale} from '@core/format/numfmt'

function doc(...sheets: SheetState[]): AppState {
  return {
    title: 'T', openedDate: '', currentText: '', currentStyles: {},
    activeSheet: 0, sheets
  }
}

function sheetWith(data: Record<string, string>, name = 'Данные'): SheetState {
  const s = emptySheet(name)
  s.dataState = data
  return s
}

async function roundtrip(state: AppState) {
  const buf = await exportXlsxBuffer(state)
  return parseSpreadsheetFile(new File([buf], 'book.xlsx'))
}

describe('xlsx: круговой экспорт/импорт', () => {
  it('позиции 1:1, текст, числа, ведущие нули', async () => {
    const res = await roundtrip(doc(sheetWith({'0:0': 'Имя', '1:0': 'Аня', '1:1': '5', '2:2': "'007"})))
    expect(res.sheets[0].dataState).toEqual({'0:0': 'Имя', '1:0': 'Аня', '1:1': '5', '2:2': "'007"})
  })

  it('формулы живые, ; -> ,, ссылки на листы и _xlfn.', async () => {
    const a = sheetWith({'0:0': '2', '1:0': '3', '2:0': '=sum(a1:a2)', '3:0': '=XLOOKUP(3;A1:A2;A1:A2)'}, 'Лист1')
    const b = sheetWith({'0:0': "='Лист1'!A3*10"}, 'Итоги')
    const res = await roundtrip(doc(a, b))
    expect(res.sheets[0].dataState['2:0']).toBe('=SUM(A1:A2)')
    expect(res.sheets[0].dataState['3:0']).toBe('=XLOOKUP(3,A1:A2,A1:A2)')
    expect(res.sheets[1].dataState['0:0']).toBe("='Лист1'!A3*10")
    expect(res.warnings).toEqual([])
  })

  it('даты, проценты и логика типизируются, но выглядят так же', async () => {
    const res = await roundtrip(doc(sheetWith({'0:0': '05.01.2024', '0:1': '15%', '0:2': 'TRUE', '0:3': '14:30'})))
    const s = res.sheets[0]
    expect(s.dataState['0:0']).toBe('05.01.2024')
    expect(s.stylesState['0:0'].numFmt).toBe('dd.mm.yyyy')
    expect(s.dataState['0:1']).toBe('0.15')
    expect(s.stylesState['0:1'].numFmt).toBe('0%')
    expect(s.dataState['0:2']).toBe('TRUE')
    expect(s.dataState['0:3']).toBe('14:30')
  })

  it('все стили переживают круг', async () => {
    const s = sheetWith({'0:0': 'x', '1:1': '1234.5'})
    s.stylesState = {
      '0:0': {
        fontWeight: 'bold', fontStyle: 'italic', textDecoration: 'underline line-through',
        color: '#FF0000', backgroundColor: '#FFFF00', textAlign: 'center', verticalAlign: 'top',
        wrap: true, fontSize: '14pt', fontFamily: 'Arial',
        border: {bottom: {style: 'medium', color: '#0000FF'}, left: {style: 'thin', color: '#000000'}}
      },
      '1:1': {numFmt: '#,##0.00 "₽"'},
      '3:3': {backgroundColor: 'rgb(0, 128, 255)'}
    }
    const res = await roundtrip(doc(s))
    expect(res.sheets[0].stylesState['0:0']).toEqual(s.stylesState['0:0'])
    expect(res.sheets[0].stylesState['1:1']).toEqual({numFmt: '#,##0.00 "₽"'})
    expect(res.sheets[0].stylesState['3:3']).toEqual({backgroundColor: '#0080FF'})
  })

  it('объединения, размеры и закрепление', async () => {
    const s = sheetWith({'0:0': 'Шапка'})
    s.merges = [{r1: 0, c1: 0, r2: 1, c2: 2}]
    s.colState = {'0': 200, '3': 61}
    s.rowState = {'2': 40}
    s.freeze = {rows: 1, cols: 2}
    const res = await roundtrip(doc(s))
    const out = res.sheets[0]
    expect(out.merges).toEqual([{r1: 0, c1: 0, r2: 1, c2: 2}])
    expect(out.dataState).toEqual({'0:0': 'Шапка'})
    expect(out.colState[0]).toBe(200)
    expect(out.colState[3]).toBe(61)
    expect(out.rowState[2]).toBe(40)
    expect(out.freeze).toEqual({rows: 1, cols: 2})
  })

  it('оформление таблиц-объектов вшивается в стили', async () => {
    const s = sheetWith({'0:0': 'A', '1:0': '1'})
    s.tables = [{id: 't', name: 'T', range: {r1: 0, c1: 0, r2: 2, c2: 1}}]
    const res = await roundtrip(doc(s))
    expect(res.sheets[0].stylesState['0:0']).toMatchObject({fontWeight: 'bold', backgroundColor: '#3C74FF', color: '#FFFFFF'})
    expect(res.sheets[0].stylesState['2:1'].border?.bottom?.style).toBe('medium')
  })
})

describe('xlsx: файл, сохранённый настоящим Excel', () => {
  const fixture = resolve(import.meta.dirname, '__fixtures__/excel-made.xlsx')
  const load = () => parseSpreadsheetFile(new File([readFileSync(fixture)], 'excel-made.xlsx'))

  it('значения, формулы (в т.ч. VLOOKUP, IFERROR, SUMIF, shared, другой лист)', async () => {
    const res = await load()
    const [sales, ref] = res.sheets
    expect(res.sheets.map(s => s.name)).toEqual(['Продажи', 'Справка'])
    expect(sales.dataState['2:3']).toBe('=B3*C3')
    expect(sales.dataState['7:3']).toBe('=SUM(D3:D7)')
    expect(sales.dataState['8:3']).toBe('=VLOOKUP("Сливы",A3:D7,4,FALSE)')
    expect(sales.dataState['10:3']).toBe('=IFERROR(1/0,"нет")')
    expect(sales.dataState['11:3']).toBe('=COUNTIF(C3:C7,">5")')
    expect(sales.dataState['12:3']).toBe('=SUMIF(A3:A7,"Груши",D3:D7)')
    expect(ref.dataState['0:0']).toBe('=Продажи!D8*2')
    expect(ref.dataState['1:2']).toBe('=ROW()*2') // shared formula
    expect(ref.dataState['1:0']).toBe("'007")
    expect(ref.dataState['4:1']).toBe('Перенос\nстроки')
    expect(ref.dataState['3:1']).toBe('05.03.2024 14:30')
    expect(res.warnings).toEqual([])
  })

  it('стили: шрифт, тема-заливка, подчёркивание, рамка, перенос, форматы', async () => {
    const [sales, ref] = (await load()).sheets
    expect(sales.stylesState['0:0']).toMatchObject({fontWeight: 'bold', fontSize: '16pt', textAlign: 'center'})
    expect(sales.stylesState['1:0']).toMatchObject({fontWeight: 'bold', color: '#FFFFFF', backgroundColor: '#4F81BD'})
    expect(sales.stylesState['2:0']).toMatchObject({textDecoration: 'underline', color: '#FF0000'})
    expect(sales.stylesState['7:0']).toMatchObject({fontStyle: 'italic', border: {top: {style: 'medium', color: '#000000'}}})
    expect(sales.stylesState['7:3'].backgroundColor).toBe('#FFFF00')
    expect(sales.stylesState['2:1'].numFmt).toBe('#,##0.00" ₽"')
    expect(sales.stylesState['2:5'].numFmt).toBe('0.0%')
    expect(ref.stylesState['4:1']).toMatchObject({wrap: true, verticalAlign: 'top'})
  })

  it('объединение, ширина, высота, закрепление', async () => {
    const [sales] = (await load()).sheets
    expect(sales.merges).toEqual([{r1: 0, c1: 0, r2: 0, c2: 3}])
    expect(sales.colState[0]).toBe(159)
    expect(sales.rowState[0]).toBe(40)
    expect(sales.freeze).toEqual({rows: 2, cols: 0})
  })

  it('показывается как в Excel', async () => {
    setFormatLocale({decimal: ',', group: ' ', dateOrder: 'dmy'})
    const {sheets} = await load()
    const d = new SheetDisplay(sheets)
    expect(d.cell(0, 2, 1).text).toBe('10,50 ₽')
    expect(d.cell(0, 7, 3).text).toBe('525')
    expect(d.cell(0, 2, 5).text).toBe('8,0%')
    expect(d.cell(0, 2, 4).text).toBe('10.01.2024')
    expect(d.cell(0, 8, 3).text).toBe('99')
    expect(d.cell(0, 10, 3).text).toBe('нет')
    expect(d.cell(1, 0, 0).text).toBe('1050')
    expect(d.cell(1, 0, 1).text).toBe('1 234 567,89')
    setFormatLocale({})
  })
})

describe('формулы для файла', () => {
  it('toExcelFormula: ; -> ,, верхний регистр вне строк, имена листов не трогаем', () => {
    expect(toExcelFormula('if(a1>1;"a;b";"c")')).toBe('IF(A1>1,"a;b","c")')
    expect(toExcelFormula("sum('мой лист'!a1:b2)+Лист2!c3")).toBe("SUM('мой лист'!A1:B2)+Лист2!C3")
    expect(toExcelFormula('xlookup(1;a:a;b:b)')).toBe('_xlfn.XLOOKUP(1,A:A,B:B)')
  })
})

describe('цвета тем', () => {
  it('tint и theme-индексы', () => {
    expect(applyTint('4472C4', 0.7999816888943144)).toBe('DAE3F3')
    expect(applyTint('000000', 0.5)).toBe('808080')
    const theme = parseThemeColors(undefined)
    expect(resolveColor({theme: 4}, theme)).toBe('#4472C4')
    expect(resolveColor({argb: 'FF00B050'}, theme)).toBe('#00B050')
    expect(resolveColor({indexed: 64}, theme)).toBeNull()
  })
})

describe('csv', () => {
  it('разделитель ; кавычки и десятичная запятая', () => {
    expect(parseCsv('a;b\n1,5;"x;y"\n"q""w";01')).toEqual([
      ['a', 'b'], ['1.5', 'x;y'], ['q"w', '01']
    ])
  })
  it('экспорт CSV — показанные значения с экранированием', () => {
    const s = sheetWith({'0:0': 'a;b', '0:1': '=1+1', '1:0': 'line\nbreak'})
    expect(sheetToCsv(doc(s), ';')).toBe('"a;b";2\r\n"line\nbreak";')
  })
  it('импорт CSV не превращает "=..." в формулу', async () => {
    const res = await parseSpreadsheetFile(new File(['=1+1;x'], 'a.csv'))
    expect(res.sheets[0].dataState['0:0']).toBe("'=1+1")
  })
})

describe('xlsx: функции Excel туда и обратно', () => {
  it('имена, примечания, проверка, правила, фильтр, скрытые, разлив, графики', async () => {
    const s = sheetWith({
      '0:0': 'Город', '0:1': 'Сумма',
      '1:0': 'Киев', '1:1': '10',
      '2:0': 'Львов', '2:1': '50',
      '3:0': 'Киев', '3:1': '30',
      '0:3': '=SEQUENCE(3)', '0:4': '=SUM(D1#)', '0:5': '=SUM(Суммы)*Ставка', '0:6': '=SORT(B2:B4;1;-1)'
    }, 'Продажи')
    s.comments = {'1:0': 'Столица'}
    s.validations = [
      {id: 'a', range: {r1: 1, c1: 2, r2: 5, c2: 2}, type: 'list', formula1: 'да,нет', prompt: 'да или нет'},
      {id: 'b', range: {r1: 1, c1: 7, r2: 5, c2: 7}, type: 'whole', operator: 'between', formula1: '1', formula2: '=$B$3', errorStyle: 'warning', error: 'мимо'}
    ]
    s.condFormats = [
      {id: 'x', range: {r1: 1, c1: 1, r2: 3, c2: 1}, rule: {type: 'cellIs', operator: 'greaterThan', formula1: '20', style: {backgroundColor: '#FFC7CE', color: '#9C0006'}}},
      {id: 'y', range: {r1: 1, c1: 1, r2: 3, c2: 1}, rule: {type: 'dataBar', color: '#638EC6'}},
      {id: 'z', range: {r1: 1, c1: 0, r2: 3, c2: 0}, rule: {type: 'duplicateValues', style: {fontWeight: 'bold'}}},
      {id: 'w', range: {r1: 1, c1: 1, r2: 3, c2: 1}, rule: {type: 'colorScale', colors: ['#F8696B', '#FFEB84', '#63BE7B']}}
    ]
    s.autoFilter = {range: {r1: 0, c1: 0, r2: 3, c2: 1}, columns: {0: {values: ['Киев']}}}
    s.hiddenRows = {2: true}
    s.hiddenCols = {8: true}
    s.charts = [{id: 'c1', type: 'bar', title: 'Выручка', range: {r1: 0, c1: 0, r2: 3, c2: 1}, x: 500, y: 200}]
    const state = {...doc(s), names: [{name: 'Суммы', ref: 'Продажи!$B$2:$B$4'}, {name: 'Ставка', ref: '2'}]}
    const res = await roundtrip(state)
    const t = res.sheets[0]
    expect(res.names).toEqual([{name: 'Суммы', ref: 'Продажи!$B$2:$B$4'}, {name: 'Ставка', ref: '2'}])
    expect(t.dataState['0:5']).toBe('=SUM(Суммы)*Ставка')
    expect(t.dataState['0:3']).toBe('=SEQUENCE(3)')
    expect(t.dataState['1:3']).toBeUndefined() // кэш разлива не становится данными
    expect(t.dataState['0:4']).toBe('=SUM(D1#)')
    expect(t.dataState['0:6']).toBe('=SORT(B2:B4,1,-1)')
    expect(t.comments).toEqual({'1:0': 'Столица'})
    expect(t.validations!.map(v => [v.type, v.range, v.formula1, v.formula2 ?? null])).toEqual([
      ['list', {r1: 1, c1: 2, r2: 5, c2: 2}, 'да,нет', null],
      ['whole', {r1: 1, c1: 7, r2: 5, c2: 7}, '1', '=$B$3']
    ])
    expect(t.validations![0].prompt).toBe('да или нет')
    expect(t.validations![1].errorStyle).toBe('warning')
    expect(t.condFormats!.map(c => c.rule.type)).toEqual(['cellIs', 'dataBar', 'expression', 'colorScale'])
    expect(t.condFormats![0].rule).toEqual({type: 'cellIs', operator: 'greaterThan', formula1: '20', style: {backgroundColor: '#FFC7CE', color: '#9C0006'}})
    expect(t.autoFilter).toEqual({range: {r1: 0, c1: 0, r2: 3, c2: 1}, columns: {0: {values: ['Киев']}}})
    expect(t.hiddenRows).toEqual({2: true})
    expect(t.hiddenCols).toEqual({8: true})
    expect(t.charts.map(c => [c.type, c.title, c.range])).toEqual([['bar', 'Выручка', {r1: 0, c1: 0, r2: 3, c2: 1}]])
    expect(Math.abs(t.charts[0].x! - 500)).toBeLessThan(3)
    // значения после импорта считаются нашим движком
    const d = new SheetDisplay(res.sheets, undefined, res.names)
    expect([d.cell(0, 1, 3).text, d.cell(0, 0, 4).text, d.cell(0, 0, 5).text, d.cell(0, 1, 6).text]).toEqual(['2', '6', '180', '30'])
  })

  it('графики новых типов и вспомогательная ось, фильтры (первые 10, среднее, даты, цвет), спарклайны, сводная', async () => {
    const s = sheetWith({
      '0:0': 'Месяц', '0:1': 'Выручка', '0:2': 'Маржа', '0:3': 'Дата', '0:4': 'Регион',
      '1:0': 'Янв', '1:1': '100', '1:2': '-5', '1:3': '05.01.2025', '1:4': 'Север',
      '2:0': 'Фев', '2:1': '300', '2:2': '12', '2:3': '10.02.2025', '2:4': 'Юг',
      '3:0': 'Мар', '3:1': '200', '3:2': '8', '3:3': '15.03.2024', '3:4': 'Север'
    }, 'Данные')
    s.stylesState = {'1:3': {numFmt: 'dd.mm.yyyy'}, '2:3': {numFmt: 'dd.mm.yyyy'}, '3:3': {numFmt: 'dd.mm.yyyy'}, '2:0': {backgroundColor: '#FFFF00'}}
    s.charts = [
      {id: 'a', type: 'bar', title: 'Комбо', range: {r1: 0, c1: 0, r2: 3, c2: 2}, x: 600, y: 30, secondary: [1]},
      {id: 'b', type: 'area', title: 'Области', range: {r1: 0, c1: 0, r2: 3, c2: 1}, x: 600, y: 300},
      {id: 'c', type: 'doughnut', title: 'Кольцо', range: {r1: 0, c1: 0, r2: 3, c2: 1}, x: 950, y: 30},
      {id: 'd', type: 'scatter', title: 'Точки', range: {r1: 0, c1: 1, r2: 3, c2: 2}, x: 950, y: 300},
      {id: 'e', type: 'bar', title: 'Накопление', range: {r1: 0, c1: 0, r2: 3, c2: 2}, x: 1300, y: 30, stack: 'stacked'},
      {id: 'f', type: 'hbar', title: 'Линейчатая 100%', range: {r1: 0, c1: 0, r2: 3, c2: 2}, x: 1300, y: 300, stack: 'percent'},
      {id: 'g', type: 'area', title: 'Области накопл.', range: {r1: 0, c1: 0, r2: 3, c2: 2}, x: 1650, y: 30, stack: 'stacked'},
      {id: 'h', type: 'hbar', title: 'Линейчатая', range: {r1: 0, c1: 0, r2: 3, c2: 1}, x: 1650, y: 300}
    ]
    s.autoFilter = {range: {r1: 0, c1: 0, r2: 3, c2: 4}, columns: {
      0: {color: {kind: 'fill', color: '#FFFF00'}},
      1: {top10: {top: true, percent: false, count: 2}},
      2: {dynamic: 'aboveAverage'},
      3: {dates: [{y: 2025}, {y: 2024, m: 3, d: 15}]},
      4: {values: ['Юг']}
    }}
    s.sparklines = [{id: 'sp', type: 'column', location: {r1: 1, c1: 6, r2: 3, c2: 6}, source: {range: {r1: 1, c1: 1, r2: 3, c2: 2}}, color: '#4472C4', negativeColor: '#D00000', highLow: true}]
    const pv = sheetWith({}, 'Сводная')
    const pivot = {
      id: 'p1', name: 'Сводная1', source: {sheet: 'Данные', range: {r1: 0, c1: 0, r2: 3, c2: 4}}, at: {r: 2, c: 0},
      rows: [4], cols: [], values: [{field: 1, agg: 'sum' as const}, {field: 2, agg: 'average' as const}],
      area: {r1: 2, c1: 0, r2: 6, c2: 2}
    }
    pv.pivots = [pivot]
    pv.dataState = {'2:1': 'Значения', '3:0': 'Регион', '3:1': 'Сумма по полю Выручка', '3:2': 'Среднее по полю Маржа', '4:0': 'Север', '4:1': '300', '4:2': '1.5', '5:0': 'Юг', '5:1': '300', '5:2': '12', '6:0': 'Общий итог', '6:1': '600', '6:2': '5'}
    const buf = await exportXlsxBuffer(doc(s, pv))
    if (process.env.DUMP_XLSX2) {
      const {writeFileSync} = await import('node:fs')
      writeFileSync(process.env.DUMP_XLSX2, new Uint8Array(buf))
    }
    const res = await parseSpreadsheetFile(new File([buf], 'book.xlsx'))
    const t = res.sheets[0]
    expect(t.charts.map(c => [c.type, c.secondary ?? null, c.stack ?? null])).toEqual([
      ['bar', [1], null], ['area', null, null], ['doughnut', null, null], ['scatter', null, null],
      ['bar', null, 'stacked'], ['hbar', null, 'percent'], ['area', null, 'stacked'], ['hbar', null, null]
    ])
    expect(t.autoFilter!.columns).toEqual(s.autoFilter.columns)
    expect(t.sparklines).toEqual([{...s.sparklines[0], id: 'spk0'}])
    const {names, ...p} = res.sheets[1].pivots![0]
    expect({...p, id: 'p1'}).toEqual(pivot)
    expect(names!.fields).toEqual(['Месяц', 'Выручка', 'Маржа', 'Дата', 'Регион'])
    expect(res.sheets[1].dataState['6:1']).toBe('600')
  })

  it('сводная: группы дат, фильтр отчёта, доли, два поля столбцов — живой в файл и обратно', async () => {
    const s = sheetWith({
      '0:0': 'Регион', '0:1': 'Товар', '0:2': 'Размер', '0:3': 'Дата', '0:4': 'Сумма',
      '1:0': 'Север', '1:1': 'Чай', '1:2': 'S', '1:3': '45672', '1:4': '30',
      '2:0': 'Юг', '2:1': 'Кофе', '2:2': 'L', '2:3': '45698', '2:4': '50',
      '3:0': 'Север', '3:1': 'Кофе', '3:2': 'S', '3:3': '46027', '3:4': '25'
    }, 'Данные')
    for (let r = 1; r <= 3; r++) s.stylesState[`${r}:3`] = {numFmt: 'dd.mm.yyyy'}
    const pv = sheetWith({}, 'Сводная')
    const names = {
      fields: ['Регион', 'Товар', 'Размер', 'Дата', 'Сумма', 'Годы (Дата)', 'Месяцы (Дата)'],
      captions: ['Сумма по полю Сумма', 'Сумма по полю Сумма2'],
      items: {5: ['2025', '2026'], 6: ['янв', 'фев', 'мар', 'апр', 'май', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек']}
    }
    const pivot = {
      id: 'p2', name: 'Сводная2', source: {sheet: 'Данные', range: {r1: 0, c1: 0, r2: 3, c2: 4}}, at: {r: 0, c: 0},
      rows: [5, 6], cols: [1, 2],
      values: [{field: 4, agg: 'sum' as const}, {field: 4, agg: 'sum' as const, show: 'total' as const}],
      filters: [{field: 0, values: ['Север']}],
      groups: [{field: 3, by: 'years' as const}, {field: 3, by: 'months' as const}],
      area: {r1: 0, c1: 0, r2: 12, c2: 15}, names
    }
    pv.pivots = [pivot]
    pv.dataState = {'0:0': 'Регион', '0:1': 'Север'}
    const buf = await exportXlsxBuffer(doc(s, pv))
    if (process.env.DUMP_XLSX3) {
      const {writeFileSync} = await import('node:fs')
      writeFileSync(process.env.DUMP_XLSX3, new Uint8Array(buf))
    }
    const res = await parseSpreadsheetFile(new File([buf], 'book.xlsx'))
    const p = res.sheets[1].pivots![0]
    // в кэше группы идут от мелкой единицы к крупной (как у Excel): месяцы, затем годы
    expect(p.groups).toEqual([{field: 3, by: 'months'}, {field: 3, by: 'years'}])
    expect(p.rows).toEqual([6, 5])
    expect(p.cols).toEqual([1, 2])
    expect(p.values).toEqual(pivot.values)
    expect(p.filters).toEqual([{field: 0, values: ['Север']}])
    expect(p.at).toEqual({r: 0, c: 0})
    expect(p.names!.fields).toEqual(['Регион', 'Товар', 'Размер', 'Дата', 'Сумма', 'Месяцы (Дата)', 'Годы (Дата)'])
    expect(p.names!.items[5]).toEqual(names.items[6])
    expect(p.names!.captions).toEqual(names.captions)
  })

  it('значки, отрицательные гистограммы, условия фильтра, LET/LAMBDA и именованная лямбда', async () => {
    const s = sheetWith({
      '0:0': 'Товар', '0:1': 'Δ',
      '1:0': 'Кофе', '1:1': '-20',
      '2:0': 'Чай', '2:1': '50',
      '3:0': 'Какао', '3:1': '120',
      '0:3': '=LET(x;B2:B4;f;LAMBDA(v;v*2);f(SUM(x)))', '0:4': '=МаксДва(5;9)', '0:5': '=LEN(A2:A4)'
    }, 'Лист1')
    s.condFormats = [
      {id: 'i', range: {r1: 1, c1: 1, r2: 3, c2: 1}, rule: {type: 'iconSet', set: '3Arrows', thresholds: [0, 100], kind: 'number', showValue: false}},
      {id: 'b', range: {r1: 1, c1: 1, r2: 3, c2: 1}, rule: {type: 'dataBar', color: '#638EC6', negativeColor: '#FF0000'}},
      {id: 'q', range: {r1: 1, c1: 2, r2: 3, c2: 2}, rule: {type: 'iconSet', set: '5Rating', reverse: true}}
    ]
    s.autoFilter = {range: {r1: 0, c1: 0, r2: 3, c2: 1}, columns: {
      0: {custom: {and: false, items: [{op: 'beginsWith', value: 'Ко'}, {op: 'contains', value: 'ка'}]}},
      1: {custom: {and: true, items: [{op: 'greaterThan', value: '0'}, {op: 'lessThanOrEqual', value: '100'}]}}
    }}
    const state = {...doc(s), names: [{name: 'МаксДва', ref: 'LAMBDA(a;b;MAX(a;b)*2)'}]}
    const buf = await exportXlsxBuffer(state)
    if (process.env.DUMP_XLSX) {
      const {writeFileSync} = await import('node:fs')
      writeFileSync(process.env.DUMP_XLSX, new Uint8Array(buf))
    }
    const res = await parseSpreadsheetFile(new File([buf], 'book.xlsx'))
    const t = res.sheets[0]
    expect(t.condFormats!.map(c => c.rule)).toEqual([
      {type: 'iconSet', set: '3Arrows', thresholds: [0, 100], kind: 'number', showValue: false},
      {type: 'dataBar', color: '#638EC6', negativeColor: '#FF0000'},
      {type: 'iconSet', set: '5Rating', thresholds: [20, 40, 60, 80], kind: 'percent', reverse: true}
    ])
    expect(t.autoFilter!.columns).toEqual(s.autoFilter.columns)
    expect(t.dataState['0:3']).toBe('=LET(x,B2:B4,f,LAMBDA(v,v*2),f(SUM(x)))')
    expect(res.names).toEqual([{name: 'МаксДва', ref: 'LAMBDA(a,b,MAX(a,b)*2)'}])
    const d = new SheetDisplay(res.sheets, undefined, res.names)
    expect([d.cell(0, 0, 3).text, d.cell(0, 0, 4).text, d.cell(0, 2, 5).text]).toEqual(['300', '18', '5'])
  })

  it('формулы с A1# и @ пишутся в файловом виде', () => {
    expect(toExcelFormula('SUM(D1#)+Лист2!A1#')).toBe('SUM(_xlfn.ANCHORARRAY(D1))+_xlfn.ANCHORARRAY(Лист2!A1)')
    expect(toExcelFormula('@A1:A5')).toBe('A1:A5')
    expect(toExcelFormula('@(A1:A3*2)')).toBe('A1:A3*2')
    expect(toExcelFormula('SUM(@A1:A3)')).toBe('SUM(_xlfn.SINGLE(A1:A3))')
    expect(toExcelFormula('FILTER(A1:A3;A1:A3>1)')).toBe('_xlfn._xlws.FILTER(A1:A3,A1:A3>1)')
  })

  it('LET/LAMBDA: параметры с _xlpm., обратно без префиксов', () => {
    const file = toExcelFormula('LET(x;A1*2;f;LAMBDA(v;v+x);f(3)+Ставка)')
    expect(file).toBe('_xlfn.LET(_xlpm.x,A1*2,_xlpm.f,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+_xlpm.x),_xlpm.f(3)+Ставка)')
    expect(stripXlfn(file)).toBe('LET(x,A1*2,f,LAMBDA(v,v+x),f(3)+Ставка)')
    expect(toExcelFormula('SUM({1;2;3})+INDEX({1,2;3,4};2;1)')).toBe('SUM({1;2;3})+INDEX({1,2;3,4},2,1)')
    expect(toExcelFormula('MAP(A1:A3;LAMBDA(a;a*2))')).toBe('_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.a,_xlpm.a*2))')
  })
})
