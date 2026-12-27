import './support/own-temporary-folder'
import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, unzipSync } from 'fflate'
import XlsxTools, {
    ConditionalFormat, ConditionalOperator, ConditionalValue, convertToBuffer, createXlsxWriter, csvToXlsx, jsonToXlsx, openTemplate, openWorkbook,
    WorkbookLimitError, xlsToXlsx, XlsxWriter, XlsxWriterOptions, richText
} from '../index'
import { collect } from './support/build-template'
import { cpuTimed } from './support/cpu-time'
import { decryptFile } from './support/decrypt-encrypted'
import { colorPng } from './support/real-image'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-formats-'))
after(() => fs.rmSync(workFolder, { recursive: true, force: true }))

const RED = { backgroundColor: '#ff0000' }

async function written(options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<void>): Promise<Buffer> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, options)
    await run(writer)
    await writer.end()
    return sink.buffer()
}

function numberRows(count: number): { cells: { value: number }[] }[] {
    const rows = []
    for (let index = 0; index < count; index++) rows.push({ cells: [{ value: index }, { value: index * 2 }] })
    return rows
}

function withRows(formats: readonly ConditionalFormat[], count = 3, options: XlsxWriterOptions = {}): Promise<Buffer> {
    return written({ ...options, conditionalFormats: formats }, writer => writer.writeRows(numberRows(count)))
}

function part(file: Buffer, name: string): string {
    return strFromU8(unzipSync(file)[name])
}

function sheetXml(file: Buffer, sheet = 1): string {
    return part(file, `xl/worksheets/sheet${sheet}.xml`)
}

function formatElements(file: Buffer, sheet = 1): string[] {
    return sheetXml(file, sheet).match(/<conditionalFormatting [^]*?<\/conditionalFormatting>/g) ?? []
}

function differentialFormats(file: Buffer): string[] {
    return /<dxfs count="\d+">(.*)<\/dxfs>/s.exec(part(file, 'xl/styles.xml'))?.[1].match(/<dxf>.*?<\/dxf>/g) ?? []
}

function formulas(file: Buffer): string[] {
    return [...sheetXml(file).matchAll(/<formula>([^<]*)<\/formula>/g)].map(match => match[1])
}

function cellRule(value: ConditionalValue, range: string | string[] = 'A1:A3'): ConditionalFormat {
    return { type: 'cellValue', range, operator: 'equal', value, style: RED }
}

const SCALE: ConditionalFormat = { type: 'colorScale', range: 'A1:A3', min: { color: '#f8696b' }, max: { color: '#63be7b' } }

test('the three types give the XML of the design, and the priority is the place in the list', async () => {
    const file = await withRows([
        { type: 'cellValue', range: 'C2:C', operator: 'greaterThan', value: 1000, style: { color: '#9c0006', backgroundColor: '#ffc7ce', fontWeight: 'bold' } },
        { type: 'colorScale', range: 'D2:D', min: { color: '#f8696b' }, mid: { type: 'percentile', value: 50, color: '#ffeb84' }, max: { color: '#63be7b' } },
        { type: 'dataBar', range: 'E2:E', color: '#638ec6' }
    ], 900)
    assert.deepEqual(formatElements(file), [
        '<conditionalFormatting sqref="C2:C900"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1000</formula></cfRule></conditionalFormatting>',
        '<conditionalFormatting sqref="D2:D900"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>',
        '<conditionalFormatting sqref="E2:E900"><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>'
    ])
    assert.deepEqual(differentialFormats(file), ['<dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'])
    assert.match(part(file, 'xl/styles.xml'), /<\/cellStyles><dxfs count="1">.*<\/dxfs><\/styleSheet>$/)
})

test('each operator with each kind of value', async () => {
    const operators: ConditionalOperator[] = ['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween']
    const values: [ConditionalValue, string][] = [
        [5, '5'], [-1.5, '-1.5'], [-0, '0'], [1e21, '1e+21'], [true, 'TRUE'], [false, 'FALSE'], ['a', '&quot;a&quot;'], ['', '&quot;&quot;'],
        [new Date(2026, 0, 1), '46023'], [{ formula: '$H$1' }, '$H$1'], [{ formula: ' =$H$1+1 ' }, '$H$1+1'], [{ formula: '==1' }, '=1']
    ]
    const formats: ConditionalFormat[] = []
    const expected: string[] = []
    for (const operator of operators) {
        for (const [value, text] of values) {
            const two = operator === 'between' || operator === 'notBetween'
            formats.push({ type: 'cellValue', range: 'A1:A3', operator, value, ...(two ? { value2: value } : {}), style: RED })
            expected.push(`operator="${operator}">${`<formula>${text}</formula>`.repeat(two ? 2 : 1)}</cfRule>`)
        }
    }
    const elements = formatElements(await withRows(formats))
    assert.equal(elements.length, expected.length)
    for (let index = 0; index < expected.length; index++) assert.ok(elements[index].includes(expected[index]), elements[index])
})

test('a Date uses the dateTimeZone of the writer, also in a point and on a second sheet', async () => {
    const utc = new Date(Date.UTC(2026, 0, 1, 12))
    const local = new Date(2026, 0, 1, 12)
    for (const [dateTimeZone, date] of [['utc', utc], ['local', local]] as const) {
        const formats: ConditionalFormat[] = [cellRule(date), { type: 'colorScale', range: 'A1:A3', min: { type: 'num', value: date, color: '#fff' }, max: { color: '#000' } }]
        const file = await written({ dateTimeZone }, async writer => {
            await writer.writeRows(numberRows(1))
            await writer.addSheet('two', { conditionalFormats: formats })
            await writer.writeRows(numberRows(3))
        })
        assert.match(sheetXml(file, 2), /<formula>46023\.5<\/formula>/)
        assert.match(sheetXml(file, 2), /<cfvo type="num" val="46023\.5"\/>/)
        assert.match(sheetXml(await withRows(formats, 3, { dateTimeZone })), /<formula>46023\.5<\/formula>/)
    }
})

test('quotes, markup, control characters and _x0001_ forms in texts and formulas', async () => {
    const file = await withRows([
        cellRule('say "x" & <y>'),
        cellRule('a\u0001b\ud800c\tn\nl'),
        cellRule('_x0001_ _x0041_'),
        cellRule({ formula: 'IF(A1="<&>",1,"_x0001_")\u0002' }),
        { type: 'colorScale', range: 'A1:A3', min: { type: 'formula', value: { formula: '=LEN("a<b&c")' }, color: '#fff' }, max: { color: '#000' } }
    ])
    assert.deepEqual(formulas(file), [
        '&quot;say &quot;&quot;x&quot;&quot; &amp; &lt;y&gt;&quot;',
        '&quot;abc\tn\nl&quot;',
        '&quot;_x005F_x0001_ _x005F_x0041_&quot;',
        'IF(A1=&quot;&lt;&amp;&gt;&quot;,1,&quot;_x005F_x0001_&quot;)'
    ])
    assert.match(sheetXml(file), /<cfvo type="formula" val="LEN\(&quot;a&lt;b&amp;c&quot;\)"\/>/)
})

test('styles: each setting, false values, color forms, and equal styles share one dxf', async () => {
    const rule = (style: object): ConditionalFormat => ({ type: 'cellValue', range: 'A1:A3', operator: 'equal', value: 1, style })
    const file = await withRows([
        rule({ fontWeight: 'bold', italic: true, strike: true, underline: true, color: 'f00', backgroundColor: '80ff0000' }),
        rule({ fontWeight: 'normal', italic: false, strike: false, underline: false }),
        rule({ backgroundColor: '#FF0000' }),
        rule({ backgroundColor: 'f00' }),
        rule({ italic: true, color: undefined })
    ])
    assert.deepEqual(differentialFormats(file), [
        '<dxf><font><b/><i/><strike/><u/><color rgb="FFFF0000"/></font><fill><patternFill><bgColor rgb="80FF0000"/></patternFill></fill></dxf>',
        '<dxf><font><b val="0"/><i val="0"/><strike val="0"/><u val="none"/></font></dxf>',
        '<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>',
        '<dxf><font><i/></font></dxf>'
    ])
    assert.deepEqual(formatElements(file).map(element => /dxfId="(\d+)"/.exec(element)?.[1]), ['0', '1', '2', '2', '3'])
})

test('stopIfTrue and the points of a scale', async () => {
    const file = await withRows([
        { type: 'cellValue', range: 'A1:A3', operator: 'equal', value: 1, style: RED, stopIfTrue: true },
        { type: 'cellValue', range: 'A1:A3', operator: 'equal', value: 1, style: RED, stopIfTrue: false },
        { type: 'colorScale', range: 'A1:A3', min: { type: 'num', value: -3, color: '#fff' }, mid: { type: 'percent', value: 150, color: '#888' }, max: { type: 'formula', value: { formula: '$B$1' }, color: '#000' } },
        { type: 'colorScale', range: 'A1:A3', min: { type: 'min', color: '#fff' }, mid: { type: 'num', value: 0, color: '#888' }, max: { type: 'percentile', value: 100, color: '#000' } }
    ])
    const [stop, plain, first, second] = formatElements(file)
    assert.match(stop, /priority="1" stopIfTrue="1" operator="equal"/)
    assert.doesNotMatch(plain, /stopIfTrue/)
    assert.match(first, /<cfvo type="num" val="-3"\/><cfvo type="percent" val="150"\/><cfvo type="formula" val="\$B\$1"\/>/)
    assert.match(second, /<cfvo type="min"\/><cfvo type="num" val="0"\/><cfvo type="percentile" val="100"\/>/)
})

test('open ranges end at the last row, and a range that starts below it is left out', async () => {
    const formats: ConditionalFormat[] = [
        cellRule(1, 'A1:B'),
        cellRule(1, 'A2:A'),
        cellRule(1, ['c5:d', 'A2:A', 'F1:F9', 'XFD1048576:XFD1048576']),
        { ...SCALE, range: 'B7:B' }
    ]
    const sequences = async (count: number) => [...sheetXml(await withRows(formats, count)).matchAll(/<conditionalFormatting sqref="([^"]*)"><cfRule [^>]*priority="(\d+)"/g)]
        .map(match => `${match[2]}:${match[1]}`)
    assert.deepEqual(await sequences(0), ['3:F1:F9 XFD1048576:XFD1048576'])
    assert.deepEqual(await sequences(1), ['1:A1:B1', '3:F1:F9 XFD1048576:XFD1048576'])
    assert.deepEqual(await sequences(5), ['1:A1:B5', '2:A2:A5', '3:C5:D5 A2:A5 F1:F9 XFD1048576:XFD1048576'])
    assert.deepEqual(await sequences(7), ['1:A1:B7', '2:A2:A7', '3:C5:D7 A2:A7 F1:F9 XFD1048576:XFD1048576', '4:B7:B7'])
    const empty = await withRows([cellRule(1, 'A1:A')], 0)
    assert.deepEqual(formatElements(empty), [])
    assert.doesNotMatch(part(empty, 'xl/styles.xml'), /dxf/)
    const skipped = await written({ conditionalFormats: [cellRule(1, 'A1:A')] }, writer => writer.writeRows([{ cells: [{ value: 1 }], skipRows: 4 }]))
    assert.match(sheetXml(skipped), /sqref="A1:A5"/)
})

test('a workbook without rules has no dxfs and the same parts as before', async () => {
    const plain = await written({}, writer => writer.writeRows(numberRows(3)))
    for (const conditionalFormats of [undefined, []]) {
        assert.deepEqual(unzipSync(await withRows(conditionalFormats as never)), unzipSync(plain))
    }
    assert.doesNotMatch(part(plain, 'xl/styles.xml'), /dxf/)
    assert.doesNotMatch(sheetXml(plain), /conditionalFormatting/)
})

test('the element stands after mergeCells and before dataValidations, with protection, autoFilter, a link and a drawing', async () => {
    const file = await written({ protection: true, autoFilter: true, conditionalFormats: [cellRule(1), SCALE] }, async writer => {
        await writer.writeHeader([{ cells: [{ value: 'a' }, { value: 'b', list: ['x'] }] }])
        await writer.writeRows([{ cells: [{ value: 1, colspan: 2 }] }, { cells: [{ value: 'site', link: 'https://example.com' }] }])
        await writer.addImage(colorPng(10, 10, 1), { cell: 'D1' })
    })
    const names = [...sheetXml(file).matchAll(/<(sheetData|sheetProtection|autoFilter|mergeCells|conditionalFormatting|dataValidations|pageMargins|drawing)[ >\/]/g)].map(match => match[1])
    assert.deepEqual(names, ['sheetData', 'sheetProtection', 'autoFilter', 'mergeCells', 'conditionalFormatting', 'conditionalFormatting', 'dataValidations', 'pageMargins', 'drawing'])
})

test('a file with a password holds the same rules', async () => {
    const formats = [cellRule('secret'), SCALE]
    const plain = await withRows(formats)
    const inner = decryptFile(await withRows(formats, 3, { password: 'pass' }), 'pass').plain
    assert.equal(sheetXml(inner), sheetXml(plain))
    assert.equal(part(inner, 'xl/styles.xml'), part(plain, 'xl/styles.xml'))
})

test('addSheet: the first sheet takes the rules of the writer, a later sheet only its own', async () => {
    const file = await written({ conditionalFormats: [cellRule(1)] }, async writer => {
        await writer.addSheet('one')
        await writer.writeRows(numberRows(3))
        await writer.addSheet('two')
        await writer.writeRows(numberRows(3))
        await writer.addSheet('three', { conditionalFormats: [SCALE] })
        await writer.writeRows(numberRows(3))
    })
    assert.deepEqual([1, 2, 3].map(sheet => formatElements(file, sheet).length), [1, 0, 1])
    const removed = await written({ conditionalFormats: [cellRule(1)] }, async writer => {
        await writer.addSheet('one', { conditionalFormats: [] })
        await writer.writeRows(numberRows(3))
    })
    assert.equal(formatElements(removed).length, 0)
})

test('a later change of the options by the caller has no effect', async () => {
    const range = ['A1:A']
    const style = { backgroundColor: '#ff0000' }
    const scalePoint = { color: '#ffffff' }
    const value = new Date(2026, 0, 1)
    const formula = { formula: '$H$1' }
    const rule = { type: 'cellValue' as const, range, operator: 'between' as ConditionalOperator, value, value2: formula, style }
    const scale = { type: 'colorScale' as const, range: 'A1:A', min: scalePoint, max: { color: '#000000' } }
    const conditionalFormats: ConditionalFormat[] = [rule, scale]
    const file = await written({ conditionalFormats }, async writer => {
        range.push('B1:B')
        style.backgroundColor = 'no color'
        scalePoint.color = 'no color'
        value.setFullYear(1800)
        formula.formula = ''
        rule.operator = 'lessThan'
        conditionalFormats.push(cellRule(2))
        await writer.writeRows(numberRows(3))
    })
    assert.equal(formatElements(file).length, 2)
    assert.match(sheetXml(file), /sqref="A1:A3".*operator="between"><formula>46023<\/formula><formula>\$H\$1<\/formula>/)
    assert.deepEqual(differentialFormats(file), ['<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>'])
})

const base = { type: 'cellValue', range: 'A1:A3', operator: 'equal', value: 1, style: RED }
const scale = { type: 'colorScale', range: 'A1:A3', min: { color: '#fff' }, max: { color: '#000' } }
const bar = { type: 'dataBar', range: 'A1:A3', color: '#fff' }

const BAD_RULES: [unknown, RegExp][] = [
    [null, /Conditional format 2 must be an object/],
    [[], /must be an object/],
    [{ ...base, type: 'iconSet' }, /type must be one of "cellValue", "colorScale", "dataBar"/],
    [{ ...base, type: undefined }, /type must be one of/],
    [{ ...base, priority: 1 }, /a "cellValue" rule has no setting "priority"\. It has "type", "range", "operator", "value", "value2", "style", "stopIfTrue"/],
    [{ ...scale, stopIfTrue: true }, /a "colorScale" rule has no setting "stopIfTrue"\. It has "type", "range", "min", "mid", "max"/],
    [{ ...bar, min: {} }, /a "dataBar" rule has no setting "min"\. It has "type", "range", "color"/],
    [{ ...base, operator: 'contains' }, /operator must be one of "lessThan", .*"notBetween"/],
    [{ ...base, range: undefined }, /the range is not valid/],
    [{ ...base, range: 'A1' }, /the range "A1" is not valid/],
    [{ ...base, range: 'A:A' }, /not valid/],
    [{ ...base, range: 'A0:A3' }, /not valid/],
    [{ ...base, range: 'B1:A3' }, /not valid/],
    [{ ...base, range: 'A3:A1' }, /not valid/],
    [{ ...base, range: 'A1:XFE3' }, /not valid/],
    [{ ...base, range: 'A1:A1048577' }, /not valid/],
    [{ ...base, range: 'A1048577:A' }, /not valid/],
    [{ ...base, range: '$A$1:$A$3' }, /not valid/],
    [{ ...base, range: [] }, /range must have 1 to 64 ranges/],
    [{ ...base, range: ['A1:A3', 'x'] }, /the range "x" is not valid/],
    [{ ...base, value: NaN }, /value must be a finite number/],
    [{ ...base, value: Infinity }, /value must be a finite number/],
    [{ ...base, value: -Infinity }, /value must be a finite number/],
    [{ ...base, value: undefined }, /value must be a number, a text, a boolean, a Date or \{ formula \}/],
    [{ ...base, value: null }, /value must be a number/],
    [{ ...base, value: new Date(NaN) }, /value must be a date from 1900-03-01/],
    [{ ...base, value: new Date(1899, 0, 1) }, /value must be a date/],
    [{ ...base, value: { formula: 5 } }, /value\.formula must be a text/],
    [{ ...base, value: { formula: '  = ' } }, /value\.formula is empty/],
    [{ ...base, value: { formula: '\u0001' } }, /value\.formula is empty/],
    [{ ...base, value: { formula: 'A1', result: 1 } }, /value has no setting "result"/],
    [{ ...base, value: richText([{ text: 'a' }]) }, /value must be a number, a text, a boolean, a Date or \{ formula \}/],
    [{ ...base, value: { text: 'a' } }, /value must be a number, a text, a boolean, a Date or \{ formula \}/],
    [{ ...scale, min: { type: 'formula', value: { text: 'a' }, color: '#fff' } }, /min\.value must be \{ formula \}/],
    [{ ...base, operator: 'between' }, /value2 must be a number/],
    [{ ...base, value2: 2 }, /only "between" and "notBetween" have value2/],
    [{ ...base, style: undefined }, /style must be an object with one of "color"/],
    [{ ...base, style: {} }, /style needs one of/],
    [{ ...base, style: { color: undefined } }, /style needs one of/],
    [{ ...base, style: { fontSize: 12 } }, /style has no setting "fontSize"/],
    [{ ...base, style: { color: 'red' } }, /style\.color must be a hex color/],
    [{ ...base, style: { color: '' } }, /hex color/],
    [{ ...base, style: { backgroundColor: 'none' } }, /style\.backgroundColor must be a hex color/],
    [{ ...base, style: { backgroundColor: '#ff00' } }, /hex color/],
    [{ ...base, style: { fontWeight: 'bolder' } }, /style\.fontWeight must be "normal" or "bold"/],
    [{ ...base, style: { italic: 1 } }, /style\.italic must be true or false/],
    [{ ...base, stopIfTrue: 'yes' }, /stopIfTrue must be true or false/],
    [{ ...scale, min: undefined }, /min must be an object with a color/],
    [{ ...scale, max: undefined }, /max must be an object with a color/],
    [{ ...scale, mid: { color: '#fff' } }, /mid\.type must be one of "num", "percent", "percentile", "formula"/],
    [{ ...scale, mid: { type: 'min', color: '#fff' } }, /mid\.type must be one of/],
    [{ ...scale, min: { type: 'max', color: '#fff' } }, /min\.type must be one of "num", "percent", "percentile", "formula", "min"/],
    [{ ...scale, max: { type: 'min', color: '#fff' } }, /max\.type must be one of "num", "percent", "percentile", "formula", "max"/],
    [{ ...scale, min: { color: 'blue' } }, /min\.color must be a hex color/],
    [{ ...scale, min: {} }, /min\.color must be a hex color/],
    [{ ...scale, min: { color: '#fff', val: 1 } }, /min has no setting "val"\. It has "type", "value", "color"/],
    [{ ...scale, min: { color: '#fff', value: 1 } }, /the type "min" has no value/],
    [{ ...scale, min: { type: 'num', color: '#fff' } }, /min\.value must be a finite number/],
    [{ ...scale, min: { type: 'num', value: NaN, color: '#fff' } }, /min\.value must be a finite number/],
    [{ ...scale, min: { type: 'num', value: '1', color: '#fff' } }, /min\.value must be a finite number/],
    [{ ...scale, min: { type: 'percent', value: new Date(), color: '#fff' } }, /min\.value must be a finite number/],
    [{ ...scale, min: { type: 'percent', value: Infinity, color: '#fff' } }, /min\.value must be a finite number/],
    [{ ...scale, min: { type: 'percentile', value: 100.5, color: '#fff' } }, /min\.value must be a number from 0 to 100/],
    [{ ...scale, min: { type: 'percentile', value: -1, color: '#fff' } }, /from 0 to 100/],
    [{ ...scale, min: { type: 'formula', value: '$A$1', color: '#fff' } }, /min\.value must be \{ formula \}/],
    [{ ...bar, color: undefined }, /color must be a hex color/]
]

test('a bad rule is an Error with the number of the rule, at once and before the output opens', () => {
    for (const [rule, message] of BAD_RULES) {
        const file = path.join(workFolder, 'bad.xlsx')
        assert.throws(() => createXlsxWriter(file, { conditionalFormats: [base, rule] as never }), (error: Error) => {
            assert.equal(error.constructor, Error)
            assert.match(error.message, /Conditional format 2/)
            assert.match(error.message, message)
            return true
        })
        assert.equal(fs.existsSync(file), false)
    }
    assert.throws(() => createXlsxWriter(collect().stream, { conditionalFormats: {} as never }), /conditionalFormats must be an array/)
    assert.throws(() => createXlsxWriter(collect().stream, { conditionalFormats: null as never }), /conditionalFormats must be an array/)
    assert.deepEqual(fs.readdirSync(workFolder).filter(name => name.includes('bad')), [])
})

test('a cell value rule refuses a number that Excel cannot open, and a point of a scale takes it', async () => {
    for (const value of [1e308, -1e308, Number.MAX_VALUE, 1e-310, -1e-310, 5e-324]) {
        assert.throws(() => check(cellRule(value)), /^Error: Conditional format 1: value is outside the number range of Excel/)
        assert.throws(
            () => check({ type: 'cellValue', range: 'A1:A3', operator: 'between', value: 0, value2: value, style: RED }),
            /^Error: Conditional format 1: value2 is outside the number range of Excel/
        )
    }
    const accepted = [0, 9.999999999999999e307, -9.999999999999999e307, 2.2250738585072014e-308, -2.2250738585072014e-308]
    assert.deepEqual(formulas(await withRows(accepted.map(value => cellRule(value)))), accepted.map(String))
    const scale = await withRows([{
        type: 'colorScale', range: 'A1:A3', min: { type: 'num', value: 5e-324, color: '#f8696b' }, max: { type: 'num', value: Number.MAX_VALUE, color: '#63be7b' }
    }])
    assert.match(sheetXml(scale), /val="5e-324".*val="1.7976931348623157e\+308"/)
})

test('addSheet and the conversions fail before the first row of the sheet, and an old file stays', async () => {
    const wrong = [{ ...base, type: 'x' }] as never
    const file = path.join(workFolder, 'old.xlsx')
    fs.writeFileSync(file, 'old')
    const writer = createXlsxWriter(file)
    await writer.writeRows(numberRows(2))
    await assert.rejects(writer.addSheet('two', { conditionalFormats: wrong }), /Conditional format 1: type/)
    assert.equal(fs.readFileSync(file, 'utf8'), 'old')

    const source = await withRows([])
    await assert.rejects(csvToXlsx(Buffer.from('a\n1\n'), file, { conditionalFormats: wrong }), /Conditional format 1: type/)
    await assert.rejects(jsonToXlsx(Buffer.from('[{"a":1}]'), file, { conditionalFormats: wrong }), /Conditional format 1: type/)
    await assert.rejects(xlsToXlsx(source, file, { conditionalFormats: wrong }), /Conditional format 1: type/)
    assert.equal(fs.readFileSync(file, 'utf8'), 'old')
    assert.deepEqual(fs.readdirSync(workFolder).filter(name => name.startsWith('old') || name.startsWith('.old')), ['old.xlsx'])
})

function assertsLimit(build: (size: number) => unknown, limit: number, message: RegExp): void {
    build(limit - 1)
    build(limit)
    assert.throws(() => build(limit + 1), message)
}

function check(...conditionalFormats: unknown[]): Promise<void> {
    return createXlsxWriter(collect().stream, { conditionalFormats: conditionalFormats as never }).abort()
}

test('limits of rules, ranges, formulas and texts, one below, on and above', () => {
    assertsLimit(size => check(...new Array(size).fill(base)), 1000, /^Error: A sheet can have 1000 conditional formats at most\.$/)
    assertsLimit(size => check({ ...base, range: new Array(size).fill('A1:A2') }), 64, /Conditional format 1: range must have 1 to 64 ranges/)
    assertsLimit(size => check({ ...base, value: 'x'.repeat(size) }), 255, /Conditional format 1: the text of value has more than 255 characters/)
    assertsLimit(size => check({ ...base, value: '"'.repeat(size) }), 255, /more than 255/)
    assertsLimit(size => check({ ...base, operator: 'between', value2: 'x'.repeat(size) }), 255, /the text of value2 has more than 255/)
    assertsLimit(size => check({ ...base, value: { formula: `=${'1'.repeat(size)}` } }), 8192, /value\.formula has more than 8192 characters/)
    assertsLimit(size => check({ ...scale, max: { type: 'formula', value: { formula: '1'.repeat(size) }, color: '#fff' } }), 8192, /max\.value\.formula has more than 8192/)
})

test('the formulas and texts of a sheet have 1,048,576 characters at most, and the message names the sheet', async () => {
    const rule = (length: number) => ({ ...base, value: { formula: '1'.repeat(length) } })
    const full = new Array(128).fill(rule(8192))
    await check(...full.slice(1), rule(8191))
    await check(...full)
    assert.throws(() => check(...full, { ...base, value: 'x' }), /Conditional format 129: the first sheet has more than 1048576 characters/)
    assert.throws(() => createXlsxWriter(collect().stream, { sheetName: 'Big', conditionalFormats: [...full, rule(1)] as never }), /the sheet "Big" has more than 1048576/)
    const writer = createXlsxWriter(collect().stream)
    await assert.rejects(writer.addSheet('Next', { conditionalFormats: [...full, rule(1)] as never }), /the sheet "Next" has more than 1048576/)
    const file = await written({ conditionalFormats: full as never, backgroundCompression: true }, writer => writer.writeRows(numberRows(3)))
    assert.equal(formatElements(file).length, 128)
})

async function sheetsWithRules(counts: number[]): Promise<Buffer> {
    return written({}, async writer => {
        for (let index = 0; index < counts.length; index++) {
            await writer.addSheet(`s${index}`, { conditionalFormats: new Array(counts[index]).fill(base) })
            await writer.writeRows(numberRows(1))
        }
    })
}

test('a workbook has 10,000 rules at most', async () => {
    const full = new Array(10).fill(1000)
    await sheetsWithRules([...full.slice(1), 999])
    await sheetsWithRules(full)
    await assert.rejects(sheetsWithRules([...full, 1]), (error: unknown) => {
        assert.ok(error instanceof WorkbookLimitError)
        assert.equal(error.code, 'LIMIT')
        assert.equal(error.message, 'A workbook can have 10000 conditional formats at most.')
        return true
    })
})

test('the sheets of sheetOverflow share the rules and their dxf, and they count one time: 1,000 rules on 12 sheets', async () => {
    const conditionalFormats: ConditionalFormat[] = []
    for (let index = 0; index < 1000; index++) conditionalFormats.push({ type: 'cellValue', range: 'A2:A', operator: 'equal', value: index, style: { color: '#ff0000' } })
    let csv = 'a\n'
    for (let index = 0; index < 12 * 4 - 2; index++) csv += `${index}\n`
    const json = JSON.stringify(Array.from({ length: 46 }, (_, index) => ({ a: index })))
    for (const convert of [
        (sink: ReturnType<typeof collect>) => csvToXlsx(Buffer.from(csv), sink.stream, { conditionalFormats, maxRows: 5, sheetOverflow: 'newSheet' }),
        (sink: ReturnType<typeof collect>) => jsonToXlsx(Buffer.from(json), sink.stream, { conditionalFormats, maxRows: 5, sheetOverflow: 'newSheet' })
    ]) {
        const sink = collect()
        const { result, milliseconds } = await cpuTimed(() => convert(sink))
        assert.ok(milliseconds < 20000, `${milliseconds} ms`)
        assert.equal(result.sheets.length, 12)
        const file = sink.buffer()
        for (let sheet = 1; sheet <= 12; sheet++) {
            const elements = formatElements(file, sheet)
            assert.equal(elements.length, 1000)
            assert.match(elements[999], new RegExp(`sqref="A2:A${result.sheets[sheet - 1].rows}"`))
        }
        assert.equal(differentialFormats(file).length, 1)
        assert.equal(result.sheets[11].rows, 3)
    }
})

test('xlsToXlsx gives each new sheet the rules with its own last row, and a change during the conversion has no effect', async () => {
    const source = await written({}, writer => writer.writeRows(numberRows(7)))
    const conditionalFormats = [{ ...base, range: 'A1:A' }] as ConditionalFormat[]
    const sink = collect()
    const running = xlsToXlsx(source, sink.stream, { header: false, maxRows: 4, sheetOverflow: 'newSheet', conditionalFormats })
    conditionalFormats.push(SCALE)
    await running
    assert.deepEqual([1, 2].map(sheet => formatElements(sink.buffer(), sheet).map(element => /sqref="([^"]*)"/.exec(element)?.[1])), [['A1:A4'], ['A1:A3']])
})

test('a conversion does not change the options of the caller', async () => {
    const options = Object.freeze({ conditionalFormats: [cellRule(1)] })
    await csvToXlsx(Buffer.from('1\n'), collect().stream, options)
    await jsonToXlsx(Buffer.from('[{"a":1}]'), collect().stream, options)
    await xlsToXlsx(await withRows([]), collect().stream, options)
})

test('a file with rules opens in the reader', async () => {
    const workbook = await openWorkbook(await withRows([cellRule(1), SCALE]))
    const rows = await workbook.rows(0).toArray()
    assert.equal(rows.length, 3)
    await workbook.close()
})

test('convert and createStreamProcessor refuse the option', async () => {
    const options = { conditionalFormats: [cellRule(1)] } as object
    await assert.rejects(convertToBuffer('<table><tr><td>1</td></tr></table>', options), /convertToBuffer has no option "conditionalFormats"/)
    assert.throws(() => XlsxTools.createStreamProcessor(undefined, options), /createStreamProcessor has no option "conditionalFormats"/)
})

test('the rules of a template move and grow as before, and its writer refuses the option', async () => {
    const source = await written({
        conditionalFormats: [cellRule({ formula: '$A$3' }, 'A2:A2'), { ...SCALE, range: 'A3:A3' }]
    }, async writer => {
        await writer.writeRows([{ cells: [{ value: 'h' }] }, { cells: [{ value: '{{n}}', type: 'text' }] }, { cells: [{ value: 9 }] }])
    })
    const template = await openTemplate(source)
    const sink = collect()
    assert.throws(() => template.createWriter(sink.stream, { conditionalFormats: [SCALE] } as object), /createWriter has no option "conditionalFormats"/)
    const writer = template.createWriter(sink.stream)
    await writer.writeObjects([{ n: 1 }, { n: 2 }, { n: 3 }, { n: 4 }])
    await writer.end()
    await template.close()
    const file = sink.buffer()
    assert.deepEqual(formatElements(file).map(element => /sqref="([^"]*)"/.exec(element)?.[1]), ['A2:A5', 'A6'])
    assert.deepEqual(formulas(file), ['$A$6'])
    assert.deepEqual(differentialFormats(file), differentialFormats(source))
})
