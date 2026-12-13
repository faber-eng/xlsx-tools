import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { Writable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import { formula, link, convertToBuffer, createStreamProcessor, createXlsxWriter } from '../index'

class Collector extends Writable {
    readonly chunks: Buffer[] = []
    _write(chunk: Buffer, _encoding: string, done: () => void): void {
        this.chunks.push(chunk)
        done()
    }
    parts(): Record<string, string> {
        const files = unzipSync(new Uint8Array(Buffer.concat(this.chunks)))
        const parts: Record<string, string> = {}
        for (const name of Object.keys(files)) parts[name] = strFromU8(files[name])
        return parts
    }
}

async function build(run: (writer: ReturnType<typeof createXlsxWriter>) => Promise<void>, options = {}): Promise<Record<string, string>> {
    const output = new Collector()
    const writer = createXlsxWriter(output, options)
    await run(writer)
    await writer.end()
    return output.parts()
}

test('a formula cell has no result when the value is empty', async () => {
    const parts = await build(async writer => {
        await writer.writeRows([{ cells: [{ value: 1 }, { value: null, formula: '=SUM(A1:A1)' }] }])
    })
    assert.match(parts['xl/worksheets/sheet1.xml'], /<c r="B1" s="\d+"><f>SUM\(A1:A1\)<\/f><\/c>/)
    assert.match(parts['xl/workbook.xml'], /<\/sheets><calcPr fullCalcOnLoad="1"\/><\/workbook>/)
})

test('a formula keeps its saved result as number, boolean or text', async () => {
    const parts = await build(async writer => {
        await writer.writeRows([{ cells: [
            { value: 5, formula: 'A1+1' },
            { value: true, formula: 'TRUE()' },
            { value: 'a<b', formula: 'B1&"<"' }
        ] }])
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<c r="A1" s="\d+"><f>A1\+1<\/f><v>5<\/v><\/c>/)
    assert.match(sheet, /<c r="B1" s="\d+" t="b"><f>TRUE\(\)<\/f><v>1<\/v><\/c>/)
    assert.match(sheet, /<c r="C1" s="\d+" t="str"><f>B1&amp;&quot;&lt;&quot;<\/f><v>a&lt;b<\/v><\/c>/)
})

test('a formula can point to another sheet', async () => {
    const parts = await build(async writer => {
        await writer.addSheet('Orders')
        await writer.writeRows([{ cells: [{ value: 3 }] }])
        await writer.addSheet('Summary')
        await writer.writeRows([{ cells: [{ value: null, formula: 'Orders!A1*2' }] }])
    })
    assert.match(parts['xl/worksheets/sheet2.xml'], /<f>Orders!A1\*2<\/f>/)
})

test('a column type does not change a formula cell, and the result uses the type', async () => {
    const parts = await build(async writer => {
        await writer.writeHeader('<tr><th data-type="number">Total</th></tr>')
        await writer.writeChunk('<tr><td data-formula="SUM(A1:A1)">12.5</td></tr>')
    })
    assert.match(parts['xl/worksheets/sheet1.xml'], /<c r="A2" s="\d+"><f>SUM\(A1:A1\)<\/f><v>12.5<\/v><\/c>/)
})

test('a formula of more than 8192 characters is an error', async () => {
    const writer = createXlsxWriter(new Collector())
    await assert.rejects(
        writer.writeRows([{ cells: [{ value: 1 }, { value: null, formula: 'A'.repeat(8193) }] }]),
        /Formula in row 1 has more than 8192 characters\. Excel cannot open it\./
    )
})

test('a workbook without formulas has no calcPr', async () => {
    const parts = await build(async writer => {
        await writer.writeRows([{ cells: [{ value: 'a' }] }])
    })
    assert.doesNotMatch(parts['xl/workbook.xml'], /calcPr/)
    assert.doesNotMatch(parts['xl/worksheets/sheet1.xml'], /<f>/)
})

test('a link is a HYPERLINK formula with the text as result', async () => {
    const parts = await build(async writer => {
        await writer.writeChunk('<tr><td><a href="https://example.com/a?x=1&amp;y=&quot;2">Site</a></td></tr>')
    })
    assert.match(parts['xl/worksheets/sheet1.xml'],
        /<c r="A1" s="\d+" t="str"><f>HYPERLINK\(&quot;https:\/\/example\.com\/a\?x=1&amp;y=&quot;&quot;2&quot;,&quot;Site&quot;\)<\/f><v>Site<\/v><\/c>/)
    assert.match(parts['xl/workbook.xml'], /calcPr/)
    assert.equal(parts['xl/worksheets/_rels/sheet1.xml.rels'], undefined)
    assert.doesNotMatch(parts['xl/worksheets/sheet1.xml'], /<hyperlinks>/)
})

test('a link cell is blue and underlined, and text-decoration none removes the underline', async () => {
    const parts = await build(async writer => {
        await writer.writeChunk('<tr><td><a href="https://a.example">One</a></td><td style="text-decoration: none"><a href="https://b.example">Two</a></td><td style="color: red"><a href="#Sheet2!A1">Three</a></td></tr>')
    })
    const styles = parts['xl/styles.xml']
    assert.match(styles, /<font><u\/><sz val="11"\/><color rgb="FF0563C1"\/>/)
    assert.match(styles, /<font><sz val="11"\/><color rgb="FF0563C1"\/>/)
    assert.match(styles, /<font><u\/><sz val="11"\/><color rgb="FFFF0000"\/>/)
    assert.match(parts['xl/worksheets/sheet1.xml'], /HYPERLINK\(&quot;#Sheet2!A1&quot;,&quot;Three&quot;\)/)
})

test('a link in a raw row works, and an empty text shows the link', async () => {
    const parts = await build(async writer => {
        await writer.writeRows([{ cells: [{ value: 'Mail', link: 'mailto:a@b.example' }, { value: '', link: 'https://x.example' }] }])
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<v>Mail<\/v>/)
    assert.match(sheet, /<f>HYPERLINK\(&quot;https:\/\/x\.example&quot;,&quot;https:\/\/x\.example&quot;\)<\/f>/)
})

test('unsafe link schemes are dropped and the text stays', async () => {
    const parts = await build(async writer => {
        await writer.writeChunk('<tr><td><a href="javascript:alert(1)">Bad</a></td><td><a href=" JavaScript:alert(1)">Bad2</a></td><td><a href="java&#9;script:alert(1)">Bad3</a></td><td><a href="data:text/html,x">Bad4</a></td></tr>')
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.doesNotMatch(sheet, /HYPERLINK/)
    assert.doesNotMatch(parts['xl/workbook.xml'], /calcPr/)
    assert.match(sheet, />Bad<\/t>/)
})

test('a link of more than 255 characters is an error', async () => {
    const writer = createXlsxWriter(new Collector())
    await assert.rejects(
        writer.writeRows([{ cells: [{ value: 'x', link: 'https://example.com/' + 'a'.repeat(250) }] }]),
        /The link in row 1 has more than 255 characters/
    )
})

test('a cell with a link and a formula is an error', async () => {
    const writer = createXlsxWriter(new Collector())
    await assert.rejects(
        writer.writeRows([{ cells: [{ value: 'x', link: 'https://a.example', formula: 'A1' }] }]),
        /formula and a link/
    )
})

test('a link formula of more than 8192 characters is an error', async () => {
    const writer = createXlsxWriter(new Collector())
    await assert.rejects(
        writer.writeRows([{ cells: [{ value: 'x'.repeat(9000), link: 'https://a.example' }] }]),
        /Formula in row 1 has more than 8192 characters/
    )
})

test('links keep the element order of a sheet with merges and a filter', async () => {
    const parts = await build(async writer => {
        await writer.writeHeader('<tr><th colspan="2">Title</th></tr><tr><th>A</th><th>B</th></tr>')
        await writer.writeChunk('<tr><td><a href="https://a.example">x</a></td><td>y</td></tr>')
    }, { autoFilter: true })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.ok(sheet.indexOf('</sheetData>') < sheet.indexOf('<autoFilter'))
    assert.ok(sheet.indexOf('<autoFilter') < sheet.indexOf('<mergeCells'))
    assert.ok(sheet.indexOf('<mergeCells') < sheet.indexOf('<pageMargins'))
})

test('a dropdown list from an HTML header becomes a data validation', async () => {
    const parts = await build(async writer => {
        await writer.writeHeader('<tr><th>ID</th><th data-list="Open, Closed,Pending">Status</th></tr>')
        await writer.writeChunk('<tr><td>1</td><td>Open</td></tr><tr><td>2</td><td>Closed</td></tr>')
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="B2:B3"><formula1>&quot;Open,Closed,Pending&quot;<\/formula1><\/dataValidation><\/dataValidations><pageMargins/)
})

test('a dropdown list from a raw header doubles quotes', async () => {
    const parts = await build(async writer => {
        await writer.writeHeader([{ cells: [{ value: 'Size', list: ['5" pipe', 'Big'] }] }])
        await writer.writeRows([{ cells: [{ value: 'Big' }] }])
    })
    assert.match(parts['xl/worksheets/sheet1.xml'], /sqref="A2:A2"><formula1>&quot;5&quot;&quot; pipe,Big&quot;<\/formula1>/)
})

test('a list gives no data validation when the sheet has no data rows', async () => {
    const parts = await build(async writer => {
        await writer.writeHeader('<tr><th data-list="A,B">X</th></tr>')
    })
    assert.doesNotMatch(parts['xl/worksheets/sheet1.xml'], /dataValidation/)
})

test('a list over 255 characters or with a comma in an item is an error', async () => {
    let writer = createXlsxWriter(new Collector())
    await assert.rejects(
        writer.writeHeader([{ cells: [{ value: 'X', list: ['a'.repeat(128), 'b'.repeat(128)] }] }]),
        /more than 255 characters.*Use fewer or shorter items/
    )
    writer = createXlsxWriter(new Collector())
    await assert.rejects(writer.writeHeader([{ cells: [{ value: 'X', list: ['a,b'] }] }]), /contains a comma/)
})

test('writeObjects uses the keys of the first object and writes one header', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([{ id: 1, name: 'Ann', when: new Date(Date.UTC(2024, 0, 2)), ok: true, none: null }])
        await writer.writeObjects([{ id: 2, name: 'Bob', ok: false }])
    }, { dateTimeZone: 'utc' })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<row r="1"[^>]*>.*>id<.*>name<.*>when<.*>ok<.*>none</)
    assert.match(sheet, /<c r="A2" s="\d+"><v>1<\/v><\/c>/)
    assert.match(sheet, /<c r="D3" s="\d+" t="b"><v>0<\/v><\/c>/)
    assert.match(sheet, /<c r="C3" s="\d+"\/>/)
    assert.equal(sheet.split('<row ').length - 1, 3)
})

test('writeObjects with columns sets headers, formats, types and lists', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([{ qty: '12', status: 'Open', extra: 'x' }], [
            { key: 'qty', header: 'Quantity', type: 'number', format: '#,##0' },
            { key: 'status', list: ['Open', 'Closed'], style: { fontWeight: 'bold' } }
        ])
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, />Quantity</)
    assert.doesNotMatch(sheet, />extra</)
    assert.match(sheet, /<c r="A2" s="\d+"><v>12<\/v><\/c>/)
    assert.match(sheet, /sqref="B2:B2"/)
    assert.match(parts['xl/styles.xml'], /formatCode="#,##0"/)
})

test('writeObjects makes formulas and links only from formula() and link()', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([
            { a: formula('=A1*2', 4), b: link('https://a.example', 'Go'), c: { x: 1 }, d: BigInt(12), e: { formula: 'SUM(1,2)' } }
        ])
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<f>A1\*2<\/f><v>4<\/v>/)
    assert.match(sheet, /<f>HYPERLINK\(&quot;https:\/\/a\.example&quot;,&quot;Go&quot;\)<\/f><v>Go<\/v>/)
    assert.match(sheet, /\{&quot;x&quot;:1\}/)
    assert.match(sheet, />12</)
    assert.match(sheet, /\{&quot;formula&quot;:&quot;SUM\(1,2\)&quot;\}/)
    assert.doesNotMatch(sheet, /<f>SUM\(1,2\)<\/f>/)
})

test('writeObjects writes a new header after addSheet', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([{ a: 1 }])
        await writer.addSheet('Second')
        await writer.writeObjects([{ b: 2 }])
    })
    assert.match(parts['xl/worksheets/sheet2.xml'], />b</)
    assert.match(parts['xl/worksheets/sheet2.xml'], /<row r="2"/)
})

test('writeObjects after writeHeader does not write a second header', async () => {
    const parts = await build(async writer => {
        await writer.writeHeader('<tr><th>A</th></tr>')
        await writer.writeObjects([{ a: 5 }])
    })
    assert.equal(parts['xl/worksheets/sheet1.xml'].split('<row ').length - 1, 2)
})

test('convert and the stream processor support formulas, links and lists', async () => {
    const table = '<table><tr><th data-list="A,B">H</th><th>L</th></tr><tr><td data-formula="1+1">2</td><td><a href="https://a.example">go</a></td></tr></table>'
    const buffer = await convertToBuffer(table)
    const sheet = strFromU8(unzipSync(new Uint8Array(buffer))['xl/worksheets/sheet1.xml'])
    assert.match(sheet, /<f>1\+1<\/f><v>2<\/v>/)
    assert.match(sheet, /HYPERLINK/)
    assert.match(sheet, /<dataValidation /)

    const processor = createStreamProcessor()
    processor.writeHeader('<tr><th data-list="A,B">H</th></tr>')
    processor.writeChunk('<tr><td data-formula="1+1">2</td></tr>')
    const result = await processor.finalize() as Buffer
    assert.match(strFromU8(unzipSync(new Uint8Array(result))['xl/worksheets/sheet1.xml']), /<dataValidation /)
})

test('an empty first writeObjects call does not stop later rows', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([])
        await writer.writeObjects([{ a: 1, b: 2 }])
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /<c r="A1"[^>]*t="inlineStr"><is><t[^>]*>a<\/t>/)
    assert.match(sheet, /<c r="B2"[^>]*><v>2<\/v>/)
})

test('listFormula writes the formula as it is, with no 255-character limit', async () => {
    const reference = `'Unit & Size'!$A$2:$A$${'9'.repeat(300)}`
    const parts = await build(async writer => {
        await writer.writeRows([{ cells: [{ value: 'Unit', listFormula: `=${reference}` }], header: true }, { cells: [{ value: 'kg' }] }])
    })
    assert.match(parts['xl/worksheets/sheet1.xml'], new RegExp(`<formula1>'Unit &amp; Size'!\\$A\\$2:\\$A\\$9{300}</formula1>`))
})

test('a header cell with list and listFormula fails', async () => {
    await assert.rejects(build(async writer => {
        await writer.writeRows([{ cells: [{ value: 'Unit', list: ['kg'], listFormula: 'Units!$A$2:$A$4' }], header: true }])
    }), /list and listFormula/)
})

test('writeObjects takes listFormula on a column', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([{ unit: 'kg' }], [{ key: 'unit', listFormula: 'Units!$A$2:$A$4' }])
    })
    assert.match(parts['xl/worksheets/sheet1.xml'], /sqref="A2:A2"><formula1>Units!\$A\$2:\$A\$4<\/formula1>/)
})

test('listLastRow sets the end of the dropdown range, also with no data rows', async () => {
    const parts = await build(async writer => {
        await writer.writeObjects([], [
            { key: 'unit', listFormula: 'Units!$A$2:$A$4', listLastRow: 1048576 },
            { key: 'status', list: ['Open', 'Closed'], listLastRow: 500 }
        ])
    })
    const sheet = parts['xl/worksheets/sheet1.xml']
    assert.match(sheet, /sqref="A2:A1048576"><formula1>Units!\$A\$2:\$A\$4<\/formula1>/)
    assert.match(sheet, /sqref="B2:B500"><formula1>&quot;Open,Closed&quot;<\/formula1>/)
})

test('listLastRow outside the data rows or past 1048576 fails', async () => {
    for (const listLastRow of [1, 1048577, 2.5]) {
        await assert.rejects(build(async writer => {
            await writer.writeRows([{ cells: [{ value: 'Unit', list: ['kg'], listLastRow }], header: true }])
        }), /listLastRow in row 1, column 1 must be a whole number from 2 to 1048576/)
    }
})
