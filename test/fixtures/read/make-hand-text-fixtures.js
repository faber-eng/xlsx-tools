// Writes the small hand-made fixtures for the HTML, SpreadsheetML and tab-separated text reader tests. The files are committed.
// Usage: node make-hand-text-fixtures.js
const fs = require('fs')
const path = require('path')

const directory = path.join(__dirname, 'text')
fs.mkdirSync(directory, { recursive: true })

// A template literal always has LF, also when this script has CRLF. Excel on Windows writes CRLF.
function windowsLines(text) {
    return text.replace(/\n/g, '\r\n')
}

function write(name, content) {
    fs.writeFileSync(path.join(directory, name), typeof content === 'string' ? windowsLines(content) : content)
}

function latin1(text) {
    return Buffer.from(windowsLines(text), 'latin1')
}

write('bank-statement-1252.xls', Buffer.concat([
    latin1(`<html><head><meta http-equiv=Content-Type content="text/html; charset=windows-1252"></head><body>
<table border=0>
<tr><td>Account</td><td>0012345678901234</td></tr>
<tr><td>Period</td><td>01/03/2021 - 31/03/2021</td></tr>
</table>
<table border=1>
<tr><th>Date</th><th>Description</th><th>Amount</th><th>Note</th>
<tr><td>15/03/2021</td><td>Caf`),
    Buffer.from([0xe9]),
    latin1(` Paris<br>second line</td><td>1,234.56</td><td>&nbsp;</td>
<tr><td>16/03/2021<td>Total `),
    Buffer.from([0x80]),
    latin1(` 100<td>-5<td>
</table></body></html>
`)
]))

write('erp-excel-html.xls', `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8">
<style><!-- .num{mso-number-format:"\\#\\,\\#\\#0\\.00";} .text{mso-number-format:"\\@";} .date{mso-number-format:"dd\\/mm\\/yyyy";} --></style></head><body>
<table>
<tr><td x:num="1234.5" class=num>1,234.50</td><td class=text>00123</td><td x:num="44270" class=date>15/03/2021</td></tr>
<tr><td x:str="007">7</td><td x:bool="1">TRUE</td><td x:err="#DIV/0!">#DIV/0!</td></tr>
<tr><td style="mso-number-format:'\\@'">00456</td><td style="vnd.ms-excel.numberformat:@">0099</td><td class=num x:num>2,500.75</td></tr>
</table></body></html>
`)

const small = '<table><tr><td>caf\u00e9</td><td>\u65e5\u672c\u8a9e</td><td>\ud83d\ude00</td></tr><tr><td>1</td><td>2.5</td><td>x</td></tr></table>'
write('utf8-no-meta.xls', Buffer.from(`<html><body>${small}</body></html>`, 'utf8'))
write('utf8-bom.xls', Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(`<html><body>${small}</body></html>`, 'utf8')]))
write('utf16le-bom.xls', Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(`<html><body>${small}</body></html>`, 'utf16le')]))
const bigEndian = Buffer.from(`<html><body>${small}</body></html>`, 'utf16le')
bigEndian.swap16()
write('utf16be-bom.xls', Buffer.concat([Buffer.from([0xfe, 0xff]), bigEndian]))
write('utf16le-no-bom.xls', Buffer.from(`<html><body>${small}</body></html>`, 'utf16le'))

write('nested-layout.xls', `<html><body><table width=100%><tr><td>before
<table><tr><th>Name</th><th>Qty</th></tr><tr><td>bolt</td><td>10</td></tr></table>
after</td><td>side</td></tr></table></body></html>
`)

write('spans.xls', `<table>
<tr><th colspan=2>Group</th><th rowspan=2>Total</th></tr>
<tr><th>A</th><th>B</th></tr>
<tr><td>1</td><td>2</td><td>3</td></tr>
</table>
`)

write('sections.xls', `<table><caption>Report</caption>
<tfoot><tr><td>foot</td></tr></tfoot>
<thead><tr><th>head</th></tr></thead>
<tbody><tr><td>body1</td></tr><tr><td>body2</td></tr></tbody>
</table>
`)

write('hidden-tables.xls', `<html><head><script>var a = "<table><tr><td>script</td></tr></table>";</script>
<style>/* <table><tr><td>style</td></tr></table> */</style></head><body>
<!-- <table><tr><td>comment</td></tr></table> -->
<textarea><table><tr><td>textarea</td></tr></table></textarea>
<table><tr><td>real</td></tr></table></body></html>
`)

write('spreadsheetml-hand.xml', `<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns="urn:schemas-microsoft-com:office:spreadsheet">
<ss:Styles>
<ss:Style ss:ID="date"><ss:NumberFormat ss:Format="Short Date"/></ss:Style>
<ss:Style ss:ID="child" ss:Parent="date"/>
<ss:Style ss:ID="plain"><ss:NumberFormat ss:Format="0.00"/></ss:Style>
</ss:Styles>
<ss:Worksheet ss:Name="Hand"><ss:Table>
<ss:Row><ss:Cell><ss:Data ss:Type="Number">44270</ss:Data></ss:Cell><ss:Cell ss:StyleID="date"><ss:Data ss:Type="Number">44270</ss:Data></ss:Cell><ss:Cell ss:StyleID="child"><ss:Data ss:Type="Number">44271</ss:Data></ss:Cell><ss:Cell ss:StyleID="plain"><ss:Data ss:Type="Number">44270</ss:Data></ss:Cell></ss:Row>
<ss:Row ss:Index="3" ss:Span="2"><ss:Cell ss:MergeAcross="1"><ss:Data ss:Type="String">merged</ss:Data></ss:Cell><ss:Cell><ss:Data ss:Type="String">after merge</ss:Data><ss:Comment><ss:Data>comment text</ss:Data></ss:Comment></ss:Cell></ss:Row>
<ss:Row><ss:Cell><ss:Data ss:Type="String"><![CDATA[a < b & c]]></ss:Data></ss:Cell><ss:Cell><ss:Data ss:Type="String">x<PhoneticText>ignored</PhoneticText>y</ss:Data></ss:Cell></ss:Row>
</ss:Table></ss:Worksheet></ss:Workbook>
`)

const sap = 'Material\tDescription\tQty\r\n100\t"two\tcolumns\r\nand two lines"\t5\r\n200\tplain\t007\r\n'
write('sap-export.xls', Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(sap, 'utf16le')]))

const encoded = require('./encoded-samples')
const encodedDirectory = path.join(directory, 'encodings')
fs.mkdirSync(encodedDirectory, { recursive: true })
for (const caseData of encoded.CASES) {
    for (const format of Object.keys(encoded.FORMATS)) {
        fs.writeFileSync(path.join(encodedDirectory, encoded.fileName(caseData, format)), encoded.build(caseData, format).bytes)
    }
}
