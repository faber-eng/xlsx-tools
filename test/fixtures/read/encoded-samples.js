// The encoded text files of the reader tests. The byte values are written by hand from the encoding standards,
// so that the tests do not depend on the decoders of the library.
const BLOCK = 65536
const MAX_PADDING = 20000
const REPLACEMENT = '�'

function hex(text) {
    return Buffer.from(text.replace(/\s+/g, ''), 'hex')
}

const CASES = [
    { name: 'shift_jis', label: 'shift_jis', sample: ['93fa 967b 8cea', '日本語'], boundary: ['8cea', '語'], lead: '81', invalid: 'ff', fourByte: false },
    { name: 'euc-jp', label: 'euc-jp', sample: ['c6fc cbdc b8ec', '日本語'], boundary: ['b8ec', '語'], lead: 'a1', invalid: 'ff', fourByte: false },
    { name: 'gbk', label: 'gbk', sample: ['d6d0 cec4', '中文'], boundary: ['cec4', '文'], lead: '81', invalid: 'ff', fourByte: false },
    {
        name: 'gb18030', label: 'gb18030', sample: ['d6d0 cec4 81308130 90308130', '中文\u0080\u{10000}'],
        boundary: ['90308130', '\u{10000}'], lead: '81', invalid: 'ff', fourByte: true
    },
    { name: 'big5', label: 'big5', sample: ['a4a4 a4e5', '中文'], boundary: ['a4e5', '文'], lead: '81', invalid: 'ff', fourByte: false },
    { name: 'euc-kr', label: 'euc-kr', sample: ['c7d1 b1b9 beee', '한국어'], boundary: ['beee', '어'], lead: '81', invalid: 'ff', fourByte: false },
    { name: 'windows-1250', label: 'windows-1250', sample: ['5a61 bf f3 b3 e6 20 80 20 8e', 'Zażółć € Ž'], boundary: ['e6', 'ć'], lead: undefined, invalid: undefined, fourByte: false },
    { name: 'windows-1251', label: 'windows-1251', sample: ['cff0 e8e2 e5f2 20 88', 'Привет €'], boundary: ['f2', 'т'], lead: undefined, invalid: undefined, fourByte: false }
]

function build(caseData, format) {
    const sample = [hex(caseData.sample[0]), caseData.sample[1]]
    const boundary = [hex(caseData.boundary[0]), caseData.boundary[1]]
    const lead = caseData.lead === undefined ? undefined : hex(caseData.lead)
    const invalid = caseData.invalid === undefined ? undefined : hex(caseData.invalid)
    const ascii = text => Buffer.from(text, 'latin1')
    const cellOpen = { html: '<td>', xml: '<Cell><Data ss:Type="String">', tsv: '' }[format]
    const cellClose = { html: '</td>', xml: '</Data></Cell>', tsv: '' }[format]
    const rowOpen = { html: '<tr>', xml: '<Row>', tsv: '' }[format]
    const rowClose = { html: '</tr>\n', xml: '</Row>\n', tsv: '\n' }[format]
    const separator = format === 'tsv' ? '\t' : ''
    const cell = (text, last) => Buffer.concat([ascii(cellOpen), text, ascii(cellClose), ascii(last ? '' : separator)])
    const rowOf = cells => {
        const parts = [ascii(rowOpen)]
        for (let index = 0; index < cells.length; index++) parts.push(cell(cells[index], index === cells.length - 1))
        parts.push(ascii(rowClose))
        return Buffer.concat(parts)
    }
    const parts = []
    const rows = []
    const add = (cells, expected) => {
        parts.push(rowOf(cells))
        rows.push(expected)
    }
    const label = caseData.label
    if (format === 'html') parts.push(ascii(`<html><head><meta charset="${label}"></head><body><table>\n`))
    else if (format === 'xml') {
        parts.push(ascii(`<?xml version="1.0" encoding="${label}"?>\n<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table>\n`))
    }
    add([ascii('id'), ascii('name')], ['id', 'name'])
    add([ascii('1'), sample[0]], ['1', sample[1]])
    if (lead === undefined) {
        add([ascii('2'), ascii('plain')], ['2', 'plain'])
    } else {
        add([ascii('2'), Buffer.concat([ascii('ab'), lead])], ['2', `ab${REPLACEMENT}`])
    }
    const prefix = ascii(rowOpen).length + ascii(cellOpen).length + 1 + ascii(cellClose).length + ascii(separator).length + ascii(cellOpen).length
    const target = caseData.fourByte ? BLOCK - 2 : BLOCK - 1
    let padding
    for (;;) {
        const before = parts.reduce((total, part) => total + part.length, 0)
        padding = target - before - prefix
        if (padding <= MAX_PADDING) break
        add([ascii('f'), ascii('p'.repeat(MAX_PADDING))], ['f', 'p'.repeat(MAX_PADDING)])
    }
    if (padding < 0) throw new Error('The fixture head is too long')
    add([ascii('3'), Buffer.concat([ascii('p'.repeat(padding)), boundary[0]])], ['3', 'p'.repeat(padding) + boundary[1]])
    if (invalid === undefined) {
        add([ascii('4'), ascii('end')], ['4', 'end'])
    } else {
        add([ascii('4'), Buffer.concat([ascii('x'), invalid, ascii('y')])], ['4', `x${REPLACEMENT}y`])
    }
    if (format === 'tsv') {
        if (lead === undefined) {
            parts.push(Buffer.concat([ascii('5\t'), sample[0]]))
            rows.push(['5', sample[1]])
        } else {
            parts.push(Buffer.concat([ascii('5\tab'), lead]))
            rows.push(['5', `ab${REPLACEMENT}`])
        }
    } else if (format === 'html') {
        parts.push(ascii('</table></body></html>\n'))
        if (lead !== undefined) parts.push(lead)
    } else {
        parts.push(ascii('</Table></Worksheet></Workbook>\n'))
    }
    return { bytes: Buffer.concat(parts), rows, boundaryOffset: target }
}

const FORMATS = { html: 'html', xml: 'xml', tsv: 'tsv' }
const EXTENSIONS = { html: 'xls', xml: 'xml', tsv: 'txt' }

function fileName(caseData, format) {
    return `${caseData.name}-${format}.${EXTENSIONS[format]}`
}

module.exports = { BLOCK, CASES, FORMATS, REPLACEMENT, build, fileName }
