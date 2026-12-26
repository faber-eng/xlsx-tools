import * as fs from 'fs'
import * as path from 'path'
import { CellInput, CommentNote, RowInput, XlsxWriter, XlsxWriterOptions, comment, createXlsxWriter, formula, link, richText } from '../../index'

/**
 * Writes the files and manifest.json for check-comments.ps1: node -r ts-node/register test/excel/make-comment-fixtures.ts <folder> [--without-large]
 * The manifest holds the number of comments of each sheet and the values of each comment that the script reads. It has file names only.
 */

interface ExpectedComment {
    address: string
    text: string
    author: string
    visible: boolean
    width: number
    height: number
}

interface ExpectedSheet {
    sheet: string
    count: number
    comments: ExpectedComment[]
}

interface Fixture {
    file: string
    sheets: ExpectedSheet[]
}

const folder = path.resolve(process.argv[2])
const large = !process.argv.includes('--without-large')
const fixtures: Fixture[] = []
const PICTURE = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpkkwAAAABJRU5ErkJggg==', 'base64')

function columnLetters(column: number): string {
    let name = ''
    for (let rest = column + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + (rest - 1) % 26) + name
    return name
}

class Sheet {
    readonly expected: ExpectedSheet
    constructor(name: string) {
        this.expected = { sheet: name, count: 0, comments: [] }
    }

    /** A commented value, and what Excel must show for it. `row` and `column` count from 0. */
    note(row: number, column: number, value: Parameters<typeof comment>[0], note: CommentNote, checked = true): CellInput {
        this.expected.count++
        if (checked) {
            this.expected.comments.push({
                address: columnLetters(column) + (row + 1),
                text: typeof note.text === 'string' ? note.text : note.text.text,
                author: note.author ?? '',
                visible: note.visible === true,
                width: note.width ?? 160,
                height: note.height ?? 80
            })
        }
        return { value: comment(value, note) }
    }
}

async function build(file: string, options: XlsxWriterOptions, run: (writer: XlsxWriter) => Promise<Sheet[]>): Promise<void> {
    const writer = createXlsxWriter(path.join(folder, file), options)
    const sheets = await run(writer)
    await writer.end()
    fixtures.push({ file, sheets: sheets.map(sheet => sheet.expected) })
}

async function basic(): Promise<void> {
    await build('basic.xlsx', { columnWidths: [20, 20, 20, 20], richText: true }, async writer => {
        const sheet = new Sheet('Sheet1')
        const runs = richText([{ text: 'Pay ' }, { text: 'before ', bold: true }, { text: 'Friday', color: '#c00000', fontSize: 14 }, { text: ' _x0041_' }])
        await writer.writeRows([
            { header: true, cells: [sheet.note(0, 0, 'Head', { text: 'On a header', author: 'Ann' }), { value: 'B' }, { value: 'C' }] },
            { cells: [
                sheet.note(1, 0, 42, { text: 'Check this value', author: 'Ann', width: 240, height: 120 }),
                sheet.note(1, 1, 'text', { text: 'a_x0041_b and _x005F_ and _x0000_', author: 'Au_x0041_thor' }),
                sheet.note(1, 2, new Date(Date.UTC(2026, 0, 2)), { text: runs, author: 'Ben & <Co> "x" ]]>' }),
                sheet.note(1, 3, formula('1+1', 2), { text: 'line one\nline two & <b> "q" ]]>', visible: true })
            ] },
            { cells: [
                sheet.note(2, 0, link('https://example.com/', 'link'), { text: 'On a link', width: 20, height: 20 }),
                sheet.note(2, 1, richText([{ text: 'rich ', italic: true }, { text: 'cell' }]), { text: 'On rich text', width: 1000, height: 1000 }),
                sheet.note(2, 2, null, { text: 'On an empty cell' })
            ] }
        ])
        await writer.writeChunk('<tr><td data-comment="From HTML" data-comment-author="Cy" data-comment-width="200" data-comment-height="60">h</td>'
            + '<td colspan="2" rowspan="2" data-comment="On an area">area</td></tr><tr><td>x</td></tr>')
        sheet.expected.comments.push(
            { address: 'A4', text: 'From HTML', author: 'Cy', visible: false, width: 200, height: 60 },
            { address: 'B4', text: 'On an area', author: '', visible: false, width: 160, height: 80 }
        )
        sheet.expected.count += 2
        return [sheet]
    })
}

async function tallRows(): Promise<void> {
    await build('tall-rows.xlsx', { columnWidths: [30, 0.1, 0.1, 3, 60, 12] }, async writer => {
        const sheet = new Sheet('Sheet1')
        const long = 'word '.repeat(400)
        const rows: RowInput[] = [
            { cells: [sheet.note(0, 0, 'tall rows follow', { text: 'Before tall rows', width: 300, height: 500 }), { value: 'b' }] },
            { cells: [{ value: long }] },
            { cells: [{ value: 'big', style: { fontSize: 100 } }] },
            { cells: [{ value: long }] }
        ]
        await writer.writeRows(rows)
        await writer.writeRows([
            { cells: [sheet.note(4, 0, 'before a gap', { text: 'Before a gap', height: 400 }), sheet.note(4, 1, 'narrow', { text: 'On a narrow column', width: 500 })] },
            { skipRows: 7, cells: [{ value: 'after the gap', style: { fontSize: 60 } }] },
            { cells: [sheet.note(13, 0, 'last written row', { text: 'Ends after the data', width: 90, height: 333 })] }
        ])
        return [sheet]
    })
}

function lastColumnRow(row: number, sheet: Sheet, note: CommentNote, checked = true): RowInput {
    const cells: CellInput[] = []
    for (let column = 0; column < 16383; column++) cells.push({ value: null })
    cells.push(sheet.note(row, 16383, 'XFD', note, checked))
    return { sparse: true, cells }
}

async function edges(): Promise<void> {
    await build('edges.xlsx', { columnWidths: [20], autoWidth: false }, async writer => {
        const sheet = new Sheet('Sheet1')
        await writer.writeRows([lastColumnRow(0, sheet, { text: 'In the last column', width: 300, height: 100 })])
        await writer.writeRows([
            { skipRows: 1048576 - 1 - 6, cells: [sheet.note(1048570, 0, 'near the end', { text: 'Near the end', height: 400, width: 200 })] },
            { cells: [{ value: 'tall', style: { fontSize: 60 } }] },
            { cells: [{ value: 'tall', style: { fontSize: 40 } }] },
            { cells: [{ value: 'x' }] },
            { cells: [{ value: 'x' }] },
            lastColumnRow(1048575, sheet, { text: 'In the last row and column', width: 250, height: 200, visible: true })
        ])
        return [sheet]
    })
    await build('last-row.xlsx', {}, async writer => {
        const sheet = new Sheet('Sheet1')
        await writer.writeRows([{ skipRows: 1048575, cells: [sheet.note(1048575, 0, 'last', { text: 'Only the last row', height: 1000 })] }])
        return [sheet]
    })
}

async function many(file: string, count: number, columns: number, checkedEvery: number): Promise<void> {
    await build(file, { columnWidths: new Array<number>(columns).fill(8) }, async writer => {
        const sheet = new Sheet('Sheet1')
        let rows: RowInput[] = []
        for (let index = 0; index < count;) {
            const cells: CellInput[] = []
            const row = Math.floor(index / columns)
            for (let column = 0; column < columns && index < count; column++, index++) {
                const checked = index % checkedEvery === 0 || index >= count - 2
                cells.push(sheet.note(row, column, index, { text: `Comment ${index}`, author: `Author ${index % 7}` }, checked))
            }
            rows.push({ cells })
            if (rows.length === 1000) {
                await writer.writeRows(rows)
                rows = []
            }
        }
        await writer.writeRows(rows)
        return [sheet]
    })
}

async function drawings(): Promise<void> {
    await build('images-chart-one-sheet.xlsx', { protection: true, conditionalFormats: [{ type: 'dataBar', range: 'B2:B', color: '#638ec6' }] }, async writer => {
        const sheet = new Sheet('Sheet1')
        await writer.writeRows([
            { header: true, cells: [{ value: 'name' }, { value: 'value' }] },
            { cells: [{ value: 'a' }, sheet.note(1, 1, 5, { text: 'With a data bar' })] },
            { cells: [sheet.note(2, 0, 'b', { text: 'Visible', visible: true }), { value: 7, image: { source: PICTURE, width: 40, height: 40 } }] }
        ])
        await writer.addImage(PICTURE, { cell: 'D2', width: 50, height: 50 })
        await writer.addChart({ type: 'column', categories: 'A2:A3', series: [{ values: 'B2:B3' }], cell: 'D6' })
        return [sheet]
    })
    await build('images-chart-two-sheets.xlsx', {}, async writer => {
        const first = new Sheet('Data')
        const second = new Sheet('Charts')
        await writer.addSheet('Data')
        await writer.writeRows([{ cells: [{ value: 'a' }, first.note(0, 1, 3, { text: 'On the first sheet' })] }])
        await writer.addSheet('Charts')
        await writer.writeRows([{ cells: [second.note(0, 0, 'x', { text: 'On the second sheet', author: 'Ann' })] }])
        await writer.addImage(PICTURE, { cell: 'C3', width: 60, height: 60 })
        await writer.addChart({ type: 'line', dataSheet: 'Data', categories: 'A1:A1', series: [{ values: 'B1:B1' }], cell: 'A6' })
        const third = new Sheet('Images')
        await writer.addSheet('Images')
        await writer.addImage(PICTURE, { cell: 'A1', width: 30, height: 30 })
        const fourth = new Sheet('More')
        await writer.addSheet('More')
        await writer.writeRows([{ cells: [fourth.note(0, 0, 'y', { text: 'On the fourth sheet' })] }])
        return [first, second, third, fourth]
    })
}

async function main(): Promise<void> {
    fs.mkdirSync(folder, { recursive: true })
    await basic()
    await tallRows()
    await edges()
    await many('comments-1025.xlsx', 1025, 5, 128)
    await drawings()
    if (large) await many('comments-65536.xlsx', 65536, 4, 8192)
    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
