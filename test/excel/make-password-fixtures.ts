import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, Zippable, zipSync } from 'fflate'
import { createXlsxWriter, openTemplate, XlsxWriter } from '../../index'
import { BufferSink } from '../../src/byte-sink'
import { EncryptingSink } from '../../src/encrypted-sink'
import { simpleTemplate } from '../support/build-template'
import { colorPng } from '../support/real-image'

/** Writes the files for check-passwords.ps1: node -r ts-node/register test/excel/make-password-fixtures.ts <folder> */

const PASSWORD = 'open sesame 123'
const UNICODE_PASSWORD = 'p\u00e4ssw\u00f6rd \u20ac \u00df'

interface Cell {
    cell: string
    value: string | number
}

interface Fixture {
    file: string
    password: string
    cells: Cell[]
    pictures: number
    charts: number
}

async function plainBorderPackage(): Promise<Record<string, Uint8Array>> {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-password-seed-'))
    try {
        const file = path.join(folder, 'seed.xlsx')
        const writer = createXlsxWriter(file, { autoWidth: false })
        await writer.writeRows([{ cells: [{ value: 'border' }] }, { cells: [{ value: 42 }] }])
        await writer.end()
        return unzipSync(fs.readFileSync(file))
    } finally {
        fs.rmSync(folder, { recursive: true, force: true })
    }
}

/** A package of exactly `size` bytes: a stored XML comment after the sheet takes the bytes that are missing. */
function packageOfSize(parts: Record<string, Uint8Array>, size: number): Buffer {
    const sheet = strFromU8(parts['xl/worksheets/sheet1.xml'])
    const build = (padding: number | undefined): Buffer => {
        const files: Zippable = {}
        for (const [name, bytes] of Object.entries(parts)) files[name] = [bytes, { level: 9 }]
        if (padding !== undefined) files['xl/worksheets/sheet1.xml'] = [strToU8(`${sheet}<!--${'x'.repeat(padding)}-->`), { level: 0 }]
        return Buffer.from(zipSync(files, { mtime: new Date(2026, 0, 1) }))
    }
    const smallest = build(undefined)
    if (smallest.length === size) return smallest
    const base = build(0)
    if (base.length > size) throw new Error(`A package of ${size} bytes is not possible, the smallest padded one has ${base.length}`)
    const result = build(size - base.length)
    if (result.length !== size) throw new Error(`The package has ${result.length} bytes, not ${size}`)
    return result
}

async function seal(plain: Buffer, password: string, file: string): Promise<void> {
    const output = new BufferSink()
    const sink = new EncryptingSink(() => output, password, undefined)
    sink.write(plain)
    await sink.close()
    fs.writeFileSync(file, output.toBuffer())
}

async function randomRows(writer: XlsxWriter, rows: number): Promise<void> {
    let seed = 1
    for (let row = 0; row < rows; row++) {
        const cells = [{ value: row + 1 }]
        for (let column = 0; column < 6; column++) {
            seed = (seed * 48271) % 2147483647
            cells.push({ value: seed })
        }
        await writer.writeRows([{ cells }])
    }
}

async function main(): Promise<void> {
    const folder = path.resolve(process.argv[2])
    fs.mkdirSync(folder, { recursive: true })
    const fixtures: Fixture[] = []
    const add = (name: string, password: string, cells: Cell[], pictures = 0, charts = 0): string => {
        const file = path.join(folder, name)
        fixtures.push({ file, password, cells, pictures, charts })
        return file
    }
    const borderCells: Cell[] = [{ cell: 'A1', value: 'border' }, { cell: 'A2', value: 42 }]
    const parts = await plainBorderPackage()

    for (const size of [4080, 4087, 4088, 4089, 4096, 4097, 8192, 13835 * 512 - 16, 13836 * 512 - 16, 30300 * 512 - 16]) {
        await seal(packageOfSize(parts, size), PASSWORD, add(`border-${size}.xlsx`, PASSWORD, borderCells))
    }

    for (const [name, rows] of [['rows-8mb.xlsx', 150000], ['rows-20mb.xlsx', 400000]] as const) {
        const file = add(name, PASSWORD, [{ cell: 'A1', value: 1 }, { cell: `A${rows}`, value: rows }, { cell: 'B1', value: 48271 }])
        const writer = createXlsxWriter(file, { password: PASSWORD })
        await randomRows(writer, rows)
        await writer.end()
    }

    const chartFile = add('image-and-chart.xlsx', UNICODE_PASSWORD, [{ cell: 'A2', value: 'Jan' }, { cell: 'B3', value: 7 }], 1, 1)
    const chartWriter = createXlsxWriter(chartFile, { password: UNICODE_PASSWORD })
    await chartWriter.writeObjects([{ month: 'Jan', total: 5 }, { month: 'Feb', total: 7 }])
    await chartWriter.addImage(colorPng(40, 30, 3), { cell: 'D2' })
    await chartWriter.addChart({ type: 'column', cell: 'F2', categories: 'A', series: [{ values: 'B' }], title: 'Totals' })
    await chartWriter.end()

    const templateFile = add('from-template.xlsx', PASSWORD, [{ cell: 'B5', value: 'apple' }, { cell: 'C5', value: 3 }])
    const template = await openTemplate(await simpleTemplate())
    const filled = template.createWriter(templateFile, { password: PASSWORD })
    await filled.writeObjects([{ date: 1, item: 'apple', qty: 3 }])
    await filled.end()
    await template.close()

    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
    let passwords = ''
    for (const fixture of fixtures) passwords += `${path.basename(fixture.file)}\t${fixture.password}\n`
    fs.writeFileSync(path.join(folder, 'passwords.txt'), passwords)
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
