import { createHash } from 'crypto'
import * as fs from 'fs'
import * as path from 'path'
import { openWorkbook, ReadOptions } from '../../index'

const fixtureRoot = path.join(__dirname, '..', 'fixtures', 'read')

const variants: { name: string, options: ReadOptions }[] = [
    { name: 'default', options: { dateTimeZone: 'utc' } },
    { name: 'serials-blank', options: { dateTimeZone: 'utc', dates: false, blankRows: true } },
    { name: 'untyped', options: { dateTimeZone: 'utc', types: false } }
]

function listFixtures(): string[] {
    const files: string[] = []
    const textRoot = path.join(fixtureRoot, 'text')
    for (const name of fs.readdirSync(fixtureRoot).sort()) {
        if (/\.(xlsx|xls)$/.test(name)) files.push(name)
    }
    for (const name of fs.readdirSync(textRoot).sort()) {
        if (fs.statSync(path.join(textRoot, name)).isFile()) files.push(`text/${name}`)
    }
    files.push('text/excel-web/excel-web.htm')
    return files
}

function stable(value: unknown): string {
    return JSON.stringify(value, (_key, item) => {
        if (item instanceof Date) return { date: Number.isNaN(item.getTime()) ? 'invalid' : item.toISOString() }
        if (typeof item === 'number' && !Number.isFinite(item)) return { number: String(item) }
        if (typeof item === 'object' && item !== null && 'formula' in item && 'result' in item) return { formula: item.formula, result: item.result }
        return item
    })
}

function describeError(error: unknown): string {
    const failure = error as { name?: string, code?: string, message?: string }
    return `error ${failure.name} ${failure.code} ${failure.message}`
}

async function hashSheet(file: string, options: ReadOptions, sheet: number, kind: 'rows' | 'objects'): Promise<string> {
    const hash = createHash('sha256')
    try {
        const workbook = await openWorkbook(path.join(fixtureRoot, file))
        try {
            const items = kind === 'rows' ? workbook.rows(sheet, options) : workbook.objects(sheet, options)
            for await (const item of items) hash.update(stable(item)).update('\n')
        } finally {
            await workbook.close()
        }
    } catch (error) {
        hash.update(describeError(error))
    }
    return hash.digest('hex')
}

/** Hashes every output of the reader over the read fixtures: each file, option variant, sheet, and rows or objects. */
export async function computeReadHashes(): Promise<Record<string, string>> {
    const hashes: Record<string, string> = {}
    for (const file of listFixtures()) {
        let sheetCount = 1
        try {
            const workbook = await openWorkbook(path.join(fixtureRoot, file))
            sheetCount = Math.max(1, workbook.sheets.length)
            await workbook.close()
        } catch (error) {
            hashes[`${file} open`] = createHash('sha256').update(describeError(error)).digest('hex')
        }
        for (const variant of variants) {
            for (let sheet = 0; sheet < sheetCount; sheet++) {
                for (const kind of ['rows', 'objects'] as const) {
                    hashes[`${file} ${variant.name} ${sheet} ${kind}`] = await hashSheet(file, variant.options, sheet, kind)
                }
            }
        }
    }
    return hashes
}
