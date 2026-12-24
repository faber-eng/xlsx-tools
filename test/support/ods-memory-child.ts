import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { ODS_SPOOL } from '../../src/ods-content'
import { findOdsContent } from '../../src/ods-package'
import { OdsWorkbookReader } from '../../src/ods-reader'
import { XlsxReadError } from '../../src/xlsx-read-error'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../../src/zip-reader'
import { buildOds, odsTable } from './build-ods'

const PAUSE_MS = 100
const PAUSES = 5

async function open(file: Buffer): Promise<OdsWorkbookReader> {
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const archive = await ZipArchive.open(new BufferByteSource(file))
    const entry = await findOdsContent(archive, registry)
    if (entry === undefined) throw new Error('not an .ods file')
    return OdsWorkbookReader.open(archive, entry, registry, undefined, undefined)
}

function spools(directory: string): number {
    return fs.readdirSync(directory).filter(name => name.startsWith('xlsx-tools-ods-')).length
}

function setTemporaryFolder(directory: string): void {
    process.env.TEMP = directory
    process.env.TMP = directory
    process.env.TMPDIR = directory
}

/** The temporary folder does not exist at first. The last call runs after it exists again. */
async function noTemporaryFolder(): Promise<object> {
    const real = os.tmpdir()
    const before = spools(real)
    setTemporaryFolder(path.join(real, `no-such-folder-${process.pid}`, 'inner'))
    ODS_SPOOL.minimumDroppedBytes = 0
    const row = '<table:table-row><table:table-cell><text:p>a text of a cell</text:p></table:table-cell></table:table-row>'
    const large = row.repeat(2000)
    const workbook = await open(buildOds(odsTable('A', row) + odsTable('B', row) + odsTable('C', large) + odsTable('D', large)))
    const count = async (sheet: string): Promise<number> => {
        let rows = 0
        for await (const _ of workbook.rows(sheet)) rows++
        return rows
    }
    const first = await count('A')
    const failed: string[] = []
    for (let pass = 0; pass < 8 && failed.length < 2; pass++) {
        try {
            await count('D')
        } catch (error) {
            failed.push((error as XlsxReadError).code)
        }
    }
    const after = await count('B')
    setTemporaryFolder(real)
    const retried = await count('D')
    await workbook.close()
    return { first, failed, after, retried, left: spools(real) - before }
}

async function readFile(file: string, mode: string): Promise<object> {
    const workbook = await open(fs.readFileSync(file))
    let rows = 0
    let cells = 0
    let pauses = 0
    for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
        for await (const { values } of workbook.rows(sheet)) {
            rows++
            cells += values.length
            if (mode === 'slow' && pauses < PAUSES && rows % 20000 === 1) {
                pauses++
                await new Promise(resolve => setTimeout(resolve, PAUSE_MS))
            }
        }
    }
    await workbook.close()
    return { rows, cells, pauses, sheets: workbook.sheets.length }
}

async function main(): Promise<void> {
    const [mode, file] = process.argv.slice(2)
    const result = mode === 'no-temp' ? await noTemporaryFolder() : await readFile(file, mode)
    process.stdout.write(JSON.stringify(result))
}

main().catch(error => {
    process.stderr.write(String((error as Error).stack ?? error))
    process.exit(1)
})
