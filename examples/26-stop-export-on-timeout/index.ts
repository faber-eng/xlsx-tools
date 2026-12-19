import * as fs from 'fs'
import { XlsxWriter, createXlsxWriter, readRows } from '../../index'
import { outputPath } from '../shared/output-path'

const PAGE_SIZE = 10
const TOTAL_ORDERS = 45
const TIMEOUT_MS = 60000

const columns = [
    { key: 'id', header: 'ID', type: 'number' as const },
    { key: 'name', header: 'Name' },
    { key: 'total', header: 'Total', type: 'number' as const, format: '#,##0.00' }
]

interface Order {
    id: number
    name: string
    total: number
}

async function fetchPage(afterId: number, signal: AbortSignal): Promise<Order[]> {
    signal.throwIfAborted()
    const page: Order[] = []
    for (let id = afterId + 1; id <= TOTAL_ORDERS && page.length < PAGE_SIZE; id++) {
        page.push({ id, name: `Order ${id}`, total: id * 110 / 100 })
    }
    return page
}

async function writePages(writer: XlsxWriter, signal: AbortSignal, onPage: (pageNumber: number) => void): Promise<void> {
    let lastId = 0
    let pageNumber = 0
    for (;;) {
        signal.throwIfAborted()
        const page = await fetchPage(lastId, signal)
        if (page.length === 0) break
        await writer.writeObjects(page as unknown as Record<string, unknown>[], columns)
        pageNumber++
        onPage(pageNumber)
        lastId = page[page.length - 1].id
    }
    signal.throwIfAborted()
}

interface ExportOutcome {
    stopped: boolean
    rows?: number
    message?: string
    partialFileExists: boolean
}

async function exportToFile(file: string, stopAfterPages: number | undefined): Promise<ExportOutcome> {
    const stop = new AbortController()
    const signal = AbortSignal.any([stop.signal, AbortSignal.timeout(TIMEOUT_MS)])
    const partialFile = `${file}.part`
    const writer = createXlsxWriter(partialFile, { sheetName: 'Orders', freezeRows: 1 })
    try {
        await writePages(writer, signal, pageNumber => {
            if (pageNumber === stopAfterPages) stop.abort(new Error(`stopped after ${pageNumber} pages`))
        })
        const result = await writer.end()
        fs.renameSync(partialFile, file)
        return { stopped: false, rows: result.rows, partialFileExists: fs.existsSync(partialFile) }
    } catch (error) {
        const reason = signal.aborted ? signal.reason : error
        await writer.abort(reason)
        return { stopped: true, message: (reason as Error).message, partialFileExists: fs.existsSync(partialFile) }
    }
}

async function countRows(file: string): Promise<number> {
    let rows = 0
    for await (const row of readRows(file)) rows++
    return rows
}

async function main(): Promise<void> {
    const file = outputPath('26-orders.xlsx')
    fs.rmSync(file, { force: true })

    const complete = await exportToFile(file, undefined)
    const rowsAfterComplete = await countRows(file)
    console.log(`First export: ${complete.rows} rows`)

    const stopped = await exportToFile(file, 2)
    const rowsAfterStop = await countRows(file)
    console.log(`Second export: ${stopped.message}`)

    const report = {
        complete,
        stopped,
        rowsInFileAfterComplete: rowsAfterComplete,
        rowsInFileAfterStop: rowsAfterStop
    }
    fs.writeFileSync(outputPath('26-stop-export.json'), JSON.stringify(report, null, 2) + '\n')
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
