import * as fs from 'fs'
import * as http from 'http'
import * as path from 'path'
import { openWorkbook, xlsxToJson } from '../../index'
import { outputPath } from '../shared/output-path'

type JsonFormat = 'json' | 'ndjson'

const source = path.join(__dirname, 'input', 'orders.xlsx')
const readOptions = { sheet: 'Orders', headerRow: 2, dateTimeZone: 'utc' as const }
const formats: JsonFormat[] = ['json', 'ndjson']

function formatOfUrl(url: string | undefined): JsonFormat | null {
    if (url === '/orders.json') return 'json'
    if (url === '/orders.ndjson') return 'ndjson'
    if (url === '/missing-sheet.json') return 'json'
    return null
}

async function checkSheet(sheet: string): Promise<void> {
    const workbook = await openWorkbook(source)
    try {
        for (const info of workbook.sheets) {
            if (info.name === sheet) return
        }
    } finally {
        await workbook.close()
    }
    throw new Error(`the sheet ${sheet} does not exist`)
}

function get(port: number, url: string): Promise<{ status: number, body: string }> {
    return new Promise((resolve, reject) => {
        http.get({ port, path: url, host: '127.0.0.1', agent: false }, response => {
            const chunks: Buffer[] = []
            response.on('data', chunk => chunks.push(chunk))
            response.on('end', () => resolve({ status: response.statusCode ?? 0, body: Buffer.concat(chunks).toString('utf8') }))
            response.on('error', reject)
        }).on('error', reject)
    })
}

async function main(): Promise<void> {
    const written: Record<string, string> = {}
    for (const format of formats) {
        const file = outputPath(`24-orders.${format}`)
        const summary = await xlsxToJson(source, file, { ...readOptions, format })
        console.log(`24-orders.${format}: ${summary.rows} objects from sheet ${summary.sheet}`)
        written[format] = fs.readFileSync(file, 'utf8')
    }

    const server = http.createServer(async (request, response) => {
        const format = formatOfUrl(request.url)
        if (format === null) {
            response.statusCode = 404
            response.end('Not found')
            return
        }
        response.setHeader('Content-Type', `${format === 'json' ? 'application/json' : 'application/x-ndjson'}; charset=utf-8`)
        try {
            const sheet = request.url === '/missing-sheet.json' ? 'Missing' : readOptions.sheet
            await checkSheet(sheet)
            await xlsxToJson(source, response, { ...readOptions, sheet, format })
        } catch (error) {
            console.error((error as Error).message)
            if (response.headersSent || response.destroyed) {
                response.destroy()
            } else {
                response.statusCode = 500
                response.removeHeader('Content-Type')
                response.end()
            }
        }
    })

    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    try {
        const port = (server.address() as { port: number }).port
        for (const format of formats) {
            const { body } = await get(port, `/orders.${format}`)
            console.log(`GET /orders.${format}: ${body === written[format] ? 'same as the file' : 'different from the file'}`)
            if (body !== written[format]) process.exitCode = 1
        }
        const failed = await get(port, '/missing-sheet.json')
        console.log(`GET /missing-sheet.json: status ${failed.status}`)
        if (failed.status !== 500) process.exitCode = 1
    } finally {
        server.close()
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
