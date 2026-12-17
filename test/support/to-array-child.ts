import { readObjects, readRows, XlsxReadError } from '../../index'

async function main(): Promise<void> {
    const file = process.argv[2]
    const gc = (global as { gc?: () => void }).gc as () => void
    gc()
    const before = process.memoryUsage().heapUsed
    const codes: string[] = []
    for (const make of [() => readRows(file).toArray({ maxRows: 1000 }), () => readObjects(file).toArray({ maxRows: 1000 })]) {
        try {
            await make()
            codes.push('none')
        } catch (error) {
            codes.push(error instanceof XlsxReadError ? error.code : String(error))
        }
    }
    gc()
    const after = process.memoryUsage().heapUsed
    console.log(JSON.stringify({ codes, growthMB: (after - before) / 1048576 }))
}

main().catch(error => { console.error(error); process.exit(1) })
