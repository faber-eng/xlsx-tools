import { Writable } from 'stream'
import { RowInput, comment, createXlsxWriter } from '../../index'
import { collectGarbage } from './runtime'

const COLUMNS = 16
const COMMENTS = 65536

function sink(): Writable {
    return new Writable({ write: (_chunk, _encoding, done) => done() })
}

function heap(): number {
    collectGarbage()
    return process.memoryUsage().heapUsed / 1048576
}

/** 65,536 comments of 1,000 units each, with tall boxes, so that the queue is in use. */
async function many(): Promise<Record<string, number>> {
    const writer = createXlsxWriter(sink(), { columnWidths: new Array<number>(COLUMNS).fill(8) })
    const before = heap()
    let kept = 0
    let peak = 0
    for (let row = 0; row < COMMENTS / COLUMNS; row++) {
        const cells: RowInput['cells'] = new Array(COLUMNS)
        for (let column = 0; column < COLUMNS; column++) {
            const index = row * COLUMNS + column
            cells[column] = { value: comment(index, { text: `${index} ${'long text '.repeat(100)}`, author: `author ${index % 1000}`, height: 1000 }) }
        }
        await writer.writeRows([{ cells }])
        peak = Math.max(peak, process.memoryUsage().rss / 1048576)
        if (row % 512 === 511) kept = Math.max(kept, heap() - before)
    }
    await writer.end()
    return { comments: COMMENTS, kept, peak: Math.max(peak, process.memoryUsage().rss / 1048576) }
}

/** Each author is a short view into a different block of 64 KiB. */
async function authors(): Promise<Record<string, number>> {
    const writer = createXlsxWriter(sink(), { autoWidth: false })
    const before = heap()
    for (let index = 0; index < 1024; index++) {
        const block = Buffer.from(`author number ${index}`.padEnd(65536, ' ')).toString()
        await writer.writeRows([{ cells: [{ value: comment(1, { text: 'n', author: block.substring(0, 20) }) }] }])
    }
    const kept = heap() - before
    await writer.end()
    return { comments: 1024, kept }
}

async function main(): Promise<void> {
    process.stdout.write(JSON.stringify(await (process.argv[2] === 'authors' ? authors() : many())))
}

main().catch(error => {
    process.stderr.write(String(error?.stack ?? error))
    process.exit(1)
})
