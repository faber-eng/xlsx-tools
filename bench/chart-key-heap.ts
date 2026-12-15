import { createXlsxWriter } from '../index'
import { Writable } from 'stream'

const gc = (global as { gc?: () => void }).gc as () => void
const mode = process.argv[2]
const discard = new Writable({ write(_chunk, _encoding, callback) { callback() } })

async function manyKeys(): Promise<void> {
    const writer = createXlsxWriter(discard)
    const sheets = 64
    gc()
    const before = process.memoryUsage().heapUsed
    const perSheet = 16384
    for (let sheet = 0; sheet < sheets; sheet++) {
        await writer.addSheet('S' + sheet)
        const columns = []
        for (let index = 0; index < perSheet; index++) columns.push({ key: String.fromCharCode(0x4e00 + index) })
        await writer.writeObjects([{}], columns)
    }
    gc()
    console.log(JSON.stringify({ heapMB: (process.memoryUsage().heapUsed - before) / 1048576 }))
    await writer.end()
}

async function slicedKeys(): Promise<void> {
    const writer = createXlsxWriter(discard)
    gc()
    const before = process.memoryUsage().heapUsed
    for (let sheet = 0; sheet < 30; sheet++) {
        await writer.addSheet('S' + sheet)
        const parent = String.fromCharCode(97 + (sheet % 26)).repeat(4 * 1024 * 1024) + 'parent' + sheet
        const key = parent.slice(parent.length - 20)
        await writer.writeObjects([{}], [{ key }])
    }
    gc()
    console.log(JSON.stringify({ retainedMB: (process.memoryUsage().heapUsed - before) / 1048576 }))
    await writer.end()
}

;(mode === 'sliced' ? slicedKeys() : manyKeys()).catch(error => { console.error(error); process.exit(1) })
