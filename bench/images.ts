import { spawnSync } from 'child_process'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { createXlsxWriter } from '../index'
import { noisePng } from '../test/support/real-image'

const mode = process.argv[2]
const rowCount = Number(process.argv[3] ?? 1000000)
const distinct = Number(process.argv[4] ?? 10000)
const batchSize = 1000
const pictureFolder = path.join(os.tmpdir(), 'xlsx-tools-bench-thumbnails')

async function runChild(): Promise<void> {
    const output = path.join(os.tmpdir(), `xlsx-tools-bench-images-${mode}.xlsx`)
    const slab = fs.readFileSync(path.join(pictureFolder, 'thumbnails.bin'))
    const lengths = fs.readFileSync(path.join(pictureFolder, 'lengths.json'), 'utf8')
    const pictures: Buffer[] = []
    let position = 0
    for (const length of JSON.parse(lengths) as number[]) {
        pictures.push(slab.subarray(position, position + length))
        position += length
    }
    const startedAt = Date.now()
    const writer = createXlsxWriter(output, { maxImages: 2000000 })
    await writer.writeHeader('<tr><th>Id</th><th>Name</th><th>Picture</th></tr>')
    for (let start = 0; start < rowCount; start += batchSize) {
        const batch = []
        for (let index = start; index < Math.min(start + batchSize, rowCount); index++) {
            const cell: { value: string, image?: { source: Buffer } } = { value: '' }
            if (mode === 'images') cell.image = { source: pictures[index % distinct] }
            batch.push({ cells: [{ value: index }, { value: `Item ${index}` }, cell] })
        }
        await writer.writeRows(batch)
    }
    const result = await writer.end()
    console.log(JSON.stringify({
        mode, rows: result.rows, images: result.images ?? 0, seconds: (Date.now() - startedAt) / 1000,
        peakRssMB: Math.round(process.resourceUsage().maxRSS / 1024), sizeMB: Math.round(fs.statSync(output).size / 1048576)
    }))
    fs.unlinkSync(output)
}

function makeThumbnails(): void {
    fs.mkdirSync(pictureFolder, { recursive: true })
    const pieces: Buffer[] = []
    const lengths: number[] = []
    for (let index = 0; index < distinct; index++) {
        const png = noisePng(32, 32, index)
        pieces.push(png)
        lengths.push(png.length)
    }
    fs.writeFileSync(path.join(pictureFolder, 'thumbnails.bin'), Buffer.concat(pieces))
    fs.writeFileSync(path.join(pictureFolder, 'lengths.json'), JSON.stringify(lengths))
}

function runParent(): void {
    makeThumbnails()
    for (const childMode of ['plain', 'images']) {
        const child = spawnSync(process.execPath, [...process.execArgv, __filename, childMode, String(rowCount), String(distinct)], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'] })
        process.stdout.write(child.stdout)
    }
    fs.rmSync(pictureFolder, { recursive: true, force: true })
}

if (mode === 'plain' || mode === 'images') runChild().catch(error => { console.error(error); process.exit(1) })
else runParent()
