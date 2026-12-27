import * as fs from 'fs'
import * as path from 'path'

const LATE = ['encrypted-sink', 'encryption-writer', 'cfb-writer', 'office-password', 'zip-reader', 'text-encoding', 'legacy-decoders', 'random-access']
const loaded = (): string[] => LATE.filter(name => Object.keys(require.cache).some(file => path.basename(file).replace(/\.[jt]s$/, '') === name))
const errorOf = (action: () => unknown): string => {
    try {
        action()
    } catch (error) {
        return (error as Error).message
    }
    return ''
}

async function main(): Promise<void> {
    const [folder, tempDir] = process.argv.slice(2)
    const { createXlsxWriter } = require('../../src/xlsx-writer') as typeof import('../../src/xlsx-writer')
    const atStart = loaded()
    const write = async (name: string, password?: string): Promise<void> => {
        const writer = createXlsxWriter(path.join(folder, name), { password, tempDir })
        await writer.writeChunk('<tr><td>caf\u00e9 &euro; &#128;</td></tr>')
        await writer.writeRows([{ cells: [{ value: 1 }] }])
        await writer.end()
    }
    await write('plain.xlsx')
    const afterPlain = loaded()

    const late = require.resolve('../../src/encrypted-sink')
    const failing = { get EncryptingSink(): never { throw new Error('the load failed') } }
    require.cache[late] = { id: late, filename: late, loaded: true, exports: failing } as unknown as NodeModule
    const before = fs.readFileSync(path.join(folder, 'plain.xlsx'))
    const message = errorOf(() => createXlsxWriter(path.join(folder, 'plain.xlsx'), { password: 'secret', tempDir }))
    const kept = before.equals(fs.readFileSync(path.join(folder, 'plain.xlsx')))
    const files = [fs.readdirSync(folder), fs.readdirSync(tempDir)]
    delete require.cache[late]

    await write('password.xlsx', 'secret')
    console.log(JSON.stringify({ atStart, afterPlain, message, kept, files, afterPassword: loaded() }))
}

void main()
