import { openWorkbook } from '../../index'

const loaded = (): string[] => Object.keys(require.cache).filter(file => /[\\/]src[\\/](ods-|namespace-scanner)/.test(file))

async function main(): Promise<void> {
    const counts = [loaded().length]
    for (const file of process.argv.slice(2)) {
        const workbook = await openWorkbook(file)
        await workbook.close()
        counts.push(loaded().length)
    }
    console.log(JSON.stringify(counts))
}

void main()
