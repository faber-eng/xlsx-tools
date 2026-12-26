import { openWorkbook } from '../../index'

const count = (names: RegExp): number => Object.keys(require.cache).filter(file => names.test(file)).length
const loaded = (): number[] => [count(/[\\/]src[\\/]ods-/), count(/[\\/]src[\\/](encrypted-source|encryption-info)/), count(/[\\/]src[\\/]namespace-scanner/)]

async function main(): Promise<void> {
    const counts = [loaded()]
    for (const file of process.argv.slice(2)) {
        const workbook = await openWorkbook(file)
        await workbook.close()
        counts.push(loaded())
    }
    console.log(JSON.stringify(counts))
}

void main()
