import * as fs from 'fs'
import * as path from 'path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { FormulaValue, createXlsxWriter } from '../../index'

interface Fixture {
    file: string
    valid: boolean
    arrays: { cell: string, address: string }[]
}

async function writeValid(file: string): Promise<void> {
    const writer = createXlsxWriter(file, { sheetName: 'Data' })
    await writer.writeRows([
        { cells: [{ value: 1 }, { value: null }, { value: new FormulaValue('A1:A3*2', 2, 'C1:C3') }, { value: null }, { value: new FormulaValue('SUM(A1:A3)', 6, 'E1') }] },
        { cells: [{ value: 2 }, { value: null }, { value: 4 }, { value: null }, { value: new FormulaValue('A1+1', 2) }] },
        { cells: [{ value: 3 }, { value: null }, { value: 6 }, { value: null }, { value: null }, { value: new FormulaValue('MMULT(A1:A2,TRANSPOSE(A1:A2))', 1, 'F3:G4') }, { value: 2 }] },
        { cells: [{ value: null }, { value: null }, { value: null }, { value: null }, { value: null }, { value: 2 }, { value: 4 }] }
    ])
    await writer.end()
}

function patchSheet(source: string, target: string, replace: (xml: string) => string): void {
    const parts = unzipSync(fs.readFileSync(source))
    parts['xl/worksheets/sheet1.xml'] = strToU8(replace(strFromU8(parts['xl/worksheets/sheet1.xml'])))
    fs.writeFileSync(target, zipSync(parts))
}

async function main(): Promise<void> {
    const folder = process.argv[2]
    fs.mkdirSync(folder, { recursive: true })
    const fixtures: Fixture[] = []
    const valid = path.join(folder, 'array-valid.xlsx')
    await writeValid(valid)
    fixtures.push({ file: valid, valid: true, arrays: [{ cell: 'C1', address: '$C$1:$C$3' }, { cell: 'E1', address: '$E$1' }, { cell: 'F3', address: '$F$3:$G$4' }] })

    const notTopLeft = path.join(folder, 'array-not-top-left.xlsx')
    patchSheet(valid, notTopLeft, xml => xml.replace('ref="C1:C3"', 'ref="B1:C3"'))
    fixtures.push({ file: notTopLeft, valid: false, arrays: [] })

    const overlap = path.join(folder, 'array-overlap.xlsx')
    patchSheet(valid, overlap, xml => xml.replace(/<c r="C2"[^>]*>(<v>4<\/v>)<\/c>/, '<c r="C2"><f t="array" ref="C2:C3">A2:A3*2</f>$1</c>'))
    fixtures.push({ file: overlap, valid: false, arrays: [] })

    const inside = path.join(folder, 'array-formula-inside.xlsx')
    patchSheet(valid, inside, xml => xml.replace(/(<c r="C2"[^>]*>)<v>4<\/v>/, '$1<f>1+3</f><v>4</v>'))
    fixtures.push({ file: inside, valid: false, arrays: [] })

    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
