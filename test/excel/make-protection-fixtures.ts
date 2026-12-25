import * as fs from 'fs'
import * as path from 'path'
import { createXlsxWriter, openTemplate, ProtectionAction, SheetProtection, XlsxWriter, XlsxWriterOptions } from '../../index'
import { colorPng } from '../support/real-image'

/** Writes the files for check-protection.ps1: node -r ts-node/register test/excel/make-protection-fixtures.ts <folder> */

const PASSWORD = 'edit 123'
const UNICODE_PASSWORD = 'p\u00e4ssw\u00f6rd \u20ac \u00df'

/** The property of `Worksheet.Protection` or of `Worksheet` for each action, and its value when the action is allowed. */
const PROPERTIES: Record<ProtectionAction, { property: string, allowed: boolean | number } | undefined> = {
    formatCells: { property: 'AllowFormattingCells', allowed: true },
    formatColumns: { property: 'AllowFormattingColumns', allowed: true },
    formatRows: { property: 'AllowFormattingRows', allowed: true },
    insertColumns: { property: 'AllowInsertingColumns', allowed: true },
    insertRows: { property: 'AllowInsertingRows', allowed: true },
    insertHyperlinks: { property: 'AllowInsertingHyperlinks', allowed: true },
    deleteColumns: { property: 'AllowDeletingColumns', allowed: true },
    deleteRows: { property: 'AllowDeletingRows', allowed: true },
    sort: { property: 'AllowSorting', allowed: true },
    autoFilter: { property: 'AllowFiltering', allowed: true },
    pivotTables: { property: 'AllowUsingPivotTables', allowed: true },
    editObjects: { property: 'ProtectDrawingObjects', allowed: false },
    editScenarios: { property: 'ProtectScenarios', allowed: false },
    selectLockedCells: undefined,
    selectUnlockedCells: undefined
}

interface Fixture {
    file: string
    openPassword?: string
    password?: string
    properties: Record<string, boolean | number>
    locked: string[]
    unlocked: string[]
    sort?: boolean
}

function properties(allow: SheetProtection['allow'] = {}): Record<string, boolean | number> {
    const result: Record<string, boolean | number> = { ProtectContents: true }
    for (const [action, known] of Object.entries(PROPERTIES)) {
        if (known === undefined) continue
        result[known.property] = allow[action as ProtectionAction] === true ? known.allowed : !known.allowed
    }
    return result
}

async function main(): Promise<void> {
    const folder = path.resolve(process.argv[2])
    fs.mkdirSync(folder, { recursive: true })
    const fixtures: Fixture[] = []
    const make = async (name: string, options: XlsxWriterOptions, fixture: Omit<Fixture, 'file'>, fill: (writer: XlsxWriter) => Promise<void>): Promise<void> => {
        const file = path.join(folder, name)
        fixtures.push({ file, ...fixture })
        const writer = createXlsxWriter(file, options)
        await fill(writer)
        await writer.end()
    }
    const table = (writer: XlsxWriter) => writer.writeObjects([{ name: 'b', amount: 2 }, { name: 'c', amount: 3 }, { name: 'a', amount: 1 }])

    await make('no-password.xlsx', { protection: true }, { properties: { ...properties(), EnableSelection: 0 }, locked: ['A2', 'B2'], unlocked: [] }, table)
    await make('password.xlsx', { protection: { password: UNICODE_PASSWORD } }, { password: UNICODE_PASSWORD, properties: properties(), locked: ['A2'], unlocked: [] }, table)
    await make('both-passwords.xlsx', { password: 'open 123', protection: { password: PASSWORD } }, { openPassword: 'open 123', password: PASSWORD, properties: properties(), locked: ['A2'], unlocked: [] }, table)

    for (const action of Object.keys(PROPERTIES) as ProtectionAction[]) {
        if (PROPERTIES[action] === undefined) continue
        const allow = { [action]: true }
        await make(`allow-${action}.xlsx`, { protection: { password: PASSWORD, allow } }, { password: PASSWORD, properties: properties(allow), locked: ['A2'], unlocked: [] }, table)
    }
    await make('deny-selectLockedCells.xlsx', { protection: { allow: { selectLockedCells: false } } }, { properties: { ...properties(), EnableSelection: 1 }, locked: ['A2'], unlocked: [] }, table)
    await make('deny-both-selects.xlsx', { protection: { allow: { selectLockedCells: false, selectUnlockedCells: false } } }, { properties: { ...properties(), EnableSelection: -4142 }, locked: ['A2'], unlocked: [] }, table)

    await make('unlocked.xlsx', { protection: { password: PASSWORD }, columns: [undefined, { locked: false, width: 14 }] },
        { password: PASSWORD, properties: properties(), locked: ['A1', 'A2', 'C2', 'A4', 'D5'], unlocked: ['B1', 'B2', 'B3', 'C3', 'A5', 'B5', 'C5', 'A6', 'B6', 'C6'] }, async writer => {
            await writer.writeHeader([{ cells: [{ value: 'name' }, { value: 'amount', type: 'number', style: { numberFormat: '#,##0.00' } }, { value: 'note' }, { value: 'x' }] }])
            await writer.writeRows([
                { cells: [{ value: 'a' }, { value: 1 }, { value: 'n' }] },
                { cells: [{ value: 'b' }, { value: 2 }, { value: 'free', style: { locked: false } }] }
            ])
            await writer.writeChunk('<tr><td>c</td><td data-locked="true">3</td></tr><tr data-locked="false"><td>d</td><td>4</td><td>e</td><td data-locked="true">f</td></tr>'
                + '<tr><td colspan="3" data-locked="false">wide</td></tr>')
            await writer.addImage(colorPng(30, 20, 1), { cell: 'F2' })
        })

    const range = (writer: XlsxWriter, locked: boolean) => writer.writeRows([
        { cells: [{ value: 3, style: { locked } }, { value: 'c', style: { locked } }] },
        { cells: [{ value: 1, style: { locked } }, { value: 'a', style: { locked } }] },
        { cells: [{ value: 2, style: { locked } }, { value: 'b', style: { locked } }] }
    ])
    await make('sort-locked.xlsx', { protection: { allow: { sort: true } } }, { properties: properties({ sort: true }), locked: ['A1'], unlocked: [], sort: false }, writer => range(writer, true))
    await make('sort-unlocked.xlsx', { protection: { allow: { sort: true } } }, { properties: properties({ sort: true }), locked: [], unlocked: ['A1'], sort: true }, writer => range(writer, false))
    await make('sort-unlocked-without-allow.xlsx', { protection: true }, { properties: properties(), locked: [], unlocked: ['A1'], sort: false }, writer => range(writer, false))

    // The object model refuses AutoFilter on each protected sheet, so a person must try the filter buttons.
    for (const allowed of [true, false]) {
        await make(allowed ? 'filter-allowed.xlsx' : 'filter-denied.xlsx', { protection: { allow: { autoFilter: allowed } }, autoFilter: true },
            { properties: properties({ autoFilter: allowed }), locked: ['A2'], unlocked: [] }, table)
    }

    const templateFile = path.join(folder, 'template.xlsx')
    fixtures.push({ file: templateFile, password: PASSWORD, properties: properties(), locked: ['B1'], unlocked: ['A2', 'A3'] })
    const source = path.join(folder, 'template-source.xlsx')
    const writer = createXlsxWriter(source, { protection: { password: PASSWORD } })
    await writer.writeRows([{ cells: [{ value: 'date' }, { value: 'fixed' }] }, { cells: [{ value: '{{date}}', type: 'text', style: { locked: false } }, { value: 'x' }] }])
    await writer.end()
    const template = await openTemplate(source)
    const filled = template.createWriter(templateFile)
    await filled.writeObjects([{ date: new Date(2026, 0, 1) }, { date: new Date(2026, 0, 2) }])
    await filled.end()
    await template.close()
    fs.rmSync(source)

    fs.writeFileSync(path.join(folder, 'manifest.json'), JSON.stringify(fixtures, null, 2))
}

main().catch(error => {
    console.error(error)
    process.exit(1)
})
