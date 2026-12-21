import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { openTemplate, readRows, XlsxReadError } from '../index'
import { buildPackage, inline, MAIN_NS, rels, REL_NS } from './support/build-template'

const SHEET = 'xl/worksheets/sheet1.xml'
const WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
const CENTRAL_SIGNATURE = 0x02014b50

function sheetXml(badRow: boolean, fillerRows: number): string {
    let rows = `<row r="1">${inline('A1', '{{m}}')}</row>`
    if (badRow) rows += '<row r="99999999"><c r="A2"><v>1</v></c></row>'
    for (let index = 0; index < fillerRows; index++) rows += `<row r="${index + 3}"><c r="A${index + 3}"><v>${index}</v></c></row>`
    return `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${rows}</sheetData></worksheet>`
}

function workbookPackage(sheet: string): Buffer {
    return buildPackage({
        overrides: { [SHEET]: WORKSHEET_TYPE },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            [SHEET]: sheet
        }
    })
}

/** Changes the CRC-32, or the declared size, of one entry in the central directory and in its local header. */
function damage(zip: Buffer, name: string, change: { crc?: boolean, size?: number }): Buffer {
    const result = Buffer.from(zip)
    for (let offset = 0; offset + 46 <= result.length; offset++) {
        if (result.readUInt32LE(offset) !== CENTRAL_SIGNATURE) continue
        const nameLength = result.readUInt16LE(offset + 28)
        if (result.toString('utf8', offset + 46, offset + 46 + nameLength) !== name) continue
        const local = result.readUInt32LE(offset + 42)
        if (change.crc === true) {
            const crc = (result.readUInt32LE(offset + 16) ^ 0x5a5a5a5a) >>> 0
            result.writeUInt32LE(crc, offset + 16)
            result.writeUInt32LE(crc, local + 14)
        }
        if (change.size !== undefined) {
            result.writeUInt32LE(change.size, offset + 24)
            result.writeUInt32LE(change.size, local + 22)
        }
        return result
    }
    throw new Error(`no entry ${name}`)
}

async function readCode(source: Buffer, stopAfter?: number): Promise<string> {
    try {
        let count = 0
        for await (const row of readRows(source)) {
            assert.ok(row)
            if (stopAfter !== undefined && ++count >= stopAfter) break
        }
        return 'ok'
    } catch (error) {
        if (error instanceof XlsxReadError) return error.code
        throw error
    }
}

async function openCode(source: Buffer): Promise<string> {
    try {
        const template = await openTemplate(source)
        await template.close()
        return 'ok'
    } catch (error) {
        if (error instanceof XlsxReadError || (error as { code?: string }).code !== undefined) return (error as { code: string }).code
        throw error
    }
}

const SMALL = 0
const LARGE = 12000

test('the large sheet of these tests is more than 4 inflate chunks', () => {
    assert.ok(Buffer.byteLength(sheetXml(true, LARGE)) > 4 * 65536)
})

test('a bad row in an entry with a good CRC-32 gives the error of the row', async () => {
    for (const filler of [SMALL, LARGE]) {
        const source = workbookPackage(sheetXml(true, filler))
        assert.equal(await readCode(source), 'BAD_VALUE', `read ${filler}`)
        assert.equal(await openCode(source), 'BAD_VALUE', `open ${filler}`)
    }
})

test('a bad row in an entry with a bad CRC-32 gives BAD_ZIP, also when the row is in the first of many chunks', async () => {
    for (const filler of [SMALL, LARGE]) {
        const source = damage(workbookPackage(sheetXml(true, filler)), SHEET, { crc: true })
        assert.equal(await readCode(source), 'BAD_ZIP', `read ${filler}`)
        assert.equal(await openCode(source), 'BAD_ZIP', `open ${filler}`)
    }
})

test('an entry with a bad CRC-32 and no other problem gives BAD_ZIP, as before', async () => {
    const source = damage(workbookPackage(sheetXml(false, LARGE)), SHEET, { crc: true })
    assert.equal(await readCode(source), 'BAD_ZIP')
    assert.equal(await openCode(source), 'BAD_ZIP')
})

test('a caller that stops early does not read the rest of a damaged entry', async () => {
    const source = damage(workbookPackage(sheetXml(false, LARGE)), SHEET, { crc: true })
    assert.equal(await readCode(source, 1), 'ok')
})

test('a size limit during the read of the rest keeps the error of the data', async () => {
    const sheet = sheetXml(true, LARGE)
    const source = damage(workbookPackage(sheet), SHEET, { crc: true, size: 3 * 65536 })
    assert.equal(await readCode(source), 'BAD_VALUE')
    assert.equal(await openCode(source), 'BAD_VALUE')
})
