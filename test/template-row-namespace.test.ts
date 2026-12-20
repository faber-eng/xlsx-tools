import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { openTemplate, TemplateError, XlsxReadError } from '../index'
import { inline, MAIN_NS } from './support/build-template'
import { singleSheetPackage } from './support/malformed-sheets'

const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const ROW_AFTER = 'xl/worksheets/sheet1.xml has a row after the end of the sheet data'
const MARKER_ROW = `<row r="1">${inline('A1', '{{m}}')}</row>`

function sheet(rootAttributes: string, tail: string): Buffer {
    return singleSheetPackage(`<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" ${rootAttributes}><sheetData>${MARKER_ROW}</sheetData>${tail}</worksheet>`)
}

const EXCEL_ROOT = `xmlns:r="${REL}" xmlns:xdr="${XDR_NS}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:mc="${MC_NS}"`
const ANCHOR = '<anchor moveWithCells="1"><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></from>'
    + '<to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>'

function rejectsWith(source: Buffer, code: string, text: string): Promise<void> {
    return assert.rejects(openTemplate(source), (error: TemplateError) => {
        assert.equal(error.code, code, error.message)
        assert.ok(error.message.includes(text), error.message)
        return true
    })
}

test('a form control with an xdr:row anchor after the sheet data gives the controls error, not BAD_XML', async () => {
    const controls = `<controls><mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice Requires="x14"><control shapeId="1025" r:id="rId3" name="Button 1">`
        + `<controlPr defaultSize="0" print="0" autoFill="0" autoPict="0" macro="[0]!Button1_Click">${ANCHOR}</controlPr></control></mc:Choice></mc:AlternateContent></controls>`
    await rejectsWith(sheet(EXCEL_ROOT, controls), 'UNSUPPORTED_FEATURE', '(controls)')
})

test('an OLE object with an xdr:row anchor after the sheet data gives the OLE error, not BAD_XML', async () => {
    const ole = `<oleObjects><oleObject progId="Excel.Sheet.12" shapeId="1025" r:id="rId3"><objectPr defaultSize="0" r:id="rId4">${ANCHOR}</objectPr></oleObject></oleObjects>`
    await rejectsWith(sheet(EXCEL_ROOT, ole), 'UNSUPPORTED_FEATURE', '(oleObjects)')
})

test('a row of the main namespace after the sheet data is still BAD_XML', async () => {
    await assert.rejects(openTemplate(sheet('', '<row r="9"/>')), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message.includes(ROW_AFTER))
})

test('a row with a prefix of the main namespace after the sheet data is still BAD_XML', async () => {
    await assert.rejects(openTemplate(sheet(`xmlns:x="${MAIN_NS}"`, '<x:row r="9"/>')), (error: XlsxReadError) => error.code === 'BAD_XML' && error.message.includes(ROW_AFTER))
})
