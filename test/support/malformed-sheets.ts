import { unzipSync, zipSync } from 'fflate'
import { readFileSync } from 'node:fs'
import * as path from 'node:path'
import { buildPackage, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS } from './build-template'

const WORKSHEET_TYPE = `${CT}.spreadsheetml.worksheet+xml`
const PART = 'xl/worksheets/sheet1.xml'

export function singleSheetPackage(sheetXml: string): Buffer {
    return buildPackage({
        overrides: { [PART]: WORKSHEET_TYPE },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            [PART]: sheetXml
        }
    })
}

const SHEET_OPEN = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>`
const MARKER_ROW = `<row r="1">${inline('A1', '{{m}}')}</row>`

export const FUZZ_SHEET = '<0><sheetData></><row><c t="inlineStr"><is><t>{{m}}</t></></c></sheetData></>'

/** A worksheet from the second fuzz run, put into the full template. It keeps the drawing and table relationships of the template. */
export function mutatedRealSheet(replaceBadBytes = false): Buffer {
    const files = unzipSync(fullTemplate())
    const content = readFileSync(path.join(__dirname, '..', 'fixtures', 'template', 'fuzz-mutated-sheet1.xml'))
    if (replaceBadBytes) {
        for (let index = 0; index < content.length; index++) {
            const byte = content[index]
            if (byte >= 0x80 || (byte < 0x20 && byte !== 9 && byte !== 10 && byte !== 13)) content[index] = 0x78
        }
    }
    files[PART] = content
    return Buffer.from(zipSync(files))
}

export interface MalformedCase {
    label: string
    build: () => Buffer
    message: string
}

const NAME_MESSAGE = `${PART} is not valid XML: an element or attribute name is not valid`
const END_MESSAGE = `${PART} is not valid XML: an end tag does not name the open element`
const ROOT_MESSAGE = `${PART} is not valid XML: the part has more than one root element`
const OUTSIDE_MESSAGE = `${PART} is not valid XML: text is outside the root element`

export const MALFORMED_CASES: MalformedCase[] = [
    { label: 'fuzz input of 77 bytes', build: () => singleSheetPackage(FUZZ_SHEET), message: NAME_MESSAGE },
    { label: 'fuzz input, a mutated real worksheet (bytes that are not UTF-8 come before the wrong end tag)', build: mutatedRealSheet, message: `${PART} is not valid XML: the part has bytes that are not UTF-8` },
    { label: 'fuzz input, a mutated real worksheet with the bad bytes replaced', build: () => mutatedRealSheet(true), message: END_MESSAGE },
    { label: 'empty end tag', build: () => singleSheetPackage(`${SHEET_OPEN}<row r="1"><c t="inlineStr"><is><t>{{m}}</t></is></c></></row></sheetData></worksheet>`), message: END_MESSAGE },
    { label: 'wrong end tag', build: () => singleSheetPackage(`${SHEET_OPEN}<row r="1"></c></row></sheetData></worksheet>`), message: END_MESSAGE },
    { label: 'end tag with the wrong case', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}</sheetdata></worksheet>`), message: END_MESSAGE },
    { label: 'element name that starts with a digit', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}</sheetData><0/></worksheet>`), message: NAME_MESSAGE },
    { label: 'attribute name that starts with a digit', build: () => singleSheetPackage(`${SHEET_OPEN}<row 1r="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'row after the end of the sheet data', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}</sheetData><row r="9"/></worksheet>`), message: `${PART} has a row after the end of the sheet data` },
    { label: 'sheet data not closed at the end of the part', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}`), message: `${PART} is not valid XML: the file ends before all elements close` },
    { label: 'sheet without the end of the sheet data', build: () => singleSheetPackage(`<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><dimension ref="A1"/></worksheet>`), message: `${PART} ends before the end of the sheet data` },
    { label: 'second root element', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}</sheetData></worksheet><worksheet/>`), message: ROOT_MESSAGE },
    { label: 'text after the root element', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}</sheetData></worksheet>text`), message: OUTSIDE_MESSAGE },
    { label: 'text before the root element', build: () => singleSheetPackage(`text<worksheet xmlns="${MAIN_NS}"><sheetData>${MARKER_ROW}</sheetData></worksheet>`), message: OUTSIDE_MESSAGE },
    { label: 'no root element', build: () => singleSheetPackage('<?xml version="1.0"?>'), message: `${PART} is not valid XML: the part has no root element` }
]

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const PREFIXED_SHEET = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" xmlns:x14ac="urn:x14ac" xmlns:x14="${X14}"><sheetPr/><sheetData><row r="1" x14ac:dyDescent="0.25">${inline('A1', '{{m}}')}</row></sheetData><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/><extLst><ext uri="{1}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{2}"/></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>`

export const ACCEPTED_SHEETS: [string, string][] = [
    ['prefixed attributes and elements, and self-closing tags', PREFIXED_SHEET],
    ['comments and processing instructions after the root', `${SHEET_OPEN}${MARKER_ROW}</sheetData></worksheet><!-- end --><?note x?>\n`],
    ['white space and a comment before the root', `\n<!-- start -->\n<worksheet xmlns="${MAIN_NS}"><sheetData>${MARKER_ROW}</sheetData></worksheet>`]
]
