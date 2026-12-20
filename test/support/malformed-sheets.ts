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
export const UNBOUND = `${PART} has an element or attribute with a prefix that is not bound`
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
    { label: 'element name with two colons', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}<x:a:b/></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'element name with a colon at the start', build: () => singleSheetPackage(`${SHEET_OPEN}<:row r="1"></:row></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'element name with a colon at the end', build: () => singleSheetPackage(`${SHEET_OPEN}<row: r="1"></row:></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'attribute name with a colon at the end', build: () => singleSheetPackage(`${SHEET_OPEN}<row a:="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'attribute name with a colon at the start', build: () => singleSheetPackage(`${SHEET_OPEN}<row :a="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'attribute name with two colons', build: () => singleSheetPackage(`${SHEET_OPEN}<row a:b:c="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'xmlns declaration with an empty prefix', build: () => singleSheetPackage(`${SHEET_OPEN}<row xmlns:="u">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`), message: NAME_MESSAGE },
    { label: 'end tag with a colon at the end', build: () => singleSheetPackage(`<?xml version="1.0"?><x:worksheet xmlns:x="${MAIN_NS}"><x:sheetData>${MARKER_ROW}</x:sheetData:></x:worksheet>`), message: END_MESSAGE },
    { label: 'element with a prefix that has no binding', build: () => singleSheetPackage(`${SHEET_OPEN}${MARKER_ROW}<q:foo/></sheetData></worksheet>`), message: UNBOUND },
    { label: 'attribute with a prefix that has no binding', build: () => singleSheetPackage(`${SHEET_OPEN}<row q:attr="1">${inline('A1', '{{m}}')}</row></sheetData></worksheet>`), message: UNBOUND },
    { label: 'prefix bound only in a sibling that is closed', build: () => singleSheetPackage(`${SHEET_OPEN}<row r="1" xmlns:q="u"><q:a/></row><row r="2"><q:b/>${inline('A2', '{{m}}')}</row></sheetData></worksheet>`), message: UNBOUND },
    { label: 'attribute prefix bound only in a sibling that is closed', build: () => singleSheetPackage(`${SHEET_OPEN}<row r="1" xmlns:q="u"></row><row r="2" q:b="1">${inline('A2', '{{m}}')}</row></sheetData></worksheet>`), message: UNBOUND },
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
    ['a prefix declared with xmlns:x and used by elements', `<?xml version="1.0"?><x:worksheet xmlns:x="${MAIN_NS}"><x:sheetData><x:row r="1">${inline('A1', '{{m}}').replace(/<(\/?)(c|is|t)\b/g, '<$1x:$2')}</x:row></x:sheetData></x:worksheet>`],
    ['xml:space and mc:Ignorable', `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:mc="urn:mc" mc:Ignorable="x" xml:space="preserve"><sheetData>${MARKER_ROW}</sheetData></worksheet>`],
    ['names with dots, hyphens, digits and non-ASCII letters', `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${MARKER_ROW}</sheetData><a.b-c1 d-e.f2="1" é="2"/></worksheet>`],
    ['a prefix declared on the same element', `${SHEET_OPEN}<q:a xmlns:q="u" q:b="1"/>${MARKER_ROW}</sheetData></worksheet>`],
    ['a prefix declared on an ancestor', `${SHEET_OPEN}<row r="1" xmlns:q="u"><q:a q:b="1"/>${inline('A1', '{{m}}')}</row></sheetData></worksheet>`],
    ['non-ASCII letters on both sides of the colon', `${SHEET_OPEN}${MARKER_ROW}<é:a xmlns:é="u" é:é="1" a:é="2" xmlns:a="v"/></sheetData></worksheet>`],
    ['white space and a comment before the root', `\n<!-- start -->\n<worksheet xmlns="${MAIN_NS}"><sheetData>${MARKER_ROW}</sheetData></worksheet>`]
]
