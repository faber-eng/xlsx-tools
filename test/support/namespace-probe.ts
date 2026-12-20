import { buildPackage, CT, inline, MAIN_NS, rels, REL_NS } from './build-template'

/** A sheet with `depth` nested elements after `sheetData`. Each one declares `declarations` prefixes. */
export function nestedNamespaceTemplate(depth: number, declarations: number): Buffer {
    let declared = ''
    for (let index = 0; index < declarations; index++) declared += ` xmlns:p${index}="urn:z"`
    const open = `<extLst${declared}>`.repeat(depth)
    const close = '</extLst>'.repeat(depth)
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1">${inline('A1', '{{m}}')}</row></sheetData>${open}${close}</worksheet>`
        }
    })
}
