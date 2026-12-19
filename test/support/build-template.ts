import { strToU8, zipSync } from 'fflate'
import { Writable } from 'stream'
import { createXlsxWriter, formula } from '../../index'

export function collect(): { stream: Writable, buffer: () => Buffer } {
    const chunks: Buffer[] = []
    const stream = new Writable({ write(chunk, _encoding, callback) { chunks.push(Buffer.from(chunk)); callback() } })
    return { stream, buffer: () => Buffer.concat(chunks) }
}

/** A template made with the library writer: title, header, the {{key}} row, a total row below. */
export async function simpleTemplate(): Promise<Buffer> {
    const sink = collect()
    const writer = createXlsxWriter(sink.stream, { sheetName: 'Data', autoWidth: false })
    await writer.writeRows([
        { cells: [{ value: 'Report' }] },
        { cells: [{ value: ' ' }] },
        { cells: [{ value: ' ' }] },
        { cells: [{ value: 'Date' }, { value: 'Item' }, { value: 'Qty' }, { value: 'Double' }] },
        { cells: [{ value: '{{date}}', type: 'text' }, { value: '{{item}}' }, { value: '{{qty}}' }, { value: null, formula: 'C5*2' }] },
        { cells: [{ value: 'Total' }, { value: null }, { value: null, formula: 'SUM(C5:C5)' }, { value: formula('SUM(D5:D5)') }] }
    ])
    await writer.end()
    return sink.buffer()
}

export const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
export const CT = 'application/vnd.openxmlformats-officedocument'

export interface PackageOptions {
    parts: Record<string, string>
    overrides?: Record<string, string>
    mainType?: string
}

/** Builds a zip from hand-written XML parts. The content types and the root relationships are added. */
export function buildPackage(options: PackageOptions): Buffer {
    let overrides = `<Override PartName="/xl/workbook.xml" ContentType="${options.mainType ?? `${CT}.spreadsheetml.sheet.main+xml`}"/>`
    for (const [part, type] of Object.entries(options.overrides ?? {})) overrides += `<Override PartName="/${part}" ContentType="${type}"/>`
    const files: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${overrides}</Types>`),
        '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
    }
    for (const [name, text] of Object.entries(options.parts)) files[name] = strToU8(text)
    return Buffer.from(zipSync(files))
}

export function rels(extra: string): string {
    return `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}">${extra}</Relationships>`
}

export function inline(reference: string, text: string, style = 0): string {
    return `<c r="${reference}" s="${style}" t="inlineStr"><is><t>${text}</t></is></c>`
}

export const STYLES = `<?xml version="1.0"?><styleSheet xmlns="${MAIN_NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment horizontal="center"/></xf></cellXfs></styleSheet>`

function anchor(row: number, id: number): string {
    return `<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + 3}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
}

export const FULL_SHEET1_HEAD = `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><dimension ref="A1:D6"/><sheetData>`

export interface FullTemplateOptions {
    mainType?: string
    sheet1Rows?: string
    sheet1Tail?: string
    extraParts?: Record<string, string>
    extraOverrides?: Record<string, string>
    sheet1Rels?: string
    styles?: string
    workbookNames?: string
    sheet2?: string
}

/** A template with a table, a chart, a drawing, conditional formats, validations, merges, names, a second sheet and a calcChain. */
export function fullTemplate(options: FullTemplateOptions = {}): Buffer {
    const rows = options.sheet1Rows ?? `<row r="1">${inline('A1', 'Report')}</row>`
        + `<row r="2" ht="20" customHeight="1">${inline('A2', 'Customer: {{customer}}')}${inline('C2', '{{customer}}')}</row>`
        + `<row r="4">${inline('A4', 'Date')}${inline('B4', 'Item')}${inline('C4', 'Qty')}${inline('D4', 'Double')}</row>`
        + `<row r="5" ht="18" customHeight="1">${inline('A5', '{{date}}', 1)}${inline('B5', '{{item}}')}${inline('C5', '{{qty}}')}<c r="D5" s="2"><f>C5*2</f></c><c r="E5"><v>7</v></c></row>`
        + `<row r="6">${inline('A6', 'Total')}<c r="C6"><f>SUM(C5:C5)</f></c><c r="D6"><f>$C$6+C6</f></c></row>`
    const tail = options.sheet1Tail ?? `</sheetData><mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="A6:B6"/></mergeCells>`
        + `<conditionalFormatting sqref="A5:C5"><cfRule type="expression" dxfId="0" priority="1"><formula>$C5&gt;$C$6</formula></cfRule></conditionalFormatting>`
        + `<dataValidations count="1"><dataValidation type="whole" sqref="C5"><formula1>0</formula1></dataValidation></dataValidations>`
        + `<drawing r:id="rId1"/><tableParts count="1"><tablePart r:id="rId2"/></tableParts></worksheet>`
    const sheet2 = options.sheet2 ?? `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData><row r="1"><c r="A1"><f>Data!C6*2</f></c><c r="B1"><f>SUM(Data!C5:C5)</f></c><c r="C1"><f>Data!C3</f></c></row></sheetData></worksheet>`
    const table = `<?xml version="1.0"?><table xmlns="${MAIN_NS}" id="1" name="Sales" displayName="Sales" ref="A4:C5"><autoFilter ref="A4:C5"/><tableColumns count="3"><tableColumn id="1" name="date"/><tableColumn id="2" name="item"/><tableColumn id="3" name="qty"/></tableColumns></table>`
    const chart = `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>Data!$C$5:$C$5</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:ser><c:val><c:numRef><c:f>Data!$C$1:$C$3</c:f><c:numCache><c:ptCount val="1"/></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
    const drawing = `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}">${anchor(0, 2)}${anchor(7, 3)}</xdr:wsDr>`
    return buildPackage({
        mainType: options.mainType,
        overrides: {
            'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml`,
            'xl/worksheets/sheet2.xml': `${CT}.spreadsheetml.worksheet+xml`,
            'xl/styles.xml': `${CT}.spreadsheetml.styles+xml`,
            'xl/tables/table1.xml': `${CT}.spreadsheetml.table+xml`,
            'xl/charts/chart1.xml': `${CT}.drawingml.chart+xml`,
            'xl/drawings/drawing1.xml': `${CT}.drawing+xml`,
            'xl/calcChain.xml': `${CT}.spreadsheetml.calcChain+xml`,
            ...options.extraOverrides
        },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Summary" sheetId="2" r:id="rId2"/></sheets><definedNames>${options.workbookNames ?? '<definedName name="Total">Data!$C$6</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$6</definedName><definedName name="Header">Data!$A$1:$D$4</definedName>'}</definedNames><calcPr calcId="191029"/></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL_NS}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${REL_NS}/styles" Target="styles.xml"/><Relationship Id="rId4" Type="${REL_NS}/calcChain" Target="calcChain.xml"/>`),
            'xl/worksheets/sheet1.xml': FULL_SHEET1_HEAD + rows + tail,
            'xl/worksheets/sheet2.xml': sheet2,
            'xl/worksheets/_rels/sheet1.xml.rels': rels(options.sheet1Rels ?? `<Relationship Id="rId1" Type="${REL_NS}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="${REL_NS}/table" Target="../tables/table1.xml"/>`),
            'xl/styles.xml': options.styles ?? STYLES,
            'xl/tables/table1.xml': table,
            'xl/charts/chart1.xml': chart,
            'xl/drawings/drawing1.xml': drawing,
            'xl/drawings/_rels/drawing1.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/chart" Target="../charts/chart1.xml"/>`),
            'xl/calcChain.xml': `<?xml version="1.0"?><calcChain xmlns="${MAIN_NS}"><c r="D5" i="1"/></calcChain>`,
            'docProps/app.xml': '<?xml version="1.0"?><Properties/>',
            ...options.extraParts
        }
    })
}

/** A template with two areas on one sheet, a total above the first area (a hidden name) and a total below each area. */
export function twoAreaTemplate(): Buffer {
    const rows = `<row r="1"><c r="A1"><f>SUM(B5:B5)+SUM(B10:B10)</f></c></row>`
        + `<row r="5">${inline('A5', '{{sales.item}}')}${inline('B5', '{{sales.amount}}')}<c r="C5"><f>B5/$B$6</f></c></row>`
        + `<row r="6">${inline('A6', 'Sales total')}<c r="B6"><f>SUM(B5:B5)</f></c></row>`
        + `<row r="10">${inline('A10', '{{costs.item}}')}${inline('B10', '{{costs.amount}}')}</row>`
        + `<row r="11">${inline('A11', 'Costs total')}<c r="B11"><f>SUM(B10:B10)</f></c></row>`
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}"><sheetData>${rows}</sheetData></worksheet>`
        }
    })
}
