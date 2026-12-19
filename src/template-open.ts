import { RowInsertPlan, compileFormula } from './formula-references'
import { CompoundFile } from './cfb-reader'
import { BufferRandomAccess, FileRandomAccess } from './random-access'
import { DateStyleFlags } from './read-styles'
import { TemplateError } from './template-error'
import {
    AttributeScan, ContentTypesScan, FormulaTextScan, PlaceholderScan, StylesScan, TableScan, refuseCommentsBelow, scanPart
} from './template-package-scan'
import {
    DEFAULT_MAX_SOURCE_BYTES, DEFAULT_MAX_UNCOMPRESSED_BYTES, MAX_LISTED_NAMES, MarkerCell, TemplateAreaPlan, TemplatePlan, TemplateRowCell, TemplateSheetPlan
} from './template-plan'
import { RawTemplateCell, SheetScanResult, WorksheetScan, describeCell } from './template-sheet-scan'
import { parseRangeText } from './template-refs'
import { BufferByteSource, FileByteSource, StreamRegistry, ZipArchive } from './zip-reader'
import { ENCODING_SNIFF_BYTES, OpenedSource, detectSource } from './workbook-source'
import {
    Relationship, RelationshipsHandler, WorkbookHandler, directoryOf, relationshipsPartOf, resolveTarget
} from './xlsx-reader'
import { XlsxReadError } from './xlsx-read-error'
import { columnName, escapeXml } from './xml'

export interface TemplateAreaOption {
    table?: string
    sheet?: string
    cell?: string
}

export interface OpenTemplateOptions {
    /** The largest source in bytes. The default is 64 MiB. */
    maxSourceBytes?: number
    /** The most bytes that one pass over the template can inflate. The default is 256 MiB. Each fill has its own budget. */
    maxUncompressedBytes?: number
    /** The sheet to search for the area. The default is all sheets, in tab order. */
    sheet?: string
    /** Names the area: `{ table: 'Sales' }` or `{ sheet: 'Data', cell: 'A5' }`. The default is the row of `{{key}}` cells. */
    area?: TemplateAreaOption
}

const MAIN_TYPE_SUFFIX = 'spreadsheetml.sheet.main+xml'
const TEMPLATE_TYPE_SUFFIX = 'spreadsheetml.template.main+xml'
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const CHART_EX_TYPE = 'application/vnd.ms-office.chartex+xml'
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
const PIVOT_CACHE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml'
const WORKSHEET_REFUSED_RELATIONSHIPS = ['pivotTable', 'queryTable', 'oleObject', 'ctrlProp', 'control', 'activeXControl']

export function sheetKey(name: string): string {
    return name.toLowerCase()
}

/** The plan with one extra row at the area row. It tells which formulas depend on the row count. `threeDHit` marks a 3-D reference. */
export function hypotheticalPlan(plan: Pick<TemplatePlan, 'sheets' | 'area'>): RowInsertPlan {
    const result = new RowInsertPlan([{ row: plan.area.row, extra: 1 }], plan.area.sheetName)
    result.threeDIncludesTarget = threeDRule(plan.sheets, plan.area.sheetName)
    return result
}

export function threeDRule(sheets: readonly TemplateSheetPlan[], targetName: string): (first: string, last: string) => boolean {
    const order = new Map<string, number>()
    for (let index = 0; index < sheets.length; index++) order.set(sheetKey(sheets[index].name), index)
    const target = order.get(sheetKey(targetName)) as number
    return (first, last) => {
        const low = order.get(sheetKey(first))
        const high = order.get(sheetKey(last))
        if (low === undefined || high === undefined) return sheetKey(first) === sheetKey(targetName) || sheetKey(last) === sheetKey(targetName)
        return target >= Math.min(low, high) && target <= Math.max(low, high)
    }
}

function listNames(names: string[]): string {
    const shown = names.slice(0, MAX_LISTED_NAMES).join(', ')
    return names.length > MAX_LISTED_NAMES ? `${shown} and ${names.length - MAX_LISTED_NAMES} more` : shown
}

async function checkFormat(opened: OpenedSource): Promise<void> {
    const detected = detectSource(await opened.head(ENCODING_SNIFF_BYTES))
    if (detected.format === 'xlsx') return
    if (detected.format === 'xls') {
        const access = opened.buffer !== undefined ? new BufferRandomAccess(opened.buffer) : await FileRandomAccess.open(opened.path as string, opened.size)
        try {
            await CompoundFile.open(access)
        } finally {
            await access.close()
        }
    }
    throw new XlsxReadError('UNSUPPORTED', `The file is not an .xlsx or .xltx file (it looks like ${detected.format}). A template must be an .xlsx or .xltx file. Open the file in Excel and save it as .xlsx.`)
}

async function scanWorksheet(archive: ZipArchive, registry: StreamRegistry, part: string, scan: WorksheetScan): Promise<SheetScanResult> {
    await scanPart(archive, part, registry, scan)
    return scan.result
}

async function readRelationships(archive: ZipArchive, registry: StreamRegistry, part: string): Promise<Map<string, Relationship>> {
    const handler = new RelationshipsHandler()
    if (!(await scanPart(archive, part, registry, handler, false))) return new Map()
    return handler.relationships
}

interface AreaChoice {
    sheetIndex: number
    row: number
    kind: 'markers' | 'table' | 'cell'
    tablePart?: string
    firstColumn?: number
    lastColumn?: number
    tableColumns?: string[]
}

function noAreaError(): TemplateError {
    return new TemplateError('NO_AREA',
        'The template has no area to fill. The library looked for a row of {{key}} cells on all sheets and found none. ' +
        'Fix: type {{key}} in each column of one row, for example {{date}} in A5 and {{amount}} in B5. ' +
        "Or name the area: { area: { table: 'Sales' } } or { area: { sheet: 'Data', cell: 'A5' } }.")
}

function describeRows(rows: Map<string, MarkerCell[]>, sheets: readonly TemplateSheetPlan[]): string {
    const parts: string[] = []
    for (const [key, markers] of rows) {
        if (parts.length >= MAX_LISTED_NAMES) break
        const separator = key.indexOf(':')
        const sheet = sheets[Number(key.substring(0, separator))].name
        const keys: string[] = []
        for (let index = 0; index < markers.length && index < 4; index++) keys.push(`{{${markers[index].key}}}`)
        parts.push(`sheet "${sheet}" row ${key.substring(separator + 1)} (${keys.join(', ')}${markers.length > 4 ? ', ...' : ''})`)
    }
    return parts.join('; ')
}

function chooseMarkerArea(markerSheets: Map<number, MarkerCell[]>, sheets: readonly TemplateSheetPlan[], onlySheet: number | undefined): AreaChoice {
    const rows = new Map<string, MarkerCell[]>()
    for (const [sheetIndex, markers] of markerSheets) {
        if (onlySheet !== undefined && sheetIndex !== onlySheet) continue
        for (let index = 0; index < markers.length; index++) {
            const key = `${sheetIndex}:${markers[index].row}`
            const list = rows.get(key)
            if (list === undefined) rows.set(key, [markers[index]])
            else list.push(markers[index])
        }
    }
    if (rows.size === 0) throw noAreaError()
    let best = ''
    let bestCount = 0
    let tie = false
    for (const [key, list] of rows) {
        if (list.length > bestCount) {
            best = key
            bestCount = list.length
            tie = false
        } else if (list.length === bestCount) {
            tie = true
        }
    }
    if (tie) {
        throw new TemplateError('BAD_AREA',
            `The template has {{key}} cells in more than one row, and no row has more of them than the others: ${describeRows(rows, sheets)}. ` +
            "Fix: put the {{key}} cells of the area in one row, or name the area: { area: { table: 'Sales' } } or { area: { sheet: 'Data', cell: 'A5' } }. " +
            'The other {{key}} cells are then single values that you give in the option values of createWriter.')
    }
    const separator = best.indexOf(':')
    return { sheetIndex: Number(best.substring(0, separator)), row: Number(best.substring(separator + 1)), kind: 'markers' }
}

function buildCells(raw: RawTemplateCell[], firstColumn: number, lastColumn: number, sheetName: string, row: number): TemplateRowCell[] {
    const sorted = raw.slice().sort((left, right) => left.column - right.column)
    const cells: TemplateRowCell[] = []
    let nextColumn = firstColumn
    const fill = (until: number): void => {
        for (; nextColumn < until; nextColumn++) cells.push({ column: nextColumn, style: 0, kind: 'empty' })
    }
    for (let index = 0; index < sorted.length; index++) {
        const item = sorted[index]
        if (index > 0 && sorted[index - 1].column === item.column) continue
        if (item.column >= firstColumn && item.column <= lastColumn) fill(item.column)
        cells.push(templateCell(item, sheetName, row))
        if (item.column >= firstColumn && item.column <= lastColumn) nextColumn = item.column + 1
    }
    fill(lastColumn + 1)
    cells.sort((left, right) => left.column - right.column)
    return cells
}

function templateCell(item: RawTemplateCell, sheetName: string, row: number): TemplateRowCell {
    const where = describeCell(sheetName, row, item.column)
    if (item.marker !== undefined) return { column: item.column, style: item.style, kind: 'placeholder', key: item.marker }
    if (item.formula !== undefined) {
        if (item.formulaType === 'array') {
            const bounds = item.formulaRef === undefined ? undefined : parseRangeText(item.formulaRef)
            if (bounds === undefined || bounds.firstRow !== bounds.lastRow || bounds.firstColumn !== bounds.lastColumn) {
                throw new TemplateError('UNSUPPORTED_FEATURE', `The ${where} has an array formula over more than one cell. The library cannot repeat it. Fix: use a normal formula in the area row.`)
            }
        }
        return { column: item.column, style: item.style, kind: 'formula', formula: compileFormula(item.formula, true), arrayCell: item.formulaType === 'array' }
    }
    const type = item.type
    if (type === 'inlineStr' || type === 'str') {
        const text = type === 'inlineStr' ? item.inlineText : item.value
        if (text === '') return { column: item.column, style: item.style, kind: 'empty' }
        return { column: item.column, style: item.style, kind: 'constant', attributes: ' t="inlineStr"', body: `<is><t xml:space="preserve">${escapeXml(text)}</t></is>` }
    }
    if (item.value === '') return { column: item.column, style: item.style, kind: 'empty' }
    const attributes = type === '' || type === 'n' ? '' : ` t="${escapeXml(type)}"`
    return { column: item.column, style: item.style, kind: 'constant', attributes, body: `<v>${escapeXml(item.value)}</v>` }
}

function keyMap(cells: TemplateRowCell[], tableColumns: string[] | undefined, firstColumn: number): { keys: string[], keySlots: Map<string, number[]> } {
    const keySlots = new Map<string, number[]>()
    const keys: string[] = []
    const add = (key: string, slot: number): void => {
        const list = keySlots.get(key)
        if (list === undefined) {
            keySlots.set(key, [slot])
            keys.push(key)
        } else if (!list.includes(slot)) {
            list.push(slot)
        }
    }
    for (let slot = 0; slot < cells.length; slot++) {
        const cell = cells[slot]
        if (cell.kind === 'placeholder') add(cell.key as string, slot)
        if (tableColumns !== undefined) {
            const name = tableColumns[cell.column - firstColumn]
            if (name !== undefined && name !== '') add(name, slot)
        }
    }
    return { keys, keySlots }
}

export async function buildTemplatePlan(opened: OpenedSource, options: OpenTemplateOptions, registry: StreamRegistry): Promise<TemplatePlan> {
    await checkFormat(opened)
    const byteSource = opened.buffer !== undefined ? new BufferByteSource(opened.buffer) : await FileByteSource.open(opened.path as string)
    const archive = await ZipArchive.open(byteSource)
    await archive.validateForRawCopy()
    const maxUncompressed = options.maxUncompressedBytes ?? DEFAULT_MAX_UNCOMPRESSED_BYTES
    archive.limitInflatedBytes(maxUncompressed)

    const contentTypesPart = archive.find('[Content_Types].xml')
    if (contentTypesPart === undefined) throw new XlsxReadError('MISSING_PART', 'The part [Content_Types].xml is not in the file. The file is not an .xlsx file.')
    const contentTypes = new ContentTypesScan()
    await scanPart(archive, contentTypesPart.name, registry, contentTypes)

    const rootRelationships = await readRelationships(archive, registry, '_rels/.rels')
    let workbookPart: string | undefined
    for (const relationship of rootRelationships.values()) {
        if (!relationship.type.endsWith('/officeDocument') || relationship.external) continue
        if (relationship.type.startsWith('http://purl.oclc.org/ooxml')) {
            throw new XlsxReadError('UNSUPPORTED', 'The file uses Strict Open XML. A template must use the Transitional format. Open the file in Excel and save it as Excel Workbook (.xlsx).')
        }
        workbookPart = resolveTarget('', relationship.target)
        break
    }
    if (workbookPart === undefined) throw new XlsxReadError('MISSING_PART', 'The zip file is not an .xlsx file. It has no workbook relationship.')
    const workbookEntry = archive.find(workbookPart)
    if (workbookEntry === undefined) throw new XlsxReadError('MISSING_PART', `The workbook part ${workbookPart} is not in the file`)
    const mainType = contentTypes.overrides.get(workbookPart.toLowerCase()) ?? ''
    if (mainType.includes('macroEnabled') || archive.find('xl/vbaProject.bin') !== undefined) {
        throw new TemplateError('MACROS',
            'The template has macros (.xlsm or .xltm). The library does not write macros, and removing them without notice would break buttons. Fix: save the template as .xlsx or .xltx without macros.')
    }

    const workbook = new WorkbookHandler()
    await scanPart(archive, workbookEntry.name, registry, workbook)
    const workbookRelationshipsPart = relationshipsPartOf(workbookPart)
    const workbookRelationships = await readRelationships(archive, registry, workbookRelationshipsPart)
    const baseDirectory = directoryOf(workbookPart)
    const sheets: TemplateSheetPlan[] = []
    for (let index = 0; index < workbook.sheets.length; index++) {
        const item = workbook.sheets[index]
        const relationship = workbookRelationships.get(item.relationshipId)
        const part = relationship !== undefined && !relationship.external && relationship.type.endsWith('/worksheet') ? resolveTarget(baseDirectory, relationship.target) : undefined
        sheets.push({ name: item.name, index, part, state: item.state })
    }
    let sharedStringsPart: string | undefined
    let stylesPart: string | undefined
    let calcChainPart: string | undefined
    for (const relationship of workbookRelationships.values()) {
        if (relationship.external) continue
        const target = resolveTarget(baseDirectory, relationship.target)
        if (relationship.type.endsWith('/sharedStrings')) sharedStringsPart = target
        else if (relationship.type.endsWith('/styles')) stylesPart = target
        else if (relationship.type.endsWith('/calcChain')) calcChainPart = target
    }

    const placeholders = new PlaceholderScan()
    if (sharedStringsPart !== undefined) await scanPart(archive, sharedStringsPart, registry, placeholders, false)

    const worksheetIndexes: number[] = []
    for (let index = 0; index < sheets.length; index++) {
        if (sheets[index].part !== undefined) worksheetIndexes.push(index)
    }

    const explicit = await chooseExplicitArea(archive, registry, options, sheets, worksheetIndexes, contentTypes.overrides, baseDirectory)
    const markerSheets = new Map<number, MarkerCell[]>()
    const crossSheet = new Set<number>()
    let choice = explicit
    if (choice === undefined) {
        const budget = { used: 0 }
        for (let position = 0; position < worksheetIndexes.length; position++) {
            const index = worksheetIndexes[position]
            const scan = new WorksheetScan({ partName: sheets[index].part as string, sheetName: sheets[index].name, placeholders: placeholders.found, markerBudget: budget, hypothetical: undefined, isTarget: false, areaRow: undefined })
            const result = await scanWorksheet(archive, registry, sheets[index].part as string, scan)
            if (result.markers.length > 0) markerSheets.set(index, result.markers)
            if (result.crossSheetFormula) crossSheet.add(index)
        }
        const only = options.sheet === undefined ? undefined : sheetIndexByName(sheets, options.sheet, worksheetIndexes)
        choice = chooseMarkerArea(markerSheets, sheets, only)
    }

    const target = sheets[choice.sheetIndex]
    const draft = { sheets, area: { sheetName: target.name, row: choice.row } } as Pick<TemplatePlan, 'sheets' | 'area'>
    const hypothetical = hypotheticalPlan(draft)
    const budget = { used: 0 }
    const scanResults = new Map<number, SheetScanResult>()
    const affectedSheets = new Map<number, string>()
    for (let position = 0; position < worksheetIndexes.length; position++) {
        const index = worksheetIndexes[position]
        const isTarget = index === choice.sheetIndex
        if (!isTarget && explicit === undefined && !crossSheet.has(index)) continue
        const part = sheets[index].part as string
        const scan = new WorksheetScan({
            partName: part, sheetName: sheets[index].name, placeholders: placeholders.found, markerBudget: budget,
            hypothetical, isTarget, areaRow: isTarget ? choice.row : undefined
        })
        const result = await scanWorksheet(archive, registry, part, scan)
        scanResults.set(index, result)
        if (!isTarget && result.affected) affectedSheets.set(index, part)
        if (explicit !== undefined && result.markers.length > 0) markerSheets.set(index, result.markers)
    }

    const targetResult = scanResults.get(choice.sheetIndex) as SheetScanResult
    const targetPart = target.part as string
    const area = await resolveArea(archive, registry, choice, target, targetPart, targetResult, markerSheets)

    const singleSheets = new Map<number, MarkerCell[]>()
    const markerKeys = new Set<string>()
    for (const [sheetIndex, markers] of markerSheets) {
        const singles: MarkerCell[] = []
        for (let index = 0; index < markers.length; index++) {
            const marker = markers[index]
            if (sheetIndex === choice.sheetIndex && marker.row === choice.row) continue
            singles.push(marker)
            markerKeys.add(marker.key)
        }
        if (singles.length > 0) singleSheets.set(sheetIndex, singles)
    }

    const candidateParts = new Map<string, 'table' | 'chart' | 'drawing' | 'sheet'>()
    const otherSheetParts = new Map<number, string>()
    for (const [index, part] of affectedSheets) {
        candidateParts.set(part.toLowerCase(), 'sheet')
        otherSheetParts.set(index, part)
    }

    const targetRelationships = await readRelationships(archive, registry, relationshipsPartOf(targetPart))
    const targetDirectory = directoryOf(targetPart)
    const targetTables: string[] = []
    let targetDrawing: string | undefined
    for (const relationship of targetRelationships.values()) {
        if (relationship.external) continue
        const type = relationship.type.substring(relationship.type.lastIndexOf('/') + 1)
        const part = resolveTarget(targetDirectory, relationship.target)
        if (WORKSHEET_REFUSED_RELATIONSHIPS.includes(type)) {
            throw new TemplateError('UNSUPPORTED_FEATURE',
                `The sheet "${target.name}" has a ${type} (${part}), which is a pivot table, a query table, an OLE object or a form control. The library cannot move it when it adds rows. Fix: put the area on a sheet without it.`)
        }
        if (type === 'drawing') targetDrawing = part
        else if (type === 'table') targetTables.push(part)
        else if (type === 'comments') await scanPart(archive, part, registry, new AttributeScan('comment', 'ref', value => refuseCommentsBelow(part, value, area.row, target.name)), false)
        else if (type === 'threadedComment') await scanPart(archive, part, registry, new AttributeScan('threadedComment', 'ref', value => refuseCommentsBelow(part, value, area.row, target.name)), false)
    }
    if (targetDrawing !== undefined) candidateParts.set(targetDrawing.toLowerCase(), 'drawing')
    for (let index = 0; index < targetTables.length; index++) {
        const entry = archive.find(targetTables[index])
        if (entry === undefined) continue
        const scan = new TableScan()
        await scanPart(archive, entry.name, registry, scan)
        if (scan.tableType === 'queryTable') {
            throw new TemplateError('UNSUPPORTED_FEATURE', `The table ${scan.displayName} is a query table (it comes from outside data). The library cannot move it. Fix: convert the table to a normal table.`)
        }
        candidateParts.set(entry.name.toLowerCase(), 'table')
    }

    const formulaPlan = hypothetical
    const nameScan = new FormulaTextScan(new Set(['definedName']), formulaPlan, false, workbookEntry.name)
    await scanPart(archive, workbookEntry.name, registry, nameScan)
    for (const [part, type] of contentTypes.overrides) {
        if (type === TABLE_TYPE) {
            const entry = archive.find(part)
            if (entry === undefined || candidateParts.has(entry.name.toLowerCase())) continue
            const scan = new FormulaTextScan(new Set(['calculatedColumnFormula', 'totalsRowFormula']), formulaPlan, false, entry.name)
            await scanPart(archive, entry.name, registry, scan)
            if (scan.affected) candidateParts.set(entry.name.toLowerCase(), 'table')
        } else if (type === CHART_TYPE || type === CHART_EX_TYPE) {
            const entry = archive.find(part)
            if (entry === undefined) continue
            const scan = new FormulaTextScan(new Set(['f']), formulaPlan, false, entry.name)
            await scanPart(archive, entry.name, registry, scan)
            if (!scan.affected) continue
            if (type === CHART_EX_TYPE) {
                throw new TemplateError('UNSUPPORTED_FEATURE', `The chart ${entry.name} is a newer chart type (waterfall, histogram, funnel, map and others) that reads the sheet "${target.name}". The library cannot move its ranges. Fix: remove the chart or use a column, bar, line or pie chart.`)
            }
            candidateParts.set(entry.name.toLowerCase(), 'chart')
        } else if (type === PIVOT_CACHE_TYPE) {
            const entry = archive.find(part)
            if (entry === undefined) continue
            await scanPart(archive, entry.name, registry, new AttributeScan('worksheetSource', 'sheet', value => {
                if (sheetKey(value) === sheetKey(target.name)) {
                    throw new TemplateError('UNSUPPORTED_FEATURE', `The pivot table cache ${entry.name} reads the sheet "${target.name}". The library cannot move its source. Fix: use another sheet as the source, or remove the pivot table.`)
                }
            }))
        }
    }

    const wantedStyles = new Set<number>()
    for (let index = 0; index < area.cells.length; index++) wantedStyles.add(area.cells[index].style)
    for (const markers of singleSheets.values()) {
        for (let index = 0; index < markers.length; index++) wantedStyles.add(markers[index].style)
    }
    let styles: TemplatePlan['styles']
    if (stylesPart !== undefined && archive.find(stylesPart) !== undefined) {
        const scan = new StylesScan(wantedStyles)
        await scanPart(archive, stylesPart, registry, scan)
        styles = {
            part: archive.find(stylesPart)!.name, cellXfCount: scan.cellXfCount, maxNumberFormatId: scan.maxNumberFormatId,
            hasNumberFormats: scan.hasNumberFormats, dates: scan.dates as DateStyleFlags, rawXf: scan.rawXf
        }
    }

    return {
        archive, registry, maxUncompressedBytes: maxUncompressed,
        workbookPart: workbookEntry.name, workbookRelationshipsPart, contentTypesPart: contentTypesPart.name,
        sheets, area, styles,
        calcChainPart: calcChainPart === undefined ? undefined : archive.find(calcChainPart)?.name,
        templateMainType: mainType.endsWith(TEMPLATE_TYPE_SUFFIX) && !mainType.endsWith(MAIN_TYPE_SUFFIX),
        markerSheets: singleSheets, markerKeys, targetTables, targetDrawing, candidateParts, otherSheetParts
    }
}

function sheetIndexByName(sheets: readonly TemplateSheetPlan[], name: string, worksheetIndexes: readonly number[]): number {
    for (let position = 0; position < worksheetIndexes.length; position++) {
        const index = worksheetIndexes[position]
        if (sheetKey(sheets[index].name) === sheetKey(name)) return index
    }
    const names: string[] = []
    for (let position = 0; position < worksheetIndexes.length; position++) names.push(sheets[worksheetIndexes[position]].name)
    throw new TemplateError('NO_AREA', `The template has no sheet named "${name}". The sheets are: ${listNames(names)}.`)
}

async function chooseExplicitArea(
    archive: ZipArchive, registry: StreamRegistry, options: OpenTemplateOptions, sheets: readonly TemplateSheetPlan[], worksheetIndexes: readonly number[],
    overrides: Map<string, string>, baseDirectory: string
): Promise<AreaChoice | undefined> {
    const area = options.area
    if (area === undefined) return undefined
    if (area.table !== undefined) return findTable(archive, registry, area.table, sheets, worksheetIndexes, overrides)
    if (area.cell !== undefined) {
        const sheetName = area.sheet ?? options.sheet
        const index = sheetName === undefined ? worksheetIndexes[0] : sheetIndexByName(sheets, sheetName, worksheetIndexes)
        if (index === undefined) throw new TemplateError('NO_AREA', 'The template has no worksheet.')
        const bounds = parseRangeText(area.cell)
        if (bounds === undefined || bounds.firstColumn !== bounds.lastColumn || bounds.firstRow !== bounds.lastRow) {
            throw new TemplateError('NO_AREA', `The area cell "${area.cell}" is not a cell reference such as A5.`)
        }
        return { sheetIndex: index, row: bounds.firstRow, kind: 'cell', firstColumn: bounds.firstColumn }
    }
    void baseDirectory
    throw new TemplateError('NO_AREA', "The option area needs a table or a cell: { table: 'Sales' } or { sheet: 'Data', cell: 'A5' }.")
}

async function findTable(
    archive: ZipArchive, registry: StreamRegistry, name: string, sheets: readonly TemplateSheetPlan[], worksheetIndexes: readonly number[], overrides: Map<string, string>
): Promise<AreaChoice> {
    const owners = new Map<string, number>()
    for (let position = 0; position < worksheetIndexes.length; position++) {
        const index = worksheetIndexes[position]
        const part = sheets[index].part as string
        const relationships = await readRelationships(archive, registry, relationshipsPartOf(part))
        const directory = directoryOf(part)
        for (const relationship of relationships.values()) {
            if (!relationship.external && relationship.type.endsWith('/table')) owners.set(resolveTarget(directory, relationship.target).toLowerCase(), index)
        }
    }
    const names: string[] = []
    for (const [part, type] of overrides) {
        if (type !== TABLE_TYPE) continue
        const entry = archive.find(part)
        if (entry === undefined) continue
        const scan = new TableScan()
        await scanPart(archive, entry.name, registry, scan)
        names.push(scan.displayName)
        if (sheetKey(scan.displayName) !== sheetKey(name) && sheetKey(scan.name) !== sheetKey(name)) continue
        const sheetIndex = owners.get(entry.name.toLowerCase())
        if (sheetIndex === undefined) continue
        const bounds = parseRangeText(scan.ref)
        if (bounds === undefined) throw new TemplateError('NO_AREA', `The table ${scan.displayName} has the bad range "${scan.ref}".`)
        const row = bounds.firstRow + scan.headerRowCount
        if (row > bounds.lastRow - scan.totalsRowCount) {
            throw new TemplateError('NO_AREA', `The table ${scan.displayName} has no data row. The library repeats the first data row. Fix: add one data row to the table.`)
        }
        return { sheetIndex, row, kind: 'table', tablePart: entry.name, firstColumn: bounds.firstColumn, lastColumn: bounds.lastColumn, tableColumns: scan.columns }
    }
    throw new TemplateError('NO_AREA', `The template has no table named "${name}". ${names.length === 0 ? 'The file has no tables.' : `The tables are: ${listNames(names)}.`}`)
}

async function resolveArea(
    _archive: ZipArchive, _registry: StreamRegistry, choice: AreaChoice, target: TemplateSheetPlan, targetPart: string, result: SheetScanResult,
    markerSheets: Map<number, MarkerCell[]>
): Promise<TemplateAreaPlan> {
    const rowMarkers: MarkerCell[] = []
    const markers = markerSheets.get(choice.sheetIndex) ?? result.markers
    for (let index = 0; index < markers.length; index++) {
        if (markers[index].row === choice.row) rowMarkers.push(markers[index])
    }
    for (let index = 0; index < result.markers.length; index++) {
        const marker = result.markers[index]
        if (marker.row === choice.row && !rowMarkers.includes(marker) && !rowMarkers.some(item => item.column === marker.column)) rowMarkers.push(marker)
    }
    let firstColumn = choice.firstColumn
    let lastColumn = choice.lastColumn
    if (choice.kind === 'markers') {
        if (rowMarkers.length === 0) throw noAreaError()
        firstColumn = rowMarkers[0].column
        lastColumn = firstColumn
    }
    for (let index = 0; index < rowMarkers.length; index++) {
        firstColumn = Math.min(firstColumn as number, rowMarkers[index].column)
        lastColumn = Math.max(lastColumn ?? firstColumn as number, rowMarkers[index].column)
    }
    if (choice.kind === 'cell') {
        for (let index = 0; index < result.templateCells.length; index++) lastColumn = Math.max(lastColumn ?? 0, result.templateCells[index].column)
        lastColumn = Math.max(lastColumn ?? firstColumn as number, firstColumn as number)
    }
    const first = firstColumn as number
    const last = lastColumn as number
    const cells = buildCells(result.templateCells, first, last, target.name, choice.row)
    const { keys, keySlots } = keyMap(cells, choice.tableColumns, first)
    return {
        sheetIndex: choice.sheetIndex,
        sheetName: target.name,
        sheetPart: targetPart,
        row: choice.row,
        firstColumn: first,
        lastColumn: last,
        keys,
        kind: choice.kind,
        tablePart: choice.tablePart,
        cells,
        keySlots,
        merges: result.templateMerges,
        mergeCount: result.mergeCount,
        lastRow: Math.max(result.lastRow, choice.row),
        rowElementsBelow: result.rowElementsBelow,
        rowExists: result.templateRowSeen,
        previousRow: result.previousRow,
        hasKeys: keys.length > 0
    }
}

export function columnLetters(column: number): string {
    return columnName(column - 1)
}
