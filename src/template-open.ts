import { compileFormula } from './formula-references'
import { CompoundFile } from './cfb-reader'
import { openAccess } from './xls-reader'
import { DateStyleFlags } from './read-styles'
import { TemplateError } from './template-error'
import {
    AttributeScan, ContentTypesScan, FormulaTextScan, HiddenNameScan, MainNamespaceScan, PlaceholderScan, StylesScan, TableScan, WellFormedScan, refuseCommentsBelow, scanPart
} from './template-package-scan'
import { HiddenNames, PlanSet, sheetKey, sheetMentionKeys } from './template-plan-set'
import {
    AreaChoice, AreaSheetPlan, DEFAULT_AREA_NAME, DEFAULT_MAX_SOURCE_BYTES, DEFAULT_MAX_UNCOMPRESSED_BYTES, MAX_AREAS, MAX_LISTED_NAMES, MarkerCell,
    TemplateAreaPlan, TemplateBase, TemplatePlan, TemplateRowCell, TemplateSheetPlan
} from './template-plan'
import { RawTemplateCell, SheetScanResult, WorksheetScan, describeCell } from './template-sheet-scan'
import { parseRangeText } from './template-refs'
import { BufferByteSource, ByteSource, FileByteSource, StreamRegistry, ZipArchive } from './zip-reader'
import { ENCODING_SNIFF_BYTES, OpenedSource, detectSource } from './workbook-source'
import {
    Relationship, RelationshipsHandler, WorkbookHandler, directoryOf, relationshipsPartOf, resolveTarget
} from './xlsx-reader'
import { XlsxReadError } from './xlsx-read-error'
import { ownText } from './own-text'
import { decodeEscapes } from './read-values'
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
    /** Copy external links, OLE objects, form controls and data connections as they are. The default is `false`: the template is refused with `ACTIVE_CONTENT`. */
    allowActiveContent?: boolean
    /**
     * The password of an encrypted template, 1 to 255 UTF-16 units. A template without encryption opens too, and the library then ignores the password.
     * The password does not prove who made the file: a person who can replace the file can put a file without encryption in its place.
     * The files that you fill from the template are not encrypted.
     */
    password?: string
}

const MAIN_TYPE_SUFFIX = 'spreadsheetml.sheet.main+xml'
const TEMPLATE_TYPE_SUFFIX = 'spreadsheetml.template.main+xml'
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const CHART_EX_TYPE = 'application/vnd.ms-office.chartex+xml'
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml'
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
const PIVOT_CACHE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml'
const WORKSHEET_REFUSED_RELATIONSHIPS = ['pivotTable', 'queryTable', 'oleObject', 'ctrlProp', 'control', 'activeXControl']
const ACTIVE_RELATIONSHIP_KINDS = new Set([
    'externallink', 'externallinkpath', 'oleobject', 'control', 'activexcontrol', 'ctrlprop', 'connections', 'querytable',
    'webextension', 'webextensiontaskpanes', 'xlmacrosheet', 'xlintlmacrosheet', 'dialogsheet', 'vbaproject'
])
const ACTIVE_PART_TYPES = new Set([
    'application/vnd.openxmlformats-officedocument.spreadsheetml.externallink+xml',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.querytable+xml',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml',
    'application/vnd.ms-office.activex+xml',
    'application/vnd.ms-office.activex',
    'application/vnd.ms-excel.macrosheet+xml',
    'application/vnd.ms-excel.intlmacrosheet+xml',
    'application/vnd.ms-office.webextension+xml',
    'application/vnd.ms-office.webextensiontaskpanes+xml',
    'application/vnd.ms-office.vbaproject'
])
const ACTIVE_PART_FOLDERS = ['xl/externallinks/', 'xl/activex/', 'xl/embeddings/', 'xl/querytables/', 'xl/macrosheets/', 'xl/dialogsheets/', 'xl/webextensions/']

const MAX_ACTIVE_NAMES = 10
const MAX_ACTIVE_OVERFLOW = 1000
const IMAGE_RELATIONSHIP_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const MAX_CONTENT_ID_TARGET = 1024
const FORBIDDEN_TARGET_CHARACTERS = /[\u0000-\u001f\u007f\\]/

function isContentIdPicture(type: string, target: string): boolean {
    return type === IMAGE_RELATIONSHIP_TYPE && target.length <= MAX_CONTENT_ID_TARGET &&
        target.substring(0, 4).toLowerCase() === 'cid:' && !FORBIDDEN_TARGET_CHARACTERS.test(target)
}

function listActiveNames(found: string[], more: number): string {
    const shown = found.join(', ')
    return more > 0 ? `${shown} and ${more} more` : shown
}

function listNames(names: string[]): string {
    const shown = names.slice(0, MAX_LISTED_NAMES).join(', ')
    return names.length > MAX_LISTED_NAMES ? `${shown} and ${names.length - MAX_LISTED_NAMES} more` : shown
}

function notTemplate(format: string): XlsxReadError {
    return new XlsxReadError('UNSUPPORTED', `The file is not an .xlsx or .xltx file (it looks like ${format}). A template must be an .xlsx or .xltx file. Open the file in Excel and save it as .xlsx.`)
}

/** The zip bytes of a template. An encrypted template gives a source that holds a handle and keys, so the caller closes it. */
async function templateByteSource(opened: OpenedSource, password: string | undefined): Promise<ByteSource> {
    const detected = detectSource(await opened.head(ENCODING_SNIFF_BYTES))
    if (detected.format === 'xlsx') return opened.buffer !== undefined ? new BufferByteSource(opened.buffer) : await FileByteSource.open(opened.path as string)
    if (detected.format !== 'xls') throw notTemplate(detected.format)
    const access = await openAccess(opened)
    try {
        const file = await CompoundFile.open(access)
        if (file.encryption === undefined) throw notTemplate(detected.format)
        const encrypted = await import('./encrypted-source')
        return await encrypted.EncryptedSource.open(access, file, password)
    } catch (error) {
        await access.close()
        throw error
    }
}

async function scanWorksheet(archive: ZipArchive, registry: StreamRegistry, part: string, scan: WorksheetScan): Promise<SheetScanResult> {
    await scanPart(archive, part, registry, scan)
    scan.assertComplete()
    return scan.result
}

async function readRelationships(archive: ZipArchive, registry: StreamRegistry, part: string): Promise<Map<string, Relationship>> {
    const handler = new RelationshipsHandler()
    if (!(await scanPart(archive, part, registry, handler, false))) return new Map()
    return handler.relationships
}

function noAreaError(): TemplateError {
    return new TemplateError('NO_AREA',
        'The template has no area to fill. The library looked for a row of {{key}} cells on all sheets and found none. ' +
        'Fix: type {{key}} in each column of one row, for example {{date}} in A5 and {{amount}} in B5. ' +
        "Or name the area: { area: { table: 'Sales' } } or { area: { sheet: 'Data', cell: 'A5' } }. " +
        'A {{key}} cell whose key is in the option values of createWriter is a single value, not part of an area.')
}

function describeRows(rows: Map<string, MarkerCell[]>, sheets: readonly TemplateSheetPlan[]): string {
    const parts: string[] = []
    for (const markers of rows.values()) {
        if (parts.length >= MAX_LISTED_NAMES) break
        const keys: string[] = []
        for (let index = 0; index < markers.length && index < 4; index++) keys.push(`{{${markers[index].key}}}`)
        parts.push(`sheet "${sheets[markers[0].sheetIndex].shownName}" row ${markers[0].row} (${keys.join(', ')}${markers.length > 4 ? ', ...' : ''})`)
    }
    return parts.join('; ')
}

/** The area name and the key of a marker such as `items.price`. A plain key has no area name. */
export function splitAreaKey(key: string): { name: string, key: string } | undefined {
    const dot = key.indexOf('.')
    if (dot <= 0 || dot === key.length - 1) return undefined
    return { name: key.substring(0, dot), key: key.substring(dot + 1) }
}

function hasValue(values: Record<string, unknown> | undefined, key: string): boolean {
    return values !== undefined && Object.prototype.hasOwnProperty.call(values, key) && values[key] !== undefined
}

/**
 * Picks the areas from the `{{key}}` cells. A key that is in `values` is a single value. `{{name.key}}` is a key of the area `name`. The other keys
 * belong to the default area. All markers of one area must be in one row. An explicit area option names the one area, and the other cells are single values.
 */
export function deriveAreas(base: TemplateBase, values: Record<string, unknown> | undefined): AreaChoice[] {
    if (base.explicit !== undefined) return [base.explicit]
    const groups = new Map<string, Map<string, MarkerCell[]>>()
    for (let index = 0; index < base.markers.length; index++) {
        const marker = base.markers[index]
        if (hasValue(values, marker.key) || (base.onlySheet !== undefined && marker.sheetIndex !== base.onlySheet)) continue
        const split = splitAreaKey(marker.key)
        const groupName = split === undefined ? '' : split.name
        let rows = groups.get(groupName)
        if (rows === undefined) {
            rows = new Map()
            groups.set(groupName, rows)
        }
        const rowKey = `${marker.sheetIndex}:${marker.row}`
        const list = rows.get(rowKey)
        if (list === undefined) rows.set(rowKey, [marker])
        else list.push(marker)
    }
    if (groups.size === 0) throw noAreaError()
    const choices: AreaChoice[] = []
    for (const [groupName, rows] of groups) {
        const label = groupName === '' ? DEFAULT_AREA_NAME : groupName
        if (rows.size > 1) {
            if (groupName === '') {
                throw new TemplateError('BAD_AREA',
                    `The template has {{key}} cells in more than one row that are not single values: ${describeRows(rows, base.sheets)}. The library cannot tell which row is the area. ` +
                    'Fix: give the single values in the option values of createWriter, or write the keys of an area as {{area.key}} (for example {{items.price}}), ' +
                    "or name the area: { area: { table: 'Sales' } } or { area: { sheet: 'Data', cell: 'A5' } }.")
            }
            throw new TemplateError('BAD_AREA',
                `The area "${label}" has {{${label}.key}} cells in more than one row: ${describeRows(rows, base.sheets)}. Fix: put all cells of one area in one row.`)
        }
        const first = rows.values().next().value as MarkerCell[]
        choices.push({ name: label, sheetIndex: first[0].sheetIndex, row: first[0].row, kind: 'markers' })
    }
    if (choices.length > MAX_AREAS) throw new XlsxReadError('LIMIT', `The template has more than ${MAX_AREAS} areas`)
    choices.sort((left, right) => left.sheetIndex - right.sheetIndex || left.row - right.row)
    for (let index = 0; index < choices.length; index++) {
        for (let other = index + 1; other < choices.length; other++) {
            if (choices[index].name === choices[other].name) {
                throw new TemplateError('BAD_AREA', `The template has two areas with the name "${choices[index].name}". Fix: use another name in the {{name.key}} cells.`)
            }
            if (choices[index].sheetIndex === choices[other].sheetIndex && choices[index].row === choices[other].row) {
                throw new TemplateError('BAD_AREA',
                    `The areas "${choices[index].name}" and "${choices[other].name}" are in the same row ${choices[index].row} of the sheet "${base.sheets[choices[index].sheetIndex].shownName}". ` +
                    'The library cannot fill areas that are side by side. Fix: put each area in its own rows.')
            }
        }
    }
    for (let index = 0; index < base.markers.length; index++) {
        const marker = base.markers[index]
        if (!hasValue(values, marker.key)) continue
        for (let area = 0; area < choices.length; area++) {
            if (choices[area].sheetIndex === marker.sheetIndex && choices[area].row === marker.row) {
                throw new TemplateError('BAD_AREA',
                    `The cell ${columnName(marker.column - 1)}${marker.row} on the sheet "${base.sheets[marker.sheetIndex].shownName}" has {{${marker.key}}}, a single value, in the row of the area "${choices[area].name}". ` +
                    'Fix: move the cell out of the area row, or remove the key from values.')
            }
        }
    }
    return choices
}

/** The `{{key}}` cells that are not in the rows of the areas. */
export function singleMarkers(base: TemplateBase, choices: readonly AreaChoice[]): MarkerCell[] {
    const singles: MarkerCell[] = []
    for (let index = 0; index < base.markers.length; index++) {
        const marker = base.markers[index]
        let inArea = false
        for (let area = 0; area < choices.length && !inArea; area++) inArea = choices[area].sheetIndex === marker.sheetIndex && choices[area].row === marker.row
        if (!inArea) singles.push(marker)
    }
    return singles
}

export function areaSignature(choices: readonly AreaChoice[]): string {
    let signature = ''
    for (let index = 0; index < choices.length; index++) signature += `${choices[index].name}|${choices[index].sheetIndex}|${choices[index].row};`
    return signature
}

function buildCells(raw: RawTemplateCell[], firstColumn: number, lastColumn: number, sheetName: string, row: number, keyPrefixLength: number): TemplateRowCell[] {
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
        cells.push(templateCell(item, sheetName, row, keyPrefixLength))
        if (item.column >= firstColumn && item.column <= lastColumn) nextColumn = item.column + 1
    }
    fill(lastColumn + 1)
    cells.sort((left, right) => left.column - right.column)
    return cells
}

function templateCell(item: RawTemplateCell, sheetName: string, row: number, keyPrefixLength: number): TemplateRowCell {
    const where = describeCell(sheetName, row, item.column)
    if (item.marker !== undefined) return { column: item.column, style: item.style, kind: 'placeholder', key: item.marker.substring(keyPrefixLength) }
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

/** Reads the package and finds every `{{key}}` cell. It does not need the values, so one template can make many different fills. */
export async function buildTemplateBase(opened: OpenedSource, options: OpenTemplateOptions, registry: StreamRegistry): Promise<TemplateBase> {
    const byteSource = await templateByteSource(opened, options.password)
    try {
        return await readTemplate(byteSource, options, registry)
    } catch (error) {
        await byteSource.close?.()
        throw error
    }
}

async function readTemplate(byteSource: ByteSource, options: OpenTemplateOptions, registry: StreamRegistry): Promise<TemplateBase> {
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
    const hiddenNames = new HiddenNameScan()
    await scanPart(archive, workbookEntry.name, registry, hiddenNames)
    await scanPart(archive, workbookEntry.name, registry, new MainNamespaceScan())
    for (const [part, type] of contentTypes.overrides) {
        if (type !== TABLE_TYPE) continue
        const entry = archive.find(part)
        if (entry === undefined) continue
        const table = new TableScan()
        await scanPart(archive, entry.name, registry, table)
        hiddenNames.observe(table.name)
        hiddenNames.observe(table.displayName)
    }
    for (const [part, type] of contentTypes.overrides) {
        if (type !== CHART_TYPE && type !== CHART_EX_TYPE && type !== DRAWING_TYPE) continue
        await scanPart(archive, part, registry, new WellFormedScan(), false)
    }
    const workbookRelationshipsPart = relationshipsPartOf(workbookPart)
    const workbookRelationships = await readRelationships(archive, registry, workbookRelationshipsPart)
    const baseDirectory = directoryOf(workbookPart)
    const sheets: TemplateSheetPlan[] = []
    for (let index = 0; index < workbook.sheets.length; index++) {
        const item = workbook.sheets[index]
        const relationship = workbookRelationships.get(item.relationshipId)
        const part = relationship !== undefined && !relationship.external && relationship.type.endsWith('/worksheet') ? resolveTarget(baseDirectory, relationship.target) : undefined
        sheets.push({ name: item.name, shownName: ownText(decodeEscapes(item.name)), index, part, state: item.state })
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

    if (stylesPart !== undefined) await scanPart(archive, stylesPart, registry, new MainNamespaceScan(), false)

    const placeholders = new PlaceholderScan()
    if (sharedStringsPart !== undefined) await scanPart(archive, sharedStringsPart, registry, placeholders, false)

    const worksheetIndexes: number[] = []
    for (let index = 0; index < sheets.length; index++) {
        if (sheets[index].part !== undefined) worksheetIndexes.push(index)
    }
    const onlySheet = options.sheet === undefined ? undefined : sheetIndexByName(sheets, options.sheet, worksheetIndexes)
    const explicit = await chooseExplicitArea(archive, registry, options, sheets, worksheetIndexes, contentTypes.overrides)

    const markers: MarkerCell[] = []
    const crossSheet = new Set<number>()
    const formulaSheets = new Set<number>()
    const budget = { used: 0 }
    const expandedBudget = { used: 0 }
    for (let position = 0; position < worksheetIndexes.length; position++) {
        const index = worksheetIndexes[position]
        const scan = new WorksheetScan({
            partName: sheets[index].part as string, sheetName: sheets[index].shownName, sheetIndex: index, placeholders: placeholders.found, markerBudget: budget, check: undefined, areaRows: undefined, maxExpandedChars: maxUncompressed, expandedBudget
        })
        const result = await scanWorksheet(archive, registry, sheets[index].part as string, scan)
        for (let item = 0; item < result.markers.length; item++) markers.push(result.markers[item])
        if (result.crossSheetFormula) crossSheet.add(index)
        if (result.hasFormula) formulaSheets.add(index)
    }

    return {
        archive, registry, maxUncompressedBytes: maxUncompressed,
        workbookPart: workbookEntry.name, workbookRelationshipsPart, contentTypesPart: contentTypesPart.name,
        sheets, stylesPart, contentTypeOverrides: contentTypes.overrides, placeholders: placeholders.found,
        calcChainPart: calcChainPart === undefined ? undefined : archive.find(calcChainPart)?.name,
        templateMainType: mainType.endsWith(TEMPLATE_TYPE_SUFFIX) && !mainType.endsWith(MAIN_TYPE_SUFFIX),
        markers, crossSheet, formulaSheets, firstHiddenName: hiddenNames.largest + 1, onlySheet, explicit
    }
}

/** Refuses active content (external links, OLE objects, controls, data connections, macro sheets, web extensions, links to other files) unless the caller allows it. */
export async function checkActiveContent(base: TemplateBase): Promise<void> {
    const found: string[] = []
    const listed = new Set<string>()
    const overflow = new Set<string>()
    const note = (text: string): void => {
        if (listed.has(text)) return
        if (found.length < MAX_ACTIVE_NAMES) {
            listed.add(text)
            found.push(text)
        } else if (overflow.size < MAX_ACTIVE_OVERFLOW) overflow.add(text)
    }
    for (const [part, type] of base.contentTypeOverrides) {
        if (ACTIVE_PART_TYPES.has(type.toLowerCase())) note(base.archive.find(part)?.name ?? part)
    }
    const entries = base.archive.entryList()
    const relationshipParts: string[] = []
    for (let index = 0; index < entries.length; index++) {
        const name = entries[index].name
        const lower = name.toLowerCase()
        if (lower === 'xl/connections.xml') note(name)
        else if (ACTIVE_PART_FOLDERS.some(folder => lower.startsWith(folder)) && !lower.endsWith('.rels')) note(name)
        if (lower.endsWith('.rels')) relationshipParts.push(name)
    }
    for (let index = 0; index < relationshipParts.length; index++) {
        const relationships = await readRelationships(base.archive, base.registry, relationshipParts[index])
        for (const relationship of relationships.values()) {
            const kind = relationship.type.substring(relationship.type.lastIndexOf('/') + 1)
            const lowerKind = kind.toLowerCase()
            if (ACTIVE_RELATIONSHIP_KINDS.has(lowerKind)) note(`${relationshipParts[index]} (${kind})`)
            else if (relationship.external && lowerKind !== 'hyperlink' && !isContentIdPicture(relationship.type, relationship.target)) note(`${relationshipParts[index]} (a link to ${relationship.target.substring(0, 80)})`)
        }
    }
    if (found.length > 0) {
        throw new TemplateError('ACTIVE_CONTENT',
            `The template has active content: ${listActiveNames(found, overflow.size)}. External links, OLE objects, form controls, data connections, macro sheets, web extensions and links to other files can read other files, call other computers or start programs when a person opens the output. ` +
            'Fix: remove them from the template. Or, when you trust the template, pass { allowActiveContent: true } to openTemplate. The library then copies them as they are.')
    }
}

export async function analyzeAreas(base: TemplateBase, choices: AreaChoice[]): Promise<TemplatePlan> {
    const { registry, sheets } = base
    const archive = base.archive.withInflateBudget(base.maxUncompressedBytes)
    const references = choices.map(choice => ({ sheetIndex: choice.sheetIndex, row: choice.row }))
    const hypothetical = new PlanSet(references, sheets, new HiddenNames(1))
    for (let index = 0; index < choices.length; index++) hypothetical.setExtra(index, 1)
    const dry = new PlanSet(references, sheets, new HiddenNames(1))

    const areasOfSheet = new Map<number, number[]>()
    for (let index = 0; index < choices.length; index++) {
        const list = areasOfSheet.get(choices[index].sheetIndex)
        if (list === undefined) areasOfSheet.set(choices[index].sheetIndex, [index])
        else list.push(index)
    }

    const partialSets = new Map<number, PlanSet>()
    const partialSetOf = (sheetIndex: number): PlanSet => {
        let set = partialSets.get(sheetIndex)
        if (set === undefined) {
            set = new PlanSet(references, sheets, new HiddenNames(1))
            for (let index = 0; index < choices.length; index++) if (choices[index].sheetIndex <= sheetIndex) set.setExtra(index, 1)
            partialSets.set(sheetIndex, set)
        }
        return set
    }

    const scanResults = new Map<number, SheetScanResult>()
    const expandedBudget = { used: 0 }
    const affectedSheets = new Map<number, string>()
    for (let index = 0; index < sheets.length; index++) {
        const part = sheets[index].part
        if (part === undefined) continue
        const areaIndexes = areasOfSheet.get(index)
        if (areaIndexes === undefined && !base.crossSheet.has(index)) continue
        const scan = new WorksheetScan({
            partName: part, sheetName: sheets[index].shownName, sheetIndex: index, placeholders: base.placeholders, markerBudget: { used: 0 },
            check: (text, where, rule) => (rule && areaIndexes !== undefined ? partialSetOf(index) : hypothetical).move(text, index, where, -1, false, rule) !== text,
            maxExpandedChars: base.maxUncompressedBytes as number, expandedBudget,
            areaRows: areaIndexes === undefined ? undefined : areaIndexes.map(area => choices[area].row)
        })
        const result = await scanWorksheet(archive, registry, part, scan)
        scanResults.set(index, result)
        if (areaIndexes === undefined && result.affected) affectedSheets.set(index, part)
    }

    const singles = singleMarkers(base, choices)
    const areas: TemplateAreaPlan[] = []
    for (let index = 0; index < choices.length; index++) {
        const choice = choices[index]
        const sheet = sheets[choice.sheetIndex]
        const result = scanResults.get(choice.sheetIndex) as SheetScanResult
        const rowIndexInSheet = (areasOfSheet.get(choice.sheetIndex) as number[]).indexOf(index)
        areas.push(resolveArea(choice, sheet, result, rowIndexInSheet))
    }

    for (let index = 0; index < areas.length; index++) {
        const area = areas[index]
        if (index > 0) dry.setExtra(index - 1, 0)
        for (let position = 0; position < area.cells.length; position++) {
            const cell = area.cells[position]
            if (cell.kind !== 'formula') continue
            dry.move(cell.formula!.text, area.sheetIndex, describeCell(area.sheetName, area.row, cell.column), index, true)
        }
    }

    const singleSheets = new Map<number, MarkerCell[]>()
    const markerKeys = new Set<string>()
    for (let index = 0; index < singles.length; index++) {
        const marker = singles[index]
        const list = singleSheets.get(marker.sheetIndex)
        if (list === undefined) singleSheets.set(marker.sheetIndex, [marker])
        else list.push(marker)
        markerKeys.add(marker.key)
    }

    const candidateParts = new Map<string, 'table' | 'chart' | 'drawing' | 'sheet'>()
    const partOwners = new Map<string, number>()
    const otherSheetParts = new Map<number, string>()
    for (let index = 0; index < sheets.length; index++) {
        const part = sheets[index].part
        if (part !== undefined && base.formulaSheets.has(index) && !areasOfSheet.has(index)) affectedSheets.set(index, part)
    }
    for (const [index, part] of affectedSheets) {
        candidateParts.set(part.toLowerCase(), 'sheet')
        otherSheetParts.set(index, part)
    }

    const areaSheets: AreaSheetPlan[] = []
    for (const [sheetIndex, areaIndexes] of areasOfSheet) {
        const sheet = sheets[sheetIndex]
        const part = sheet.part as string
        const result = scanResults.get(sheetIndex) as SheetScanResult
        const firstRow = areas[areaIndexes[0]].row
        const relationships = await readRelationships(archive, registry, relationshipsPartOf(part))
        const directory = directoryOf(part)
        const tables: string[] = []
        let drawing: string | undefined
        for (const relationship of relationships.values()) {
            if (relationship.external) continue
            const type = relationship.type.substring(relationship.type.lastIndexOf('/') + 1)
            const target = resolveTarget(directory, relationship.target)
            if (WORKSHEET_REFUSED_RELATIONSHIPS.includes(type)) {
                throw new TemplateError('UNSUPPORTED_FEATURE',
                    `The sheet "${sheet.shownName}" has a ${type} (${target}), which is a pivot table, a query table, an OLE object or a form control. The library cannot move it when it adds rows. Fix: put the area on a sheet without it.`)
            }
            if (type === 'drawing') drawing = target
            else if (type === 'table') tables.push(target)
            else if (type === 'comments') await scanPart(archive, target, registry, new AttributeScan('comment', 'ref', value => refuseCommentsBelow(target, value, firstRow, sheet.shownName)), false)
            else if (type === 'threadedComment') await scanPart(archive, target, registry, new AttributeScan('threadedComment', 'ref', value => refuseCommentsBelow(target, value, firstRow, sheet.shownName)), false)
        }
        if (drawing !== undefined) {
            candidateParts.set(drawing.toLowerCase(), 'drawing')
            partOwners.set(drawing.toLowerCase(), sheetIndex)
        }
        for (let index = 0; index < tables.length; index++) {
            const entry = archive.find(tables[index])
            if (entry === undefined) continue
            const scan = new TableScan()
            await scanPart(archive, entry.name, registry, scan)
            if (scan.tableType === 'queryTable') {
                throw new TemplateError('UNSUPPORTED_FEATURE', `The table ${scan.displayName} is a query table (it comes from outside data). The library cannot move it. Fix: convert the table to a normal table.`)
            }
            candidateParts.set(entry.name.toLowerCase(), 'table')
            partOwners.set(entry.name.toLowerCase(), sheetIndex)
        }
        let maxRow = result.lastRow
        for (let index = 0; index < areaIndexes.length; index++) maxRow = Math.max(maxRow, areas[areaIndexes[index]].row)
        areaSheets.push({
            sheetIndex, name: sheet.name, part, areas: areaIndexes, lastRow: maxRow, mergeCount: result.mergeCount,
            farMerges: result.farMerges, farValidations: result.farValidations, hyperlinkCount: result.hyperlinkCount, hyperlinkRanges: result.hyperlinkRanges, tables, drawing
        })
    }
    areaSheets.sort((left, right) => left.sheetIndex - right.sheetIndex)

    const nameScan = new FormulaTextScan(new Set(['definedName']), hypothetical, -1, base.workbookPart)
    await scanPart(archive, base.workbookPart, registry, nameScan)
    const areaSheetNames = new Set<string>()
    for (let index = 0; index < areaSheets.length; index++) areaSheetNames.add(sheetKey(areaSheets[index].name))
    const areaSheetKeys = sheetMentionKeys(areaSheets.map(sheet => sheet.name))
    for (const [part, type] of base.contentTypeOverrides) {
        if (type === TABLE_TYPE) {
            const entry = archive.find(part)
            if (entry === undefined) continue
            const scan = new FormulaTextScan(new Set(['calculatedColumnFormula', 'totalsRowFormula']), hypothetical, -1, entry.name)
            await scanPart(archive, entry.name, registry, scan)
            if (scan.affected) candidateParts.set(entry.name.toLowerCase(), 'table')
        } else if (type === CHART_TYPE || type === CHART_EX_TYPE) {
            const entry = archive.find(part)
            if (entry === undefined) continue
            const scan = new FormulaTextScan(new Set(['f']), hypothetical, -1, entry.name, areaSheetKeys, true)
            await scanPart(archive, entry.name, registry, scan)
            if (type === CHART_EX_TYPE && (scan.affected || scan.mentions)) {
                throw new TemplateError('UNSUPPORTED_FEATURE', `The chart ${entry.name} is a newer chart type (waterfall, histogram, funnel, map and others) that reads the sheet of an area. The library cannot move its ranges or drop its cached values. Fix: remove the chart or use a column, bar, line or pie chart.`)
            }
            if (!scan.affected && !scan.mentions) continue
            candidateParts.set(entry.name.toLowerCase(), 'chart')
        } else if (type === PIVOT_CACHE_TYPE) {
            const entry = archive.find(part)
            if (entry === undefined) continue
            await scanPart(archive, entry.name, registry, new AttributeScan('worksheetSource', 'sheet', value => {
                if (areaSheetNames.has(sheetKey(value))) {
                    throw new TemplateError('UNSUPPORTED_FEATURE', `The pivot table cache ${entry.name} reads the sheet "${value}", which has an area. The library cannot move its source. Fix: use another sheet as the source, or remove the pivot table.`)
                }
            }))
        }
    }

    const wantedStyles = new Set<number>()
    for (let index = 0; index < areas.length; index++) {
        for (let position = 0; position < areas[index].cells.length; position++) wantedStyles.add(areas[index].cells[position].style)
    }
    for (let index = 0; index < singles.length; index++) wantedStyles.add(singles[index].style)
    let styles: TemplatePlan['styles']
    if (base.stylesPart !== undefined && archive.find(base.stylesPart) !== undefined) {
        const scan = new StylesScan(wantedStyles)
        await scanPart(archive, base.stylesPart, registry, scan)
        styles = {
            part: archive.find(base.stylesPart)!.name, cellXfCount: scan.cellXfCount, maxNumberFormatId: scan.maxNumberFormatId,
            hasNumberFormats: scan.hasNumberFormats, dates: scan.dates as DateStyleFlags, rawXf: scan.rawXf, fonts: scan.fonts
        }
    }

    return { ...base, areas, areaSheets, styles, markerSheets: singleSheets, markerKeys, candidateParts, partOwners, otherSheetParts }
}

function resolveArea(choice: AreaChoice, target: TemplateSheetPlan, result: SheetScanResult, areaPosition: number): TemplateAreaPlan {
    const scan = result.areas[areaPosition]
    const markerCells: RawTemplateCell[] = []
    for (let index = 0; index < scan.cells.length; index++) {
        if (scan.cells[index].marker !== undefined) markerCells.push(scan.cells[index])
    }
    let firstColumn = choice.firstColumn
    let lastColumn = choice.lastColumn
    if (choice.kind === 'markers') {
        if (markerCells.length === 0) throw noAreaError()
        firstColumn = markerCells[0].column
        lastColumn = firstColumn
    }
    for (let index = 0; index < markerCells.length; index++) {
        firstColumn = Math.min(firstColumn as number, markerCells[index].column)
        lastColumn = Math.max(lastColumn ?? firstColumn as number, markerCells[index].column)
    }
    if (choice.kind === 'cell') {
        for (let index = 0; index < scan.cells.length; index++) lastColumn = Math.max(lastColumn ?? 0, scan.cells[index].column)
        lastColumn = Math.max(lastColumn ?? firstColumn as number, firstColumn as number)
    }
    const first = firstColumn as number
    const last = lastColumn as number
    const prefixLength = choice.kind === 'markers' && choice.name !== DEFAULT_AREA_NAME ? choice.name.length + 1 : 0
    const cells = buildCells(scan.cells, first, last, target.name, choice.row, prefixLength)
    const { keys, keySlots } = keyMap(cells, choice.tableColumns, first)
    return {
        name: choice.name,
        sheetIndex: choice.sheetIndex,
        sheetName: target.shownName,
        sheetPart: target.part as string,
        row: choice.row,
        firstColumn: first,
        lastColumn: last,
        keys,
        kind: choice.kind,
        tablePart: choice.tablePart,
        cells,
        keySlots,
        merges: scan.merges,
        rowsBelow: scan.rowsBelow,
        sharedMasters: scan.sharedMasters,
        rowExists: scan.seen,
        previousRow: scan.previousRow,
        hasKeys: keys.length > 0
    }
}

function sheetIndexByName(sheets: readonly TemplateSheetPlan[], name: string, worksheetIndexes: readonly number[]): number {
    for (let position = 0; position < worksheetIndexes.length; position++) {
        const index = worksheetIndexes[position]
        if (sheetKey(sheets[index].shownName) === sheetKey(name)) return index
    }
    const names: string[] = []
    for (let position = 0; position < worksheetIndexes.length; position++) names.push(sheets[worksheetIndexes[position]].shownName)
    throw new TemplateError('NO_AREA', `The template has no sheet named "${name}". The sheets are: ${listNames(names)}.`)
}

async function chooseExplicitArea(
    archive: ZipArchive, registry: StreamRegistry, options: OpenTemplateOptions, sheets: readonly TemplateSheetPlan[], worksheetIndexes: readonly number[],
    overrides: Map<string, string>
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
        return { name: DEFAULT_AREA_NAME, sheetIndex: index, row: bounds.firstRow, kind: 'cell', firstColumn: bounds.firstColumn }
    }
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
        if (scan.badRowCounts || row > bounds.lastRow - scan.totalsRowCount) {
            throw new TemplateError('NO_AREA', `The table ${scan.displayName} has no data row. The library repeats the first data row. Fix: add one data row to the table.`)
        }
        return { name: DEFAULT_AREA_NAME, sheetIndex, row, kind: 'table', tablePart: entry.name, firstColumn: bounds.firstColumn, lastColumn: bounds.lastColumn, tableColumns: scan.columns }
    }
    throw new TemplateError('NO_AREA', `The template has no table named "${name}". ${names.length === 0 ? 'The file has no tables.' : `The tables are: ${listNames(names)}.`}`)
}

export function columnLetters(column: number): string {
    return columnName(column - 1)
}
