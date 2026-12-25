import { MAX_FORMULA_CHARS } from './formula-references'
import { PlanSet, mentionsSheet } from './template-plan-set'
import { MAX_NAME_FORMULA_CHARS, RawXf, TemplatePlan } from './template-plan'
import { XlsxReadError } from './xlsx-read-error'
import { moveRangeList, movedRow } from './template-refs'
import { XmlRewriteHandler, XmlTagEdit } from './xml-rewriter'
import { XmlAttributes } from './xml-scanner'
import { decodeEscapes } from './read-values'
import { escapeForms, escapeXml } from './xml'

export const SHEET_MAIN_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'

const CALC_PR_FOLLOWERS = new Set([
    'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'
])
const CHART_CACHES = new Set(['numCache', 'strCache', 'multiLvlStrCache'])
const SERIES_DATA = new Set(['val', 'cat', 'xVal', 'yVal', 'bubbleSize'])
const CHART_REFERENCES = new Set(['numRef', 'strRef', 'multiLvlStrRef'])

function formulaMover(set: PlanSet, owner: number, where: string, maxChars: number, onChange?: () => void): (text: string) => string {
    return text => {
        if (text.length === 0) return text
        if (text.length > maxChars) throw new XlsxReadError('LIMIT', `A formula in ${where} is longer than ${maxChars} characters`)
        const moved = set.move(text, owner, `part ${where}`)
        if (moved !== text) onChange?.()
        return moved
    }
}

export function contentTypesFix(plan: TemplatePlan): XmlRewriteHandler {
    const calcChain = plan.calcChainPart === undefined ? undefined : `/${plan.calcChainPart}`.toLowerCase()
    const workbook = `/${plan.workbookPart}`.toLowerCase()
    return {
        open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name !== 'Override') return
            const part = (attributes.get('PartName') ?? '').toLowerCase()
            if (calcChain !== undefined && part === calcChain) edit.drop()
            else if (plan.templateMainType && part === workbook) edit.setAttribute('ContentType', SHEET_MAIN_TYPE)
        }
    }
}

export function workbookRelationshipsFix(): XmlRewriteHandler {
    return {
        open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name === 'Relationship' && (attributes.get('Type') ?? '').endsWith('/calcChain')) edit.drop()
        }
    }
}

export function workbookFix(set: PlanSet, where: string): XmlRewriteHandler {
    let calcSeen = false
    let namesWritten = set.names.definitions.length === 0
    const move = formulaMover(set, -1, where, MAX_NAME_FORMULA_CHARS)
    const hiddenXml = (): string => {
        let xml = ''
        const definitions = set.names.definitions
        for (let index = 0; index < definitions.length; index++) {
            xml += `<definedName name="${definitions[index].name}" hidden="1">${escapeXml(set.move(definitions[index].reference, -1, 'a hidden name'))}</definedName>`
        }
        return xml
    }
    const writeNamesBefore = (edit: XmlTagEdit): void => {
        if (namesWritten) return
        namesWritten = true
        edit.insertBefore(`<definedNames>${hiddenXml()}</definedNames>`)
    }
    return {
        open(name: string, _attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name === 'definedName') {
                edit.transformContent(move, MAX_NAME_FORMULA_CHARS + 1)
            } else if (name === 'calcPr') {
                writeNamesBefore(edit)
                calcSeen = true
                edit.setAttribute('fullCalcOnLoad', '1')
            } else if (!calcSeen && CALC_PR_FOLLOWERS.has(name)) {
                writeNamesBefore(edit)
                calcSeen = true
                edit.insertBefore('<calcPr fullCalcOnLoad="1"/>')
            }
        },
        close(name: string, edit: XmlTagEdit): void {
            if (name === 'definedNames' && !namesWritten) {
                namesWritten = true
                edit.insertBefore(hiddenXml())
            } else if (name === 'workbook') {
                writeNamesBefore(edit)
                if (!calcSeen) {
                    calcSeen = true
                    edit.insertBefore('<calcPr fullCalcOnLoad="1"/>')
                }
            }
        }
    }
}

export interface DerivedStyle {
    base: number
    numberFormatId: number
}

export function derivedXfXml(raw: RawXf, numberFormatId: number): string {
    let xml = '<xf'
    let hasFormat = false
    let hasApply = false
    for (let index = 0; index < raw.attributes.length; index++) {
        const [name, value] = raw.attributes[index]
        if (name === 'numFmtId') {
            xml += ` numFmtId="${numberFormatId}"`
            hasFormat = true
        } else if (name === 'applyNumberFormat') {
            xml += ' applyNumberFormat="1"'
            hasApply = true
        } else {
            xml += ` ${name}="${escapeXml(value)}"`
        }
    }
    if (!hasFormat) xml += ` numFmtId="${numberFormatId}"`
    if (!hasApply) xml += ' applyNumberFormat="1"'
    return raw.children === '' ? `${xml}/>` : `${xml}>${raw.children}</xf>`
}

export function stylesFix(formats: { id: number, code: string }[], derivedXfs: string[], hasNumberFormats: boolean): XmlRewriteHandler {
    let formatsXml = ''
    for (let index = 0; index < formats.length; index++) formatsXml += `<numFmt numFmtId="${formats[index].id}" formatCode="${escapeXml(formats[index].code)}"/>`
    let xfsXml = ''
    for (let index = 0; index < derivedXfs.length; index++) xfsXml += derivedXfs[index]
    let formatsWritten = !hasNumberFormats && formats.length === 0
    return {
        open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name === 'numFmts' && formats.length > 0) {
                edit.setAttribute('count', String((Number(attributes.get('count') ?? 0) || 0) + formats.length))
                formatsWritten = true
            } else if (name === 'cellXfs' && derivedXfs.length > 0) {
                edit.setAttribute('count', String((Number(attributes.get('count') ?? 0) || 0) + derivedXfs.length))
            } else if (name === 'fonts' && !formatsWritten && !hasNumberFormats) {
                formatsWritten = true
                edit.insertBefore(`<numFmts count="${formats.length}">${formatsXml}</numFmts>`)
            }
        },
        close(name: string, edit: XmlTagEdit): void {
            if (name === 'numFmts' && formats.length > 0) edit.insertBefore(formatsXml)
            else if (name === 'cellXfs' && derivedXfs.length > 0) edit.insertBefore(xfsXml)
        }
    }
}

export function tableFix(set: PlanSet, ownerSheet: number, where: string): XmlRewriteHandler {
    const move = formulaMover(set, ownerSheet, where, MAX_FORMULA_CHARS)
    const plan = ownerSheet >= 0 ? set.planOf(ownerSheet) : undefined
    return {
        open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (plan === undefined) {
                if (name === 'calculatedColumnFormula' || name === 'totalsRowFormula') edit.transformContent(move, MAX_FORMULA_CHARS + 1)
                return
            }
            switch (name) {
                case 'table': case 'autoFilter': case 'sortState': case 'sortCondition': {
                    const ref = attributes.get('ref')
                    if (ref === undefined) break
                    const moved = moveRangeList(ref, plan)
                    if (moved !== '') {
                        if (moved !== ref) edit.setAttribute('ref', moved)
                    } else if (name === 'table') {
                        throw new XlsxReadError('LIMIT', `The table in ${where} lies below the last row after the rows move. Fix: move the table up in the template.`)
                    } else {
                        edit.drop()
                    }
                    break
                }
                case 'calculatedColumnFormula': case 'totalsRowFormula':
                    edit.transformContent(move, MAX_FORMULA_CHARS + 1)
                    break
            }
        }
    }
}

/**
 * Moves the ranges of a chart. A reference that reads a sheet with an area loses its cached values, whether its range moves or not, because the
 * rows of the area change. In the data of a series (`val`, `cat`, `xVal`, `yVal`, `bubbleSize`), a single cell on the area row grows with the area:
 * Excel writes the series of a table with one data row as one cell.
 */
export function chartFix(set: PlanSet, where: string, areaSheetKeys: readonly string[]): XmlRewriteHandler {
    let dropCache = false
    let inSeriesData = 0
    return {
        open(name: string, _attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name === 'f') {
                const grows = inSeriesData > 0
                edit.transformContent(text => {
                    if (text.length === 0) return text
                    if (text.length > MAX_NAME_FORMULA_CHARS) throw new XlsxReadError('LIMIT', `A formula in ${where} is longer than ${MAX_NAME_FORMULA_CHARS} characters`)
                    // Excel does not decode a chart formula, but the sheet names of the plan are as the workbook part has them.
                    const escaped = escapeForms(text)
                    const moved = set.move(escaped, -1, `part ${where}`, -1, false, false, grows)
                    if (moved !== escaped || mentionsSheet(escaped, areaSheetKeys)) dropCache = true
                    return moved === escaped ? text : decodeEscapes(moved)
                }, MAX_NAME_FORMULA_CHARS + 1)
            } else if (dropCache && CHART_CACHES.has(name)) {
                edit.drop()
            } else if (SERIES_DATA.has(name)) {
                inSeriesData++
            }
        },
        close(name: string): void {
            if (CHART_REFERENCES.has(name)) dropCache = false
            else if (SERIES_DATA.has(name)) inSeriesData--
        }
    }
}

export function drawingFix(set: PlanSet, sheetIndex: number): XmlRewriteHandler {
    const plan = set.planOf(sheetIndex)
    let inFrom = false
    let inTo = false
    let shift = 0
    return {
        open(name: string, _attributes: XmlAttributes, edit: XmlTagEdit): void {
            switch (name) {
                case 'twoCellAnchor': case 'oneCellAnchor': case 'absoluteAnchor': shift = 0; break
                case 'from': inFrom = true; break
                case 'to': inTo = true; break
                case 'row':
                    if ((!inFrom && !inTo) || plan === undefined) break
                    edit.transformContent(text => {
                        const zeroBased = Number(text)
                        if (!Number.isInteger(zeroBased) || zeroBased < 0) return text
                        if (inFrom) shift = movedRow(zeroBased + 1, plan) - (zeroBased + 1)
                        return String(zeroBased + shift)
                    }, 16)
                    break
            }
        },
        close(name: string): void {
            if (name === 'from') inFrom = false
            else if (name === 'to') inTo = false
        }
    }
}
