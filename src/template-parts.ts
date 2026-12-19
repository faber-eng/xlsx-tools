import { MAX_FORMULA_CHARS, RowInsertPlan } from './formula-references'
import { MAX_NAME_FORMULA_CHARS, RawXf, TemplatePlan } from './template-plan'
import { moveRangeList, movedFormula, movedRow } from './template-refs'
import { refuseThreeD } from './template-sheet-scan'
import { XmlRewriteHandler, XmlTagEdit } from './xml-rewriter'
import { XmlAttributes } from './xml-scanner'
import { escapeXml } from './xml'

export const SHEET_MAIN_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'

const CALC_PR_FOLLOWERS = new Set([
    'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'
])
const CHART_CACHES = new Set(['numCache', 'strCache', 'multiLvlStrCache'])
const CHART_REFERENCES = new Set(['numRef', 'strRef', 'multiLvlStrRef'])

function formulaMover(plan: RowInsertPlan, ownerIsTarget: boolean, where: string, maxChars: number, onChange?: () => void): (text: string) => string {
    return text => {
        if (text.length === 0) return text
        if (text.length > maxChars) throw new Error(`A formula in ${where} is longer than ${maxChars} characters`)
        plan.threeDHit = false
        const moved = movedFormula(text, plan, ownerIsTarget)
        if (plan.threeDHit) refuseThreeD(`part ${where}`)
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

export function workbookFix(plan: RowInsertPlan, where: string): XmlRewriteHandler {
    let calcSeen = false
    const move = formulaMover(plan, false, where, MAX_NAME_FORMULA_CHARS)
    return {
        open(name: string, _attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name === 'definedName') {
                edit.transformContent(move, MAX_NAME_FORMULA_CHARS + 1)
            } else if (name === 'calcPr') {
                calcSeen = true
                edit.setAttribute('fullCalcOnLoad', '1')
            } else if (!calcSeen && CALC_PR_FOLLOWERS.has(name)) {
                calcSeen = true
                edit.insertBefore('<calcPr fullCalcOnLoad="1"/>')
            }
        },
        close(name: string, edit: XmlTagEdit): void {
            if (name === 'workbook' && !calcSeen) {
                calcSeen = true
                edit.insertBefore('<calcPr fullCalcOnLoad="1"/>')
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

export function tableFix(plan: RowInsertPlan, ownerIsTarget: boolean, where: string): XmlRewriteHandler {
    const move = formulaMover(plan, ownerIsTarget, where, MAX_FORMULA_CHARS)
    return {
        open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (!ownerIsTarget) {
                if (name === 'calculatedColumnFormula' || name === 'totalsRowFormula') edit.transformContent(move, MAX_FORMULA_CHARS + 1)
                return
            }
            switch (name) {
                case 'table': case 'autoFilter': case 'sortState': case 'sortCondition': {
                    const ref = attributes.get('ref')
                    if (ref !== undefined) edit.setAttribute('ref', moveRangeList(ref, plan))
                    break
                }
                case 'calculatedColumnFormula': case 'totalsRowFormula':
                    edit.transformContent(move, MAX_FORMULA_CHARS + 1)
                    break
            }
        }
    }
}

export function chartFix(plan: RowInsertPlan, where: string): XmlRewriteHandler {
    let dropCache = false
    const move = formulaMover(plan, false, where, MAX_NAME_FORMULA_CHARS, () => { dropCache = true })
    return {
        open(name: string, _attributes: XmlAttributes, edit: XmlTagEdit): void {
            if (name === 'f') edit.transformContent(move, MAX_NAME_FORMULA_CHARS + 1)
            else if (dropCache && CHART_CACHES.has(name)) edit.drop()
        },
        close(name: string): void {
            if (CHART_REFERENCES.has(name)) dropCache = false
        }
    }
}

export function drawingFix(plan: RowInsertPlan, areaRow: number): XmlRewriteHandler {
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
                    if (!inFrom && !inTo) break
                    edit.transformContent(text => {
                        const zeroBased = Number(text)
                        if (!Number.isInteger(zeroBased) || zeroBased < 0) return text
                        if (inFrom) shift = zeroBased + 1 > areaRow ? movedRow(zeroBased + 1, plan) - (zeroBased + 1) : 0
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
