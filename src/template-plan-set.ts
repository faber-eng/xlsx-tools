import { CompiledFormula, MAX_FORMULA_CHARS, ReferenceNamer, RowInsertPlan, compileFormula, foldName, insertRows } from './formula-references'
import { ownText } from './own-text'
import { TemplateError } from './template-error'
import { XlsxReadError } from './xlsx-read-error'

export const MAX_HIDDEN_NAMES = 65536

export const sheetKey = foldName

export function mentionsSheet(text: string, sheetKeys: readonly string[]): boolean {
    if (text.indexOf('!') === -1) return false
    const folded = foldName(text)
    for (let index = 0; index < sheetKeys.length; index++) {
        if (folded.indexOf(sheetKeys[index]) !== -1) return true
    }
    return false
}

/** The folded names of the sheets, in the plain and in the quoted form, for `mentionsSheet`. */
export function sheetMentionKeys(names: readonly string[]): string[] {
    const keys: string[] = []
    for (let index = 0; index < names.length; index++) {
        keys.push(foldName(names[index]))
        if (names[index].indexOf("'") !== -1) keys.push(foldName(names[index].split("'").join("''")))
    }
    return keys
}

export function quoteSheetName(name: string): string {
    return `'${name.split("'").join("''")}'`
}

export function refuseThreeD(location: string): never {
    throw new TemplateError('UNSUPPORTED_FEATURE',
        `The ${location} has a 3-D reference (such as Sheet1:Sheet3!A1) that includes the sheet of an area. The library cannot move it when it adds rows. Fix: use one reference for each sheet.`)
}

export function threeDRule(sheets: readonly { name: string }[], targetName: string): (first: string, last: string) => boolean {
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

const MAX_HIDDEN_NAME_NUMBER = 1e15

/** The hidden defined names `_fill_<n>` of one fill. Each name stands for one absolute reference of the template. The writer defines the names after the last area is complete. */
export class HiddenNames {
    private readonly known = new Map<string, string>()
    readonly definitions: { name: string, reference: string }[] = []

    constructor(private next: number) {}

    nameFor(reference: string): string {
        const known = this.known.get(reference)
        if (known !== undefined) return known
        if (this.definitions.length >= MAX_HIDDEN_NAMES) {
            throw new XlsxReadError('LIMIT', `The template needs more than ${MAX_HIDDEN_NAMES} hidden names for formulas that refer to the rows of the areas`)
        }
        if (this.next >= MAX_HIDDEN_NAME_NUMBER) {
            throw new XlsxReadError('LIMIT', `The template has a name _fill_<n> with a number so large that the library cannot make a new hidden name (the limit is ${MAX_HIDDEN_NAME_NUMBER - 1})`)
        }
        const name = `_fill_${this.next++}`
        const kept = ownText(reference)
        this.known.set(kept, name)
        this.definitions.push({ name, reference: kept })
        return name
    }
}

export interface PlanArea {
    sheetIndex: number
    row: number
}

interface SheetPlans {
    sheetIndex: number
    areas: number[]
    low: RowInsertPlan
    high: RowInsertPlan
}

/**
 * The insert plans of all areas of one fill, one plan for each sheet that has an area. A complete area has its extra rows. An area that is not
 * complete counts as 0 extra rows in `low` and as 1 in `high`. A reference whose new place is not the same in both plans depends on a count that
 * is not known yet, so `move` writes a hidden name for it.
 */
export class PlanSet {
    private readonly extras: (number | undefined)[]
    private sheetPlans: SheetPlans[] | undefined
    private readonly bySheet = new Map<number, number[]>()

    constructor(private readonly areas: readonly PlanArea[], private readonly sheets: readonly { name: string }[], readonly names: HiddenNames) {
        this.extras = new Array(areas.length).fill(undefined)
        for (let index = 0; index < areas.length; index++) {
            const list = this.bySheet.get(areas[index].sheetIndex)
            if (list === undefined) this.bySheet.set(areas[index].sheetIndex, [index])
            else list.push(index)
        }
    }

    setExtra(area: number, extra: number): void {
        this.extras[area] = extra
        this.sheetPlans = undefined
    }

    isKnown(area: number): boolean {
        return this.extras[area] !== undefined
    }

    get allKnown(): boolean {
        for (let index = 0; index < this.extras.length; index++) if (this.extras[index] === undefined) return false
        return true
    }

    /** The extra rows of the complete areas above this area on its sheet. */
    offsetOf(area: number): number {
        const list = this.bySheet.get(this.areas[area].sheetIndex) as number[]
        let offset = 0
        for (let index = 0; index < list.length && list[index] < area; index++) offset += this.extras[list[index]] ?? 0
        return offset
    }

    extraRowsOnSheet(sheetIndex: number): number {
        const list = this.bySheet.get(sheetIndex)
        let total = 0
        for (let index = 0; list !== undefined && index < list.length; index++) total += this.extras[list[index]] ?? 0
        return total
    }

    /** The plan of a sheet with the complete areas. It is the final plan when all areas of the sheet are complete. */
    planOf(sheetIndex: number): RowInsertPlan | undefined {
        const entries = this.build()
        for (let index = 0; index < entries.length; index++) if (entries[index].sheetIndex === sheetIndex) return entries[index].low
        return undefined
    }

    private build(): SheetPlans[] {
        if (this.sheetPlans !== undefined) return this.sheetPlans
        const entries: SheetPlans[] = []
        const sheetIndexes = Array.from(this.bySheet.keys()).sort((left, right) => left - right)
        for (let position = 0; position < sheetIndexes.length; position++) {
            const sheetIndex = sheetIndexes[position]
            const list = this.bySheet.get(sheetIndex) as number[]
            const low = []
            const high = []
            for (let index = 0; index < list.length; index++) {
                const extra = this.extras[list[index]]
                low.push({ row: this.areas[list[index]].row, extra: extra ?? 0 })
                high.push({ row: this.areas[list[index]].row, extra: extra ?? 1 })
            }
            const name = this.sheets[sheetIndex].name
            const rule = threeDRule(this.sheets, name)
            const lowPlan = new RowInsertPlan(low, name)
            const highPlan = new RowInsertPlan(high, name)
            lowPlan.threeDIncludesTarget = rule
            highPlan.threeDIncludesTarget = rule
            entries.push({ sheetIndex, areas: list, low: lowPlan, high: highPlan })
        }
        this.sheetPlans = entries
        return entries
    }

    /**
     * Applies rule T to the references of a formula. `owner` is the index of the sheet that holds the formula, or -1. `inside` is the area whose
     * template row holds the formula, or -1. With `template` true, a reference that needs a hidden name must have absolute rows.
     * With `singleCellGrows` true, a single cell on the row of an area counts as the range of that row (chart series).
     * With `rule` true, the formula is in a conditional format or a validation: Excel moves its relative references for each cell of the range,
     * so a reference that needs a hidden name must be absolute in the row and in the column.
     * It checks and clears the flags of each plan after each formula, so one formula never gets the blame for another.
     */
    move(text: string, owner: number, where: string, inside = -1, template = false, rule = false, singleCellGrows = false): string {
        if (text.length === 0 || this.bySheet.size === 0) return text
        const entries = this.build()
        const unknown = !this.allKnown
        let result = text
        let compiled: CompiledFormula | undefined
        for (let index = 0; index < entries.length; index++) {
            const entry = entries[index]
            const ownerIsTarget = owner === entry.sheetIndex
            if (!ownerIsTarget && result.indexOf('!') === -1) continue
            const insidePoint = inside >= 0 && this.areas[inside].sheetIndex === entry.sheetIndex ? entry.areas.indexOf(inside) : -1
            const namer = unknown ? this.namerFor(entry.high, owner, where, template, rule) : undefined
            const plan = entry.low
            plan.threeDHit = false
            plan.formulaTooLong = false
            let moved = result
            let threeD = false
            let tooLong = false
            try {
                if (compiled === undefined || compiled.text !== result) compiled = compileFormula(result, true)
                moved = insertRows(compiled, plan, ownerIsTarget, insidePoint, namer, singleCellGrows)
                threeD = plan.threeDHit
                tooLong = plan.formulaTooLong
            } finally {
                plan.threeDHit = false
                plan.formulaTooLong = false
            }
            if (threeD) refuseThreeD(where)
            if (tooLong) throw new XlsxReadError('LIMIT', `The formula in ${where} is longer than ${MAX_FORMULA_CHARS} characters after the rows moved`)
            result = moved
        }
        return result
    }

    private namerFor(high: RowInsertPlan, owner: number, where: string, template: boolean, rule: boolean): ReferenceNamer {
        const names = this.names
        const ownerText = owner >= 0 ? quoteSheetName(this.sheets[owner].name) : undefined
        return {
            high,
            name(sheetText, absolute, rowRelative, anyRelative) {
                if (rule && anyRelative) {
                    throw new TemplateError('UNSUPPORTED_FEATURE',
                        `The ${where} has a relative reference to an area on a later sheet (${absolute.replace(/\$/g, '')}). ` +
                        'Excel moves a relative reference of a rule or a validation for each cell of its range, but the library can write only one hidden name for it, because it writes the sheets in order and does not yet know the number of rows of that area. ' +
                        'Fix: use an absolute reference, for example ' + absolute + ', or put the area on an earlier sheet than the rule.')
                }
                if (template && rowRelative) {
                    throw new TemplateError('UNSUPPORTED_FEATURE',
                        `The ${where} is in the area row and has a relative reference to a row below the area (${absolute.replace(/\$/g, '')}). ` +
                        'The library writes the new rows before it knows how many there are, so each new row would need its own hidden name. Fix: use an absolute reference, for example ' + absolute + '.')
                }
                const prefix = sheetText ?? ownerText
                return names.nameFor(prefix === undefined ? absolute : `${prefix}!${absolute}`)
            }
        }
    }
}
