import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { deflateRawSync } from 'zlib'
import { unzipSync } from 'fflate'
import { openTemplate, openWorkbook, richText, TemplateError, XlsxReadError } from '../index'
import { buildPackage, collect, CT, fullTemplate, inline, MAIN_NS, rels, REL_NS, simpleTemplate, twoAreaTemplate } from './support/build-template'
import { collectGarbage } from './support/runtime'
import { assertWithin, startClock } from './support/cpu-time'

const ITERATIONS = Number(process.env.TEMPLATE_FUZZ_ITERATIONS ?? 2000)
const SEED = Number(process.env.TEMPLATE_FUZZ_SEED ?? 0x7e3917a1)
const MUTANT_TIME_LIMIT_MS = 2000
const GC_INTERVAL = 10
const HEAP_GROWTH_LIMIT = 32 * 1024 * 1024
const savedDirectory = path.join(__dirname, 'fixtures', 'template-fuzz')

class Prng {
    constructor(private state: number) {}

    next(): number {
        this.state = (this.state + 0x6d2b79f5) >>> 0
        let t = this.state
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }

    below(limit: number): number {
        return limit <= 0 ? 0 : Math.floor(this.next() * limit)
    }

    pick<T>(items: readonly T[]): T {
        return items[this.below(items.length)]
    }
}

const CRC_TABLE = new Uint32Array(256)
for (let index = 0; index < 256; index++) {
    let value = index
    for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1
    CRC_TABLE[index] = value >>> 0
}

function crc32(bytes: Uint8Array): number {
    let crc = 0xffffffff
    for (let index = 0; index < bytes.length; index++) crc = CRC_TABLE[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8)
    return (crc ^ 0xffffffff) >>> 0
}

interface Entry {
    name: string
    data: Buffer
    method: 0 | 8
}

function buildZip(entries: Entry[]): Buffer {
    const locals: Buffer[] = []
    const centrals: Buffer[] = []
    let offset = 0
    for (const entry of entries) {
        const name = Buffer.from(entry.name, 'utf8')
        const body = entry.method === 8 ? deflateRawSync(entry.data) : entry.data
        const crc = crc32(entry.data)
        const local = Buffer.alloc(30 + name.length + body.length)
        local.writeUInt32LE(0x04034b50, 0)
        local.writeUInt16LE(20, 4)
        local.writeUInt16LE(0x800, 6)
        local.writeUInt16LE(entry.method, 8)
        local.writeUInt16LE(0x21, 12)
        local.writeUInt32LE(crc, 14)
        local.writeUInt32LE(body.length, 18)
        local.writeUInt32LE(entry.data.length, 22)
        local.writeUInt16LE(name.length, 26)
        name.copy(local, 30)
        body.copy(local, 30 + name.length)
        const central = Buffer.alloc(46 + name.length)
        central.writeUInt32LE(0x02014b50, 0)
        central.writeUInt16LE(20, 4)
        central.writeUInt16LE(20, 6)
        central.writeUInt16LE(0x800, 8)
        central.writeUInt16LE(entry.method, 10)
        central.writeUInt16LE(0x21, 14)
        central.writeUInt32LE(crc, 16)
        central.writeUInt32LE(body.length, 20)
        central.writeUInt32LE(entry.data.length, 24)
        central.writeUInt16LE(name.length, 28)
        central.writeUInt32LE(offset, 42)
        name.copy(central, 46)
        locals.push(local)
        centrals.push(central)
        offset += local.length
    }
    const directory = Buffer.concat(centrals)
    const end = Buffer.alloc(22)
    end.writeUInt32LE(0x06054b50, 0)
    end.writeUInt16LE(entries.length, 8)
    end.writeUInt16LE(entries.length, 10)
    end.writeUInt32LE(directory.length, 12)
    end.writeUInt32LE(offset, 16)
    return Buffer.concat([...locals, directory, end])
}

interface Position {
    central: number
    local: number
}

function positionsOf(zip: Buffer): Position[] {
    const positions: Position[] = []
    const end = zip.length - 22
    if (end < 0 || zip.readUInt32LE(end) !== 0x06054b50) return positions
    let central = zip.readUInt32LE(end + 16)
    const count = zip.readUInt16LE(end + 10)
    for (let index = 0; index < count && central + 46 <= zip.length; index++) {
        positions.push({ central, local: zip.readUInt32LE(central + 42) })
        central += 46 + zip.readUInt16LE(central + 28) + zip.readUInt16LE(central + 30) + zip.readUInt16LE(central + 32)
    }
    return positions
}

interface Seed {
    name: string
    entries: Entry[]
    kind: 'one' | 'two'
    values: Record<string, unknown>
}

function seedFrom(name: string, source: Buffer, kind: 'one' | 'two', values: Record<string, unknown> = {}): Seed {
    const parts = unzipSync(source)
    const entries: Entry[] = []
    for (const partName of Object.keys(parts)) entries.push({ name: partName, data: Buffer.from(parts[partName]), method: 8 })
    return { name, entries, kind, values }
}

const SINGLE_VALUES = { customer: 'Acme', title: 'T', a: 1, b: 2, c: 3, k: 'k', x: 'x' }

function wideTemplate(): Buffer {
    let rows = ''
    for (let row = 1; row <= 12; row++) rows += `<row r="${row}">${inline(`A${row}`, row === 6 ? '{{item}}' : `text ${row}`)}${row === 6 ? inline('B6', '{{qty}}') : `<c r="B${row}"><v>${row}</v></c>`}<c r="C${row}"><f>SUM(B$1:B${row})</f></c></row>`
    const names = '<definedNames><definedName name="Rows">Data!$A$1:$B$12</definedName><definedName name="Below">Data!$B$8:$B$12</definedName></definedNames>'
    return buildPackage({
        overrides: { 'xl/worksheets/sheet1.xml': `${CT}.spreadsheetml.worksheet+xml` },
        parts: {
            'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>${names}<calcPr calcId="191029"/></workbook>`,
            'xl/_rels/workbook.xml.rels': rels(`<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>`),
            'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${rows}</sheetData><mergeCells count="1"><mergeCell ref="A10:B10"/></mergeCells><hyperlinks><hyperlink ref="A9" location="Data!A1"/></hyperlinks></worksheet>`
        }
    })
}

async function buildSeeds(): Promise<Seed[]> {
    return [
        seedFrom('simple', await simpleTemplate(), 'one'),
        seedFrom('full', fullTemplate(), 'one', SINGLE_VALUES),
        seedFrom('full-template-type', fullTemplate({ mainType: `${CT}.spreadsheetml.template.main+xml` }), 'one', SINGLE_VALUES),
        seedFrom('two-areas', twoAreaTemplate(), 'two'),
        seedFrom('wide', wideTemplate(), 'one')
    ]
}

const SPECIAL_VALUES = [0, 1, 0xffffffff, 0xfffffffe, 0x7fffffff, 0x80000000, 0x10000, 0xffff, 0x1fff]
const UNSAFE_NAMES = ['../x', 'xl/../../x', '/abs', '/xl/workbook.xml', 'C:x', 'C:\\x', 'a\\b', 'xl\\workbook.xml', 'x\u0000y', 'xl/worksheets/\u0000sheet1.xml', '..', './x', 'xl//x', '']
const MARKER_TEXTS = ['{{', '}}', '{{}}', '{{ a }}', '{{a.b.c}}', '{{a.}}', '{{.b}}', '{{a}', '{{{a}}}', '{{a}}{{b}}', '{{"x"}}', '{{__proto__}}', '{{constructor}}', '{{a.__proto__}}', '{{sales.item}}', '{{costs.item}}', '{{item}}', '{{qty}}', '{{date}}', '{{customer}}', '{{k}}', '{{a.k}}', '{{b.k}}', '{{ }}', '{{\u00e9}}', '{{a b}}', '{{a:b}}']
const ATTRIBUTE_VALUES = ['A1', 'B2', 'rId1', 'rId2', 'rId9', '1', '', '99999', 'Data', 'Summary', '../x']
const EMPTY_ELEMENTS = ['sheetData', 'mergeCells', 'definedNames', 'conditionalFormatting', 'dataValidations', 'hyperlinks']

type PartKind = 'sheet' | 'workbook' | 'rels' | 'content-types' | 'styles' | 'table' | 'chart' | 'drawing' | 'calc-chain' | 'other'

function partKind(name: string): PartKind {
    if (name.startsWith('xl/worksheets/') && name.endsWith('.xml')) return 'sheet'
    if (name === 'xl/workbook.xml') return 'workbook'
    if (name.endsWith('.rels')) return 'rels'
    if (name === '[Content_Types].xml') return 'content-types'
    if (name === 'xl/styles.xml') return 'styles'
    if (name.startsWith('xl/tables/')) return 'table'
    if (name.startsWith('xl/charts/')) return 'chart'
    if (name.startsWith('xl/drawings/')) return 'drawing'
    if (name === 'xl/calcChain.xml') return 'calc-chain'
    return 'other'
}

function pickEntry(entries: Entry[], rng: Prng, kind?: PartKind): Entry | undefined {
    const candidates: Entry[] = []
    for (const entry of entries) {
        if (kind === undefined || partKind(entry.name) === kind) candidates.push(entry)
    }
    return candidates.length === 0 ? undefined : rng.pick(candidates)
}

function pickAnyEntry(entries: Entry[], rng: Prng): Entry {
    const sheet = rng.below(3) === 0 ? pickEntry(entries, rng, 'sheet') : undefined
    return sheet ?? rng.pick(entries)
}

function boundaryPosition(text: string, rng: Prng): number {
    const raw = rng.below(text.length + 1)
    if (rng.below(10) < 3) return raw
    const next = text.indexOf('>', raw)
    return next === -1 ? text.length : next + 1
}

function hostileText(rng: Prng): string {
    switch (rng.below(8)) {
        case 0: return '<a>'.repeat(200 + rng.below(2000)) + (rng.below(2) === 0 ? '</a>'.repeat(100) : '')
        case 1: return rng.below(40) === 0 ? `<q x="${'a'.repeat(1100000)}"/>` : `<q x="${'a'.repeat(1 + rng.below(70000))}"/>`
        case 2: return rng.pick(['<!DOCTYPE x [<!ENTITY e "boom">]>', '<!DOCTYPE x SYSTEM "file:///etc/passwd">', '&e;', '&#0;', '&#xD800;', '&#x110000;', '&amp', '&lt;&lt;&lt;', '<![CDATA[{{k}}]]>', '<!-- {{k}} -->', '<?pi {{k}} ?>', '<![CDATA[', '<!--', '<'])
        case 3: return rng.pick(MARKER_TEXTS)
        case 4: return `<c r="A${1 + rng.below(30)}" t="inlineStr"><is><t>${rng.pick(MARKER_TEXTS)}</t></is></c>`
        case 5: return `<row r="${1 + rng.below(30)}">${inline('A1', rng.pick(MARKER_TEXTS))}${inline('B1', rng.pick(MARKER_TEXTS))}</row>`
        case 6: return '\u0000\ud800\udfff\uffff\u0085'
        default: return `<c r="A1" t="inlineStr"><is><t>${rng.pick(MARKER_TEXTS).repeat(1 + rng.below(50))}</t></is></c>`
    }
}

function insertAt(text: string, at: number, extra: string): string {
    return text.slice(0, at) + extra + text.slice(at)
}

function regexEscape(text: string): string {
    return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

type Mutator = (entries: Entry[], rng: Prng) => void

function mutateText(entry: Entry, change: (text: string) => string): void {
    entry.data = Buffer.from(change(entry.data.toString('utf8')), 'utf8')
}

const xmlMutators: Record<string, Mutator> = {
    'xml-cut': (entries, rng) => {
        const entry = pickAnyEntry(entries, rng)
        entry.data = entry.data.subarray(0, rng.below(entry.data.length + 1))
    },
    'xml-flip': (entries, rng) => {
        const entry = pickAnyEntry(entries, rng)
        const data = Buffer.from(entry.data)
        const flips = 1 + rng.below(8)
        for (let count = 0; count < flips && data.length > 0; count++) data[rng.below(data.length)] = rng.below(256)
        entry.data = data
    },
    'xml-hostile': (entries, rng) => {
        const entry = pickAnyEntry(entries, rng)
        const extra = hostileText(rng)
        mutateText(entry, text => insertAt(text, boundaryPosition(text, rng), extra))
    },
    'xml-markers-many-rows': (entries, rng) => {
        const entry = pickEntry(entries, rng, 'sheet')
        if (entry === undefined) return
        const count = 1 + rng.below(rng.below(10) === 0 ? 400 : 40)
        const start = 1 + rng.below(20)
        const key = rng.pick(MARKER_TEXTS)
        mutateText(entry, text => {
            let rows = ''
            for (let row = 0; row < count; row++) {
                const number = start + row
                rows += `<row r="${number}">${inline(`A${number}`, rng.below(3) === 0 ? rng.pick(MARKER_TEXTS) : key)}${inline(`B${number}`, key)}</row>`
            }
            const close = text.lastIndexOf('</sheetData>')
            return close === -1 ? insertAt(text, boundaryPosition(text, rng), rows) : insertAt(text, close, rows)
        })
    },
    'xml-duplicate-marker': (entries, rng) => {
        const entry = pickEntry(entries, rng, 'sheet')
        if (entry === undefined) return
        mutateText(entry, text => {
            const rowPattern = /<row\b[^>]*>[\s\S]*?<\/row>/g
            const rows = text.match(rowPattern)
            if (rows === null) return text
            const row = rng.pick(rows)
            const at = text.indexOf(row)
            return rng.below(2) === 0 ? insertAt(text, at, row) : insertAt(text, at + row.length, row.replace(/r="\d+"/, `r="${1 + rng.below(30)}"`))
        })
    },
    'xml-attribute-pair': (entries, rng) => {
        const entry = pickAnyEntry(entries, rng)
        mutateText(entry, text => {
            const pattern = / (?:([A-Za-z]+):)?([A-Za-z]+)="([^"]*)"/g
            const matches = Array.from(text.matchAll(pattern))
            if (matches.length === 0) return text
            const match = rng.pick(matches)
            const prefixed = match[1] !== undefined
            const variant = ` ${prefixed ? '' : `${rng.pick(['x', 'r'])}:`}${match[2]}="${rng.below(3) === 0 ? match[3] : rng.pick(ATTRIBUTE_VALUES)}"`
            const at = match.index as number
            return rng.below(2) === 0 ? insertAt(text, at, variant) : insertAt(text, at + match[0].length, variant)
        })
    },
    'xml-comments-after-typed-cell': (entries, rng) => {
        const entry = pickEntry(entries, rng, 'sheet') ?? pickAnyEntry(entries, rng)
        mutateText(entry, text => {
            const matches = Array.from(text.matchAll(/<c\b[^>]*\bt="[A-Za-z]+"[^>]*[^/]>/g))
            if (matches.length === 0) return text
            const match = rng.pick(matches)
            const size = rng.below(4) === 0 ? 5000 + rng.below(30000) : 1 + rng.below(40)
            const unit = rng.pick(['<!--c-->', '<?p x?>', '<![CDATA[ ]]>', ' ', '\n', 'text'])
            return insertAt(text, (match.index as number) + match[0].length, unit.repeat(size))
        })
    },
    'xml-empty-element': (entries, rng) => {
        const name = rng.pick(EMPTY_ELEMENTS)
        const entry = (name === 'definedNames' ? pickEntry(entries, rng, 'workbook') : pickEntry(entries, rng, 'sheet')) ?? pickAnyEntry(entries, rng)
        mutateText(entry, text => {
            const pattern = new RegExp(`<${regexEscape(name)}(?:\\s[^>]*)?>[\\s\\S]*?</${regexEscape(name)}>`)
            if (pattern.test(text)) return text.replace(pattern, `<${name}/>`)
            const roll = rng.below(3)
            if (roll === 0) return text.replace(/<\/sheetData>/, `</sheetData><${name}/>`)
            if (roll === 1) return text.replace(/<\/(worksheet|workbook)>/, `<${name}/></$1>`)
            return insertAt(text, boundaryPosition(text, rng), `<${name}/>`)
        })
    }
}

const zipMutators: Record<string, (zip: Buffer, rng: Prng) => Buffer> = {
    'zip-truncate': (zip, rng) => zip.subarray(0, rng.below(zip.length)),
    'zip-flip': (zip, rng) => {
        const copy = Buffer.from(zip)
        const flips = 1 + rng.below(10)
        for (let count = 0; count < flips; count++) copy[rng.below(copy.length)] ^= 1 << rng.below(8)
        return copy
    },
    'zip-header-lie': (zip, rng) => {
        const copy = Buffer.from(zip)
        const positions = positionsOf(copy)
        if (positions.length === 0) return copy
        const position = rng.pick(positions)
        const value = rng.pick(SPECIAL_VALUES)
        const centralFields: [number, number][] = [[8, 2], [10, 2], [16, 4], [20, 4], [24, 4], [28, 2], [30, 2], [32, 2], [42, 4]]
        const localFields: [number, number][] = [[6, 2], [8, 2], [14, 4], [18, 4], [22, 4], [26, 2], [28, 2]]
        const central = rng.below(2) === 0
        const field = rng.pick(central ? centralFields : localFields)
        const base = central ? position.central : position.local
        if (base + field[0] + field[1] > copy.length) return copy
        if (field[1] === 2) copy.writeUInt16LE(value & 0xffff, base + field[0])
        else copy.writeUInt32LE(value >>> 0, base + field[0])
        return copy
    },
    'zip-eocd-lie': (zip, rng) => {
        const copy = Buffer.from(zip)
        const end = copy.length - 22
        if (end < 0) return copy
        const field = rng.pick([[8, 2], [10, 2], [12, 4], [16, 4], [20, 2]])
        const value = rng.pick(SPECIAL_VALUES)
        if (field[1] === 2) copy.writeUInt16LE(value & 0xffff, end + field[0])
        else copy.writeUInt32LE(value >>> 0, end + field[0])
        return copy
    },
    'zip-overlap': (zip, rng) => {
        const copy = Buffer.from(zip)
        const positions = positionsOf(copy)
        if (positions.length < 2) return copy
        const from = rng.pick(positions)
        const to = rng.pick(positions)
        copy.writeUInt32LE(to.local, from.central + 42)
        return copy
    },
    'zip-method-12': (zip, rng) => {
        const copy = Buffer.from(zip)
        const positions = positionsOf(copy)
        if (positions.length === 0) return copy
        const position = rng.pick(positions)
        copy.writeUInt16LE(12, position.central + 10)
        if (position.local + 10 <= copy.length && rng.below(4) !== 0) copy.writeUInt16LE(12, position.local + 8)
        return copy
    },
    'zip-encrypted-flag': (zip, rng) => {
        const copy = Buffer.from(zip)
        const positions = positionsOf(copy)
        if (positions.length === 0) return copy
        const position = rng.pick(positions)
        copy.writeUInt16LE(copy.readUInt16LE(position.central + 8) | 1, position.central + 8)
        if (position.local + 8 <= copy.length && rng.below(4) !== 0) copy.writeUInt16LE(copy.readUInt16LE(position.local + 6) | 1, position.local + 6)
        return copy
    },
    'zip-bad-name-bytes': (zip, rng) => {
        const copy = Buffer.from(zip)
        const positions = positionsOf(copy)
        if (positions.length === 0) return copy
        const position = rng.pick(positions)
        const nameLength = copy.readUInt16LE(position.central + 28)
        if (nameLength === 0) return copy
        const bad = rng.pick([[0xff], [0xc0, 0x80], [0xe2, 0x82], [0xed, 0xa0, 0x80], [0xf4, 0x90, 0x80, 0x80], [0x80]])
        const start = rng.below(nameLength)
        for (let index = 0; index < bad.length && start + index < nameLength; index++) {
            copy[position.central + 46 + start + index] = bad[index]
            if (position.local + 30 + start + index < copy.length) copy[position.local + 30 + start + index] = bad[index]
        }
        return copy
    },
    'zip-bad-local-offset': (zip, rng) => {
        const copy = Buffer.from(zip)
        const positions = positionsOf(copy)
        if (positions.length === 0) return copy
        const position = rng.pick(positions)
        const value = rng.below(2) === 0 ? rng.pick(SPECIAL_VALUES) : rng.below(copy.length + 100)
        copy.writeUInt32LE(value >>> 0, position.central + 42)
        return copy
    }
}

const entryMutators: Record<string, Mutator> = {
    'zip-duplicate-name': (entries, rng) => {
        const entry = rng.pick(entries)
        const copy: Entry = { name: entry.name, data: Buffer.from(entry.data), method: entry.method }
        if (copy.data.length > 0 && rng.below(2) === 0) copy.data[rng.below(copy.data.length)] = rng.below(256)
        entries.splice(rng.below(entries.length + 1), 0, copy)
    },
    'zip-unsafe-name': (entries, rng) => {
        const name = rng.pick(UNSAFE_NAMES)
        if (rng.below(2) === 0) {
            rng.pick(entries).name = name
        } else {
            const source = rng.pick(entries)
            entries.splice(rng.below(entries.length + 1), 0, { name, data: Buffer.from(source.data), method: source.method })
        }
    },
    'zip-stored-entry': (entries, rng) => {
        rng.pick(entries).method = 0
    }
}

const kindTable: { kind: string, weight: number, apply: 'xml' | 'entries' | 'zip' }[] = []
for (const kind of Object.keys(xmlMutators)) kindTable.push({ kind, weight: kind === 'xml-hostile' ? 4 : 3, apply: 'xml' })
for (const kind of Object.keys(entryMutators)) kindTable.push({ kind, weight: 2, apply: 'entries' })
for (const kind of Object.keys(zipMutators)) kindTable.push({ kind, weight: 2, apply: 'zip' })
let totalWeight = 0
for (const item of kindTable) totalWeight += item.weight

interface Mutant {
    kinds: string[]
    partKind: string
    bytes: Buffer
}

function chooseKind(rng: Prng): { kind: string, apply: 'xml' | 'entries' | 'zip' } {
    let roll = rng.below(totalWeight)
    for (const item of kindTable) {
        if (roll < item.weight) return item
        roll -= item.weight
    }
    return kindTable[0]
}

function mutate(seed: Seed, rng: Prng): Mutant {
    const entries: Entry[] = []
    for (const entry of seed.entries) entries.push({ name: entry.name, data: Buffer.from(entry.data), method: entry.method })
    const count = 1 + (rng.below(5) === 0 ? 1 + rng.below(2) : 0)
    const kinds: string[] = []
    const zipSteps: string[] = []
    for (let step = 0; step < count; step++) {
        const item = chooseKind(rng)
        kinds.push(item.kind)
        if (item.apply === 'xml') xmlMutators[item.kind](entries, rng)
        else if (item.apply === 'entries') entryMutators[item.kind](entries, rng)
        else zipSteps.push(item.kind)
    }
    let bytes = buildZip(entries)
    for (const kind of zipSteps) bytes = zipMutators[kind](bytes, rng)
    return { kinds, partKind: kinds.length === 0 ? '' : kinds[0], bytes }
}

function assertSafeName(name: string, label: string): void {
    const segments = name.split('/')
    assert.ok(name.length > 0 && !name.startsWith('/') && !name.includes('\\') && !name.includes('\u0000') && !/^[A-Za-z]:/.test(name), `${label}: unsafe entry name ${JSON.stringify(name)}`)
    for (const segment of segments) assert.ok(segment !== '..', `${label}: unsafe entry name ${JSON.stringify(name)}`)
}

function centralEntries(zip: Buffer): { name: string, crc: number }[] {
    const list: { name: string, crc: number }[] = []
    for (const position of positionsOf(zip)) {
        const nameLength = zip.readUInt16LE(position.central + 28)
        list.push({ name: zip.toString('utf8', position.central + 46, position.central + 46 + nameLength), crc: zip.readUInt32LE(position.central + 16) })
    }
    return list
}

function checkZip(zip: Buffer, label: string): void {
    const files = unzipSync(zip)
    const listed = centralEntries(zip)
    assert.equal(listed.length, Object.keys(files).length, `${label}: duplicate entry names in the output`)
    for (const entry of listed) {
        assertSafeName(entry.name, label)
        assert.ok(files[entry.name] !== undefined, `${label}: no data for ${entry.name}`)
        assert.equal(crc32(files[entry.name]), entry.crc, `${label}: bad CRC for ${entry.name}`)
    }
}

function isSoundZip(zip: Buffer): boolean {
    try {
        checkZip(zip, 'source')
        return true
    } catch {
        return false
    }
}

/** A template copies the compressed bytes of untouched parts and does not inflate them, so a corrupt part of the source stays corrupt in the output. */
async function verifyOutput(output: Buffer, sourceIsSound: boolean, label: string): Promise<void> {
    for (const entry of centralEntries(output)) assertSafeName(entry.name, label)
    if (!sourceIsSound) return
    checkZip(output, label)
    const workbook = await openWorkbook(output)
    for (let index = 0; index < workbook.sheets.length; index++) {
        if (workbook.sheets[index].type !== 'worksheet') continue
        await workbook.rows(index, { formulas: true }).toArray()
    }
}

function isExpectedError(error: unknown): boolean {
    return error instanceof XlsxReadError || error instanceof TemplateError
}

function rowFor(index: number, keys: readonly string[]): Record<string, unknown> {
    const row: Record<string, unknown> = { date: 45000 + index, item: `item ${index}`, qty: index + 1, amount: index * 1.5, name: `n${index}`, v: index, k: 'k', a: 1, b: 2 }
    for (const key of keys) row[key] = [index, `text ${key}`, richText([{ text: 'a <b>', bold: true }, { text: key, italic: true }, { text: ' & end' }])][index % 3]
    return row
}

async function fillOnce(bytes: Buffer, sourceIsSound: boolean, seed: Seed, rowCount: number, label: string): Promise<void> {
    const template = await openTemplate(bytes)
    try {
        const sink = collect()
        const writer = template.createWriter(sink.stream, { values: seed.values })
        try {
            const keysByName = new Map<string, readonly string[]>()
            for (const area of template.areas) keysByName.set(area.name, area.keys)
            const names = writer.areaNames
            for (let rowIndex = 0; rowIndex < rowCount; rowIndex++) {
                if (names.length === 1) await writer.writeObjects([rowFor(rowIndex, keysByName.get(names[0]) ?? [])])
            }
            if (names.length > 1) {
                for (const name of names) {
                    const objects: Record<string, unknown>[] = []
                    for (let rowIndex = 0; rowIndex < rowCount; rowIndex++) objects.push(rowFor(rowIndex, keysByName.get(name) ?? []))
                    await writer.area(name).writeObjects(objects)
                }
            }
            await writer.end()
        } catch (error) {
            await writer.abort().catch(() => {})
            throw error
        }
        await verifyOutput(sink.buffer(), sourceIsSound, label)
    } finally {
        await template.close()
    }
}

interface Outcome {
    filled: boolean
    expectedError?: string
}

async function exercise(bytes: Buffer, seed: Seed, label: string): Promise<Outcome> {
    const sourceIsSound = isSoundZip(bytes)
    let filled = false
    let expectedError: string | undefined
    try {
        await fillOnce(bytes, sourceIsSound, seed, 1, label)
        await fillOnce(bytes, sourceIsSound, seed, 3, label)
        filled = true
    } catch (error) {
        if (!isExpectedError(error)) throw error
        expectedError = error instanceof TemplateError ? `TemplateError ${error.code}` : `XlsxReadError ${(error as XlsxReadError & { code?: string }).code ?? ''}`
    }
    return { filled, expectedError }
}

function dumpMutant(label: string, bytes: Buffer): string | undefined {
    const directory = process.env.TEMPLATE_FUZZ_DUMP ?? path.join(os.tmpdir(), 'xlsx-tools-template-fuzz')
    fs.mkdirSync(directory, { recursive: true })
    const file = path.join(directory, `${label.replace(/[^A-Za-z0-9._-]+/g, '_')}.xlsx`)
    fs.writeFileSync(file, bytes)
    return file
}

test(`mutated templates end in XlsxReadError, TemplateError or a valid fill (${ITERATIONS} mutants, seed ${SEED})`, { timeout: 3 * 3600 * 1000 }, async () => {
    const seeds = await buildSeeds()
    for (const seed of seeds) {
        const outcome = await exercise(buildZip(seed.entries), seed, `seed ${seed.name}`)
        assert.ok(outcome.filled, `seed ${seed.name} must fill: ${outcome.expectedError}`)
    }
    collectGarbage()
    const baseline = process.memoryUsage().heapUsed
    const rng = new Prng(SEED)
    let peak = 0
    let filledCount = 0
    const errors = new Map<string, number>()
    const kindCounts = new Map<string, number>()
    for (let iteration = 0; iteration < ITERATIONS; iteration++) {
        const seed = rng.pick(seeds)
        const mutant = mutate(seed, rng)
        const label = `mutant-${SEED}-${iteration}-${seed.name}-${mutant.kinds.join('+')}`
        for (const kind of mutant.kinds) kindCounts.set(kind, (kindCounts.get(kind) ?? 0) + 1)
        const clock = startClock()
        let outcome: Outcome
        try {
            outcome = await exercise(mutant.bytes, seed, label)
        } catch (error) {
            const file = dumpMutant(label, mutant.bytes)
            console.error(`${label} saved to ${file}`)
            throw error
        }
        const elapsed = clock()
        if (elapsed.milliseconds >= MUTANT_TIME_LIMIT_MS) dumpMutant(label, mutant.bytes)
        assertWithin(elapsed, MUTANT_TIME_LIMIT_MS, label)
        if (outcome.filled) filledCount++
        else if (outcome.expectedError !== undefined) errors.set(outcome.expectedError, (errors.get(outcome.expectedError) ?? 0) + 1)
        if (iteration % GC_INTERVAL !== GC_INTERVAL - 1) continue
        collectGarbage()
        const growth = process.memoryUsage().heapUsed - baseline
        peak = Math.max(peak, growth)
        if (growth >= HEAP_GROWTH_LIMIT) dumpMutant(label, mutant.bytes)
        assert.ok(growth < HEAP_GROWTH_LIMIT, `${label}: live heap grew by ${Math.round(growth / 1048576)} MB after a full garbage collection`)
    }
    if (process.env.TEMPLATE_FUZZ_REPORT) {
        console.log(`filled ${filledCount} of ${ITERATIONS}, peak heap growth ${(peak / 1048576).toFixed(1)} MB`)
        console.log('kinds', JSON.stringify(Object.fromEntries(kindCounts)))
        console.log('errors', JSON.stringify(Object.fromEntries(errors)))
    }
})

test('saved fuzz mutants end in XlsxReadError, TemplateError or a valid fill', async () => {
    if (!fs.existsSync(savedDirectory)) return
    const seeds = await buildSeeds()
    for (const name of fs.readdirSync(savedDirectory).sort()) {
        if (!name.endsWith('.xlsx')) continue
        const bytes = fs.readFileSync(path.join(savedDirectory, name))
        const seed = name.includes('two-areas') ? seeds[3] : seeds[1]
        await exercise(bytes, seed, name)
    }
})
