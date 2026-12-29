import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { Writable } from 'stream'
import { FormulaValue, comment, createXlsxWriter, formula, image, link, openTemplate, readRows, richText } from '../index'

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
const LINK = 'https://example.com/a'

class Decimal {
    constructor(private readonly text: string) {}
    toString(): string { return this.text }
}

class Collector extends Writable {
    readonly parts: Buffer[] = []
    _write(chunk: Buffer, _encoding: string, done: () => void): void {
        this.parts.push(chunk)
        done()
    }
    get bytes(): Buffer { return Buffer.concat(this.parts) }
}

type Method = 'writeRows' | 'writeHeader'
const METHODS: Method[] = ['writeRows', 'writeHeader']

async function write(method: Method, rows: unknown): Promise<Buffer> {
    const output = new Collector()
    const writer = createXlsxWriter(output)
    await writer[method](rows as never)
    await writer.end()
    return output.bytes
}

async function valuesOf(bytes: Buffer, options = {}): Promise<unknown[][]> {
    const rows: unknown[][] = []
    for await (const row of readRows(bytes, options)) rows.push(row.values)
    return rows
}

async function firstValue(method: Method, cell: unknown): Promise<unknown> {
    return (await valuesOf(await write(method, [{ cells: [cell, { value: 'end' }] }])))[0][0]
}

async function refused(method: Method, rows: unknown, message: RegExp): Promise<void> {
    await assert.rejects(write(method, rows), (error: unknown) => {
        assert.ok(error instanceof TypeError, String(error))
        assert.match(error.message, message)
        return true
    })
}

test('a cell without a value is empty, with each type', async () => {
    for (const method of METHODS) {
        for (const type of [undefined, 'text', 'number', 'date', 'datetime', 'boolean']) {
            assert.equal(await firstValue(method, { value: undefined, type }), null, `${method} ${type}`)
            assert.equal(await firstValue(method, { type }), null, `${method} ${type}`)
        }
        assert.equal(await firstValue(method, {}), null)
        assert.equal(await firstValue(method, { value: undefined, name: 'A' }), null)
    }
})

test('a formula and a link without a value give the same file as with null', async () => {
    for (const method of METHODS) {
        for (const cell of [{ formula: '=1+1' }, { link: LINK }, { style: { bold: true } }, { colspan: 2 }]) {
            const missing = await write(method, [{ cells: [cell] }])
            const given = await write(method, [{ cells: [{ ...cell, value: null }] }])
            assert.deepEqual(await valuesOf(missing, { formulas: true }), await valuesOf(given, { formulas: true }))
        }
        assert.equal(await firstValue(method, { link: LINK }), LINK)
    }
})

test('a picture without a value and without a file shows its other text', async () => {
    const output = new Collector()
    const writer = createXlsxWriter(output)
    await writer.writeRows([{ cells: [{ image: { source: Buffer.from('no picture'), alt: 'Logo' } } as never, { value: 1 }] }])
    await writer.writeRows([{ cells: [{ image: { source: PNG } } as never, { value: 2 }] }])
    await writer.end()
    assert.deepEqual(await valuesOf(output.bytes), [['Logo', 1], [null, 2]])
})

test('a cell that is not an object gives an error with its place', async () => {
    const place = /^The cell in row 2, column 2 is /
    const wrong: [unknown, string][] = [
        ['name', 'a string'], [5, 'a number'], [true, 'a boolean'], [null, 'null'], [undefined, 'undefined'], [['A'], 'an array'], [[], 'an array'],
        [new Date(0), 'a Date'], [new Map([['value', 1]]), 'an object of a different kind']
    ]
    for (const method of METHODS) {
        for (const [cell, name] of wrong) {
            await refused(method, [{ cells: [{ value: 1 }] }, { cells: [{ value: 1 }, cell] }], place)
            await refused(method, [{ cells: [cell] }], new RegExp(`is ${name}\\. Use the form \\{ value: \\.\\.\\. \\}\\.$`))
        }
        await refused(method, [{ cells: new Array(1) }], /column 1 is undefined/)
        await refused(method, [{ cells: [{ value: 1, image: { source: PNG } }, null] }], /column 2 is null/)
    }
})

test('a cell with a wrong field and no value gives an error that names the field', async () => {
    for (const method of METHODS) {
        await refused(method, [{ cells: [{ name: 'A' }] }], /row 1, column 1 has no value, and "name" is not a field of a cell/)
        await refused(method, [{ cells: [{ style: {}, values: 3 }] }], /"values" is not a field/)
        await refused(method, [{ cells: [{ constructor: 3 }] }], /"constructor" is not a field/)
        await refused(method, [{ cells: [link(LINK)] }], /"url" is not a field/)
    }
})

test('a row without a cells array gives an error with its number', async () => {
    for (const method of METHODS) {
        for (const row of [['a', 1], {}, null, undefined, 'text', { cells: 'text' }, { cells: { length: 1 } }]) {
            await refused(method, [{ cells: [{ value: 1 }] }, row], /^Row 2 has no cells array\. Use the form/)
        }
    }
})

test('writeRows and writeObjects write the same text for each other value', async () => {
    const values: [unknown, unknown][] = [
        [{ a: 1 }, '{"a":1}'], [[1, 2], '[1,2]'], [[], '[]'], [Object.assign(Object.create(null), { a: 1 }), '{"a":1}'],
        [new Decimal('1.5'), '1.5'], [12345678901234567890n, '12345678901234567890'], [{ toJSON: () => undefined }, null]
    ]
    for (const [value, expected] of values) {
        for (const method of METHODS) assert.deepEqual(await firstValue(method, { value }), expected)
        const output = new Collector()
        const writer = createXlsxWriter(output)
        await writer.writeObjects([{ a: value, b: 'end' }])
        await writer.end()
        assert.deepEqual((await valuesOf(output.bytes))[1], [expected, 'end'])
    }
})

test('the type of the cell applies to the text of an object', async () => {
    assert.equal(await firstValue('writeRows', { value: new Decimal('1.5'), type: 'number' }), 1.5)
    assert.equal(await firstValue('writeRows', { value: 15n, type: 'number' }), 15)
    assert.equal(await firstValue('writeRows', { value: { a: 1 }, type: 'number' }), '{"a":1}')
    assert.equal(await firstValue('writeHeader', { value: new Decimal('1.5'), type: 'number' }), '1.5')
})

test('a function, a symbol, link() and image() are no value of a cell', async () => {
    for (const method of METHODS) {
        await refused(method, [{ cells: [{ value: () => 1 }] }], /row 1, column 1 is a function/)
        await refused(method, [{ cells: [{ value: Symbol('s') }] }], /row 1, column 1 is a symbol/)
        await refused(method, [{ cells: [{ value: link(LINK) }] }], /link\(\) value\. Use the field link/)
        await refused(method, [{ cells: [{ value: image(PNG) }] }], /image\(\) value\. Use the field image/)
        await refused(method, [{ cells: [{ value: comment((() => 1) as never, 'note') }] }], /is a function/)
    }
    for (const value of [() => 1, Symbol('s')]) {
        const writer = createXlsxWriter(new Collector())
        await assert.rejects(writer.writeObjects([{ a: 1, b: value }]), /^TypeError: The value of the cell in row 2, column 2 is a (function|symbol)/)
    }
})

test('an object as the result of a formula becomes JSON text', async () => {
    const bytes = await write('writeRows', [{ cells: [{ value: new FormulaValue('A9', { a: 1 } as never) }, { value: formula('A9') }] }])
    assert.deepEqual(await valuesOf(bytes), [['{"a":1}']])
})

test('the known values stay the same', async () => {
    const date = new Date(2024, 0, 2)
    const cells = [{ value: 'a' }, { value: 0 }, { value: false }, { value: date }, { value: richText([{ text: 'b', bold: true }]) }, { value: '' }, { value: 'end' }]
    assert.deepEqual(await valuesOf(await write('writeRows', [{ cells }])), [['a', 0, false, date, 'b', null, 'end']])
})

async function template(title = 'Name'): Promise<Buffer> {
    const output = new Collector()
    const writer = createXlsxWriter(output)
    await writer.writeRows([{ cells: [{ value: title }] }, { cells: [{ value: '{{name}}' }, { value: 7 }, { value: '{{last}}' }] }])
    await writer.end()
    return output.bytes
}

async function fill(run: (writer: ReturnType<Awaited<ReturnType<typeof openTemplate>>['createWriter']>) => Promise<void>): Promise<unknown[][]> {
    const opened = await openTemplate(await template())
    try {
        const output = new Collector()
        const writer = opened.createWriter(output)
        await run(writer)
        await writer.end()
        return await valuesOf(output.bytes)
    } finally {
        await opened.close()
    }
}

test('a missing value in a template area keeps the cell of the template', async () => {
    const rows = await fill(writer => writer.writeRows([{ cells: [{ value: 'x' }, { value: undefined }, { value: 1 }] }, { cells: [{ value: 'y' }, {}, { value: 2 }] }] as never))
    assert.deepEqual(rows.slice(1), [['x', 7, 1], ['y', 7, 2]])
})

test('a template area refuses the same wrong cells', async () => {
    const wrong: [unknown, RegExp][] = [
        [{ cells: ['x'] }, /row 1, column 1 is a string/], [{ cells: [{ value: 'x' }, null] }, /row 1, column 2 is null/],
        [{ cells: [{ name: 'x' }] }, /"name" is not a field/], [['x'], /^Row 1 has no cells array/], [{ cells: [{ value: link(LINK) }] }, /link\(\) value/]
    ]
    for (const [row, message] of wrong) {
        await assert.rejects(fill(writer => writer.writeRows([row] as never)), (error: unknown) => error instanceof TypeError && message.test(error.message))
    }
})

test('a function or a symbol is no value for a template', async () => {
    for (const value of [() => 1, Symbol('s')]) {
        await assert.rejects(fill(writer => writer.writeObjects([{ name: value }])), /^TypeError: The value of the cell in row 1, column 1 is a (function|symbol)/)
        const opened = await openTemplate(await template('{{title}}'))
        await assert.rejects(async () => {
            const filler = opened.createWriter(new Collector(), { values: { title: value } } as never)
            await filler.writeObjects([{ name: 'x' }])
            await filler.end()
        }, /^TypeError: The value of the key "title" is a (function|symbol)/)
        await opened.close()
    }
})

test('the text of an object in a header cell stays text with detectNumbers', async () => {
    const output = new Collector()
    const writer = createXlsxWriter(output, { detectNumbers: true })
    await writer.writeHeader([{ cells: [{ value: 15n as never }, { value: 15 }] }])
    await writer.writeRows([{ cells: [{ value: 15n as never }, { value: 15 }] }])
    await writer.end()
    assert.deepEqual(await valuesOf(output.bytes), [['15', 15], [15, 15]])
})
