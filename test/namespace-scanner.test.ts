import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { NamespaceAttributes, NamespaceHandler, NamespaceScanner, NamespaceScannerOptions, NamespaceScope } from '../src/namespace-scanner'
import { XlsxReadError } from '../src/xlsx-read-error'

const TABLE = 'urn:table'
const OFFICE = 'urn:office'
const CALCEXT = 'urn:calcext'
const NAMESPACES = [TABLE, OFFICE, CALCEXT]
const DECLARED = `xmlns:t="${TABLE}" xmlns:o="${OFFICE}" xmlns:c="${CALCEXT}"`

class Recorder implements NamespaceHandler {
    wantsText = true
    events: string[] = []
    scope: NamespaceScope | undefined
    skipped: { start: number, end: number }[] = []
    scanner!: NamespaceScanner
    private skipStart = -1
    private skipDepth = 0
    private depth = 0

    constructor(private readonly skip?: string, private readonly useSkip = true) {}

    open(name: string, attributes: NamespaceAttributes): void {
        this.depth++
        if (this.skipStart !== -1) return
        let event = `<${this.scanner.elementSpace}:${name}`
        for (let index = 0; index < attributes.count; index++) event += ` ${attributes.spaces[index]}:${attributes.names[index]}=${attributes.values[index]}`
        this.events.push(event)
        if (name !== this.skip) return
        if (this.scope === undefined) this.scope = this.scanner.outerScope()
        this.skipStart = this.scanner.tokenStart
        this.skipDepth = this.depth
        if (this.useSkip) this.scanner.skipElement()
    }

    text(text: string): void {
        if (this.skipStart !== -1) return
        const last = this.events.length - 1
        if (last >= 0 && this.events[last].startsWith('t:')) this.events[last] += text
        else this.events.push(`t:${text}`)
    }

    close(name: string): void {
        if (this.skipStart !== -1 && !this.useSkip && this.depth !== this.skipDepth) {
            this.depth--
            return
        }
        if (this.skipStart !== -1) {
            this.skipped.push({ start: this.skipStart, end: this.scanner.tokenEnd })
            this.depth = this.skipDepth
            this.skipStart = -1
        }
        this.depth--
        this.events.push(`</${this.scanner.elementSpace}:${name}`)
    }
}

function scan(xml: string, recorder = new Recorder(), blockSize = xml.length, options: Partial<NamespaceScannerOptions> = {}): Recorder {
    const scanner = new NamespaceScanner(recorder, 'content.xml', { namespaces: NAMESPACES, ...options })
    recorder.scanner = scanner
    for (let index = 0; index < xml.length; index += blockSize) scanner.write(xml.substring(index, index + blockSize))
    scanner.end()
    return recorder
}

function failure(xml: string, recorder?: Recorder): { code: string, message: string } {
    try {
        scan(xml, recorder)
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, String(error))
        return { code: error.code, message: error.message }
    }
    assert.fail(`no error for ${xml.substring(0, 80)}`)
}

test('the number of the namespace decides, not the prefix', () => {
    const { events } = scan(`<x:a xmlns:x="${TABLE}" xmlns="${OFFICE}" xmlns:other="urn:other"><b x:n="1" n="2" other:n="3"/><other:b/></x:a>`)
    assert.deepEqual(events, ['<1:a', '<2:b 1:n=1 0:n=2 0:n=3', '</2:b', '<0:b', '</0:b', '</1:a'])
})

test('getIn finds the attribute of one namespace in each order', () => {
    const found: (string | undefined)[] = []
    for (const xml of [`<a ${DECLARED} c:type="error" o:type="string"/>`, `<a ${DECLARED} o:type="string" c:type="error"/>`]) {
        const handler: NamespaceHandler = {
            wantsText: false,
            open(_name, attributes) { found.push(attributes.getIn(2, 'type'), attributes.getIn(3, 'type'), attributes.getIn(1, 'type')) },
            text() {},
            close() {}
        }
        new NamespaceScanner(handler, 'content.xml', { namespaces: NAMESPACES }).write(xml)
    }
    assert.deepEqual(found, ['string', 'error', undefined, 'string', 'error', undefined])
})

test('a declaration after the attribute that uses it, and a new declaration inside an element', () => {
    const { events } = scan(`<p:a p:n="1" xmlns:p="${TABLE}"><p:b xmlns:p="${OFFICE}" p:n="2"><p:c/></p:b><p:d/></p:a>`)
    assert.deepEqual(events, ['<1:a 1:n=1', '<2:b 2:n=2', '<2:c', '</2:c', '</2:b', '<1:d', '</1:d', '</1:a'])
})

test('an empty default declaration removes the default namespace', () => {
    assert.deepEqual(scan(`<a xmlns="${TABLE}"><b xmlns=""/><c/></a>`).events, ['<1:a', '<0:b', '</0:b', '<1:c', '</1:c', '</1:a'])
})

test('the first of two attributes with the same expanded name wins', () => {
    const { events } = scan(`<a ${DECLARED} xmlns:t2="${TABLE}" t:n="1" t2:n="2"/>`)
    assert.equal(events[0], '<0:a 1:n=1 1:n=2')
    const attributes = new NamespaceAttributes()
    attributes.names.push('n', 'n')
    attributes.values.push('1', '2')
    attributes.spaces.push(1, 1)
    attributes.count = 2
    assert.equal(attributes.getIn(1, 'n'), '1')
})

test('the prefix xml needs no declaration', () => {
    assert.deepEqual(scan('<a xml:id="i" xml:space="preserve"/>').events, ['<0:a 0:id=i 0:space=preserve', '</0:a'])
    assert.deepEqual(scan('<a xmlns:xml="http://www.w3.org/XML/1998/namespace" xml:id="i"/>').events, ['<0:a 0:id=i', '</0:a'])
})

test('bad declarations, prefixes and names are BAD_XML', () => {
    const cases: [string, RegExp][] = [
        ['<p:a/>', /prefix that is not bound/],
        ['<a p:n="1"/>', /prefix that is not bound/],
        [`<a><p:b xmlns:p="${TABLE}"/><p:c/></a>`, /prefix that is not bound/],
        [`<:a xmlns="${TABLE}"/>`, /prefix that is not bound/],
        [`<a xmlns="${TABLE}" :n="1"/>`, /prefix that is not bound/],
        ['<a xmlns:xml="urn:other"/>', /namespace declaration is not valid/],
        ['<a xmlns:xmlns="urn:other"/>', /namespace declaration is not valid/],
        ['<a xmlns:p="http://www.w3.org/XML/1998/namespace"/>', /namespace declaration is not valid/],
        ['<a xmlns:p="http://www.w3.org/2000/xmlns/"/>', /namespace declaration is not valid/],
        ['<a xmlns:p=""/>', /namespace declaration is not valid/],
        ['<a xmlns:=""/>', /namespace declaration is not valid/],
        [`<a xmlns:p="${TABLE}" xmlns:p="${OFFICE}"/>`, /same attribute twice/],
        ['<a></b>', /does not name the open element/],
        [`<a ${DECLARED}><t:b></o:b></a>`, /does not name the open element/],
        ['</a>', /an end tag has no start tag/],
        ['<a>', /ends before all elements close/],
        ['<a><b', /ends inside a token/],
        ['<!DOCTYPE a><a/>', /DOCTYPE/],
        ['<a=">">', /name is not valid/],
        [`<a'b/>`, /name is not valid/],
        ['<a<b/>', /name is not valid/],
        ['<></>', /has no name/]
    ]
    for (const [xml, message] of cases) {
        const error = failure(xml)
        assert.equal(error.code, 'BAD_XML', xml)
        assert.match(error.message, message, xml)
    }
})

test('the limits of names, declarations, prefixes and depth', () => {
    const name = 'n'.repeat(1024)
    assert.equal(scan(`<${name}></${name}>`).events.length, 2)
    assert.deepEqual(failure(`<${name}n/>`), { code: 'LIMIT', message: 'content.xml has an element name longer than 1024 characters' })
    let many = ''
    for (let index = 0; index < 1024; index++) many += ` xmlns:p${index}="urn:z"`
    assert.equal(scan(`<a${many}/>`).events.length, 2)
    assert.deepEqual(failure(`<a${many}><b xmlns:q="urn:z"/></a>`), { code: 'LIMIT', message: 'content.xml has more than 1024 namespace declarations in scope' })
    assert.deepEqual(failure(`<a${many} xmlns:q="urn:z"/>`), { code: 'LIMIT', message: 'content.xml has an element with more than 1024 namespace declarations' })
    assert.equal(scan(`<a>${`<b${many.substring(0, many.indexOf(' xmlns:p1000='))}></b>`.repeat(3)}</a>`).events.length, 8)
    let wide = ''
    for (let index = 0; index < 3; index++) wide += `<a xmlns:${String(index)}${'p'.repeat(400000)}="urn:z">`
    assert.deepEqual(failure(wide), { code: 'LIMIT', message: 'content.xml has more than 1048576 characters of namespace declarations in scope' })
    assert.equal(scan('<a>'.repeat(256) + '</a>'.repeat(256)).events.length, 512)
    assert.equal(failure('<a>'.repeat(257)).code, 'LIMIT')
})

test('a raw line end or tab in an attribute value is one space, and a reference stays', () => {
    assert.deepEqual(scan('<a n="1\r\n2\n3\r4\t5\n\n6&#10;7&#9;8"/>').events, ['<0:a n=1 2 3 4 5  6\n7\t8'.replace('a n', 'a 0:n'), '</0:a'])
})

test('skipElement ends at the end tag of its own element', () => {
    const inner = `<t:x><t:x/><!-- </t:x> --><![CDATA[</t:x>]]><?p </t:x> ?><t:y n="</t:x>" m='>'>text</t:y><t:x></t:x></t:x>`
    const xml = `<a ${DECLARED}><t:x n="1">${inner}</t:x><t:x/><t:z/></a>`
    for (const size of [1, 7, 100, xml.length]) {
        const recorder = scan(xml, new Recorder('x'), size)
        assert.deepEqual(recorder.events, ['<0:a', '<1:x 0:n=1', '</1:x', '<1:x', '</1:x', '<1:z', '</1:z', '</0:a'], String(size))
        assert.equal(xml.substring(recorder.skipped[0].start, recorder.skipped[0].end), `<t:x n="1">${inner}</t:x>`)
    }
})

test('skipElement refuses what the parser refuses', () => {
    assert.match(failure('<a><x><b></b></y></a>', new Recorder('x')).message, /does not name the open element/)
    assert.match(failure('<a><x><b=">"></b></x></a>', new Recorder('x')).message, /name is not valid/)
    assert.match(failure('<a><x><!DOCTYPE b></x></a>', new Recorder('x')).message, /DOCTYPE/)
    assert.match(failure('<a><x><b>', new Recorder('x')).message, /ends before all elements close/)
    assert.equal(failure(`<a><x>${'<b>'.repeat(255)}`, new Recorder('x')).code, 'LIMIT')
    assert.equal(scan(`<a><x>${'<b>'.repeat(254)}${'</b>'.repeat(254)}</x></a>`, new Recorder('x')).events.length, 4)
})

test('skipElement drops a text that is longer than one token', () => {
    const recorder = new Recorder('x')
    const scanner = new NamespaceScanner(recorder, 'content.xml', { namespaces: NAMESPACES })
    recorder.scanner = scanner
    scanner.write('<a><x>')
    const block = 'QUJD'.repeat(16384)
    for (let index = 0; index < 64; index++) scanner.write(block)
    scanner.write('</x></a>')
    scanner.end()
    assert.deepEqual(recorder.events, ['<0:a', '<0:x', '</0:x', '</0:a'])
})

test('a scanner with a saved scope reads one element from the middle of a part', () => {
    const element = '<t:x o:n="1"><t:y/>text</t:x>'
    const xml = `<a ${DECLARED}><b xmlns:t="${OFFICE}"/><c>${element}</c></a>`
    const first = scan(xml, new Recorder('x'))
    const { start, end } = first.skipped[0]
    assert.deepEqual(first.scope, { depth: 2, prefixes: ['t', 'o', 'c'], spaces: [1, 2, 3] })
    const second = scan(xml.substring(start, end), new Recorder(), end - start, { scope: first.scope, baseOffset: start })
    assert.deepEqual(second.events, ['<1:x 2:n=1', '<1:y', '</1:y', 't:text', '</1:x'])
    assert.equal(second.scanner.tokenEnd, end)
    assert.throws(() => scan('</a>', new Recorder(), 4, { scope: first.scope }), /an end tag has no start tag/)
})

class Prng {
    constructor(private state: number) {}

    below(limit: number): number {
        this.state = (Math.imul(this.state, 1664525) + 1013904223) >>> 0
        return (this.state >>> 8) % limit
    }
}

const PIECES = [
    '<x>', '</x>', '<x/>', '<b>', '</b>', '<b/>', '<t:x>', '</t:x>', `<b n=">">`, `<b n='</x>'/>`, `<b n = "/>" >`, '<!-- <x> -->', '<![CDATA[</x>]]>',
    '<?p <x>?>', 'text', ' ', '>', '"', "'", '=', '/', '<', '&amp;', '<b n="1"m="2">', '<b "=">">', '<b /n="1">', '</x >', '</ x>', '<x\n>', '<!', ']]>', '-->'
]

test('the skip and the full parser find the same end of an element, for each block size', () => {
    const prng = new Prng(20261225)
    let accepted = 0
    for (let round = 0; round < 30000; round++) {
        let inner = ''
        const count = prng.below(9)
        for (let index = 0; index < count; index++) {
            const piece = PIECES[prng.below(PIECES.length)]
            inner += prng.below(3) === 0 ? `<x>${piece}</x>` : piece
        }
        const xml = `<a ${DECLARED}><x>${inner}</x><end/></a>`
        let parsed: Recorder
        try {
            parsed = scan(xml, new Recorder('x', false))
        } catch (error) {
            assert.ok(error instanceof XlsxReadError, `${xml}: ${String(error)}`)
            continue
        }
        accepted++
        for (const size of [1, 5, xml.length]) {
            const skipped = scan(xml, new Recorder('x'), size)
            assert.deepEqual(skipped.skipped, parsed.skipped, xml)
            assert.deepEqual(skipped.events, parsed.events, xml)
        }
    }
    assert.ok(accepted > 3000, `only ${accepted} files are valid`)
})

test('pauses and names that are not ASCII give the same events in a latin1 view', () => {
    const xml = `<größe:日本 xmlns:größe="${TABLE}" größe:ñ="é&amp;ü" n="日"><größe:x>skipped é</größe:x>text é<größe:y/></größe:日本>`
    const view = Buffer.from(xml).toString('latin1')
    const decode = (text: string): string => Buffer.from(text, 'latin1').toString('utf8')
    const expected = scan(xml, new Recorder('x')).events
    assert.equal(expected.length, 7)
    for (const size of [1, 3, 11, view.length]) {
        const recorder = new Recorder('x')
        const handler: NamespaceHandler = {
            wantsText: true,
            pauseRequested: false,
            open(name, attributes) {
                for (let index = 0; index < attributes.count; index++) attributes.names[index] = decode(attributes.names[index])
                recorder.open(decode(name), attributes)
                handler.pauseRequested = true
            },
            text(text) { recorder.text(text); handler.pauseRequested = true },
            close(name) { recorder.close(decode(name)); handler.pauseRequested = true }
        }
        const scanner = new NamespaceScanner(handler, 'content.xml', { namespaces: NAMESPACES, rawDecoder: decode })
        recorder.scanner = scanner
        let pauses = 0
        for (let index = 0; index < view.length; index += size) {
            scanner.write(view.substring(index, index + size))
            while (scanner.paused) {
                pauses++
                handler.pauseRequested = false
                scanner.resume()
            }
        }
        scanner.end()
        assert.ok(pauses >= 5)
        assert.deepEqual(recorder.events, expected)
    }
})
