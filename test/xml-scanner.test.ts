import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { MAX_XML_DEPTH, MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler, XmlScanner } from '../src/xml-scanner'
import { XlsxReadError } from '../src/xlsx-read-error'

class Recorder implements XmlHandler {
    wantsText = true
    pauseRequested = false
    pauseEvery = 0
    events: string[] = []
    starts: number[] = []
    ends: number[] = []
    scanner: XmlScanner | undefined
    skip: string | undefined
    private count = 0

    private step(): void {
        this.count++
        if (this.pauseEvery > 0 && this.count % this.pauseEvery === 0) this.pauseRequested = true
    }

    open(name: string, attributes: XmlAttributes): void {
        let text = `<${name}`
        for (let index = 0; index < attributes.count; index++) text += ` ${attributes.names[index]}=${attributes.values[index]}`
        this.events.push(text)
        this.starts.push((this.scanner as XmlScanner).tokenStart)
        this.ends.push((this.scanner as XmlScanner).tokenEnd)
        if (this.skip === name) (this.scanner as XmlScanner).skipToClose(name)
        this.step()
    }

    text(text: string): void {
        this.events.push(`t:${text}`)
        this.step()
    }

    close(name: string): void {
        this.events.push(`</${name}`)
        this.step()
    }
}

class Prng {
    constructor(private state: number) {}

    below(limit: number): number {
        this.state = (Math.imul(this.state, 1664525) + 1013904223) >>> 0
        return this.state % limit
    }
}

function joinedText(events: string[]): string[] {
    const merged: string[] = []
    for (let index = 0; index < events.length; index++) {
        const event = events[index]
        if (event.startsWith('t:') && merged.length > 0 && merged[merged.length - 1].startsWith('t:')) merged[merged.length - 1] += event.substring(2)
        else merged.push(event)
    }
    return merged
}

function scanAll(xml: string, blockSize: number, pauseEvery = 0, seed = 1): Recorder {
    const recorder = new Recorder()
    const scanner = new XmlScanner(recorder, 'test')
    recorder.scanner = scanner
    recorder.pauseEvery = pauseEvery
    const rng = new Prng(seed)
    let position = 0
    while (position < xml.length) {
        const size = blockSize > 0 ? blockSize : 1 + rng.below(40)
        scanner.write(xml.substring(position, position + size))
        position += size
        while (scanner.paused) {
            recorder.pauseRequested = false
            scanner.resume()
        }
    }
    scanner.end()
    return recorder
}

const sample = '<?xml version="1.0"?><a x="1&amp;2"><b>one &lt; two</b><!-- c --><c/><d><![CDATA[raw <x>]]></d><e y=\'q\'>t</e></a>'

test('pause and resume give the same events as one write', () => {
    const expected = joinedText(scanAll(sample, 1000000).events)
    for (const size of [1, 2, 3, 7, 0]) {
        for (const pauseEvery of [0, 1, 2, 5]) {
            for (let seed = 1; seed <= 5; seed++) {
                const recorder = scanAll(sample, size, pauseEvery, seed)
                assert.deepEqual(joinedText(recorder.events), expected, `size ${size}, pause ${pauseEvery}, seed ${seed}`)
            }
        }
    }
})

test('tokenStart and tokenEnd are byte offsets in a latin1 view', () => {
    const xml = '<a><bb c="1">text</bb><d/></a>'
    const recorder = new Recorder()
    const scanner = new XmlScanner(recorder, 'test', { baseOffset: 100 })
    recorder.scanner = scanner
    for (let index = 0; index < xml.length; index += 4) scanner.write(xml.substring(index, index + 4))
    scanner.end()
    assert.deepEqual(recorder.starts, [100, 103, 100 + xml.indexOf('<d/>')])
    assert.deepEqual(recorder.ends, [103, 100 + xml.indexOf('text'), 100 + xml.indexOf('<d/>') + 4])
})

test('skipToClose skips comments and CDATA', () => {
    const xml = '<w><t><r>x</r><!-- </t> --><![CDATA[ </t> ]]><?pi </t> ?><s:t/></s:t><after/></w>'
    for (const size of [1, 3, 5, 1000]) {
        const recorder = new Recorder()
        recorder.skip = 't'
        const scanner = new XmlScanner(recorder, 'test')
        recorder.scanner = scanner
        for (let index = 0; index < xml.length; index += size) scanner.write(xml.substring(index, index + size))
        scanner.end()
        assert.deepEqual(joinedText(recorder.events), ['<w', '<t', '</t', '<after', '</after', '</w'], `size ${size}`)
    }
})

test('skipToClose of an empty element does not skip', () => {
    const recorder = new Recorder()
    recorder.skip = 't'
    const scanner = new XmlScanner(recorder, 'test')
    recorder.scanner = scanner
    scanner.write('<w><t/><u></u></w>')
    scanner.end()
    assert.deepEqual(recorder.events, ['<w', '<t', '</t', '<u', '</u', '</w'])
})

test('depth 256 passes, 257 fails', () => {
    const nested = (depth: number): string => '<a>'.repeat(depth) + '</a>'.repeat(depth)
    const pass = new Recorder()
    const passScanner = new XmlScanner(pass, 'test')
    pass.scanner = passScanner
    passScanner.write(nested(MAX_XML_DEPTH))
    passScanner.end()
    const fail = new Recorder()
    const failScanner = new XmlScanner(fail, 'test')
    fail.scanner = failScanner
    assert.throws(() => failScanner.write(nested(MAX_XML_DEPTH + 1)), (error: unknown) => error instanceof XlsxReadError && error.code === 'LIMIT' && /256 levels/.test(error.message))
})

test('a numeric reference to a surrogate fails', () => {
    const recorder = new Recorder()
    const scanner = new XmlScanner(recorder, 'test')
    recorder.scanner = scanner
    assert.throws(() => scanner.write('<a>&#xD800;</a>'), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_XML')
})

test('an end tag before any start tag fails, so the depth cannot go below zero', () => {
    const recorder = new Recorder()
    const scanner = new XmlScanner(recorder, 'test')
    recorder.scanner = scanner
    assert.throws(() => scanner.write('</a><a>'), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_XML' && /no start tag/.test(error.message))
    const bypass = new Recorder()
    const bypassScanner = new XmlScanner(bypass, 'test')
    bypass.scanner = bypassScanner
    const closes = '</a>'.repeat(300)
    assert.throws(() => bypassScanner.write(closes + '<a>'.repeat(MAX_XML_DEPTH + 40)), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_XML')
})

test('skipToClose does not end at an end tag inside a quoted attribute value', () => {
    const xml = '<w><t><r a="</t>" b=\'</t>\'>x</r></t><after/></w>'
    for (const size of [1, 3, 5, 1000]) {
        const recorder = new Recorder()
        recorder.skip = 't'
        const scanner = new XmlScanner(recorder, 'test')
        recorder.scanner = scanner
        for (let index = 0; index < xml.length; index += size) scanner.write(xml.substring(index, index + size))
        scanner.end()
        assert.deepEqual(joinedText(recorder.events), ['<w', '<t', '</t', '<after', '</after', '</w'], `size ${size}`)
    }
})

test('a high and a low surrogate reference make one character', () => {
    for (const text of ['&#xD83D;&#xDE00;', '&#55357;&#56832;', '&#xd83d;&#xde00;']) {
        const recorder = new Recorder()
        const scanner = new XmlScanner(recorder, 'test')
        recorder.scanner = scanner
        scanner.write(`<a v="x${text}y">p${text}q</a>`)
        scanner.end()
        assert.deepEqual(recorder.events, ['<a v=x\u{1f600}y', 't:p\u{1f600}q', '</a'], text)
    }
})

test('a lone or reversed surrogate reference fails', () => {
    for (const text of ['&#xD83D;', '&#xDE00;', '&#xDE00;&#xD83D;', '&#xD83D;&#xD83D;', '&#xD83D;x&#xDE00;', '&#xD83D;&amp;', '&#xD83D;&#']) {
        const recorder = new Recorder()
        const scanner = new XmlScanner(recorder, 'test')
        recorder.scanner = scanner
        assert.throws(() => scanner.write(`<a>${text}</a>`), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_XML', text)
    }
})

test('get returns the unprefixed attribute before a prefixed one with the same local name', () => {
    const seen: (string | undefined)[] = []
    const handler: XmlHandler = {
        wantsText: false,
        open(_name, attributes) { seen.push(attributes.get('r'), attributes.get('id')) },
        text() {},
        close() {}
    }
    new XmlScanner(handler, 'a.xml').write('<c x:r="A1" r="B2" r:id="rId1" id="own"/><c x:r="A1"/><c r="B2"/><c a="1"/>')
    assert.deepEqual(seen, ['B2', 'own', 'A1', undefined, 'B2', undefined, undefined, undefined])
})

test('getPrefixed returns the prefixed attribute before an unprefixed one', () => {
    const seen: (string | undefined)[] = []
    const handler: XmlHandler = { wantsText: false, open(_name, attributes) { seen.push(attributes.getPrefixed('id')) }, text() {}, close() {} }
    new XmlScanner(handler, 'a.xml').write('<s id="own" r:id="rId1"/><s r:id="rId1" id="own"/><s id="own"/><s r:id="rId3"/><s a="1"/>')
    assert.deepEqual(seen, ['rId1', 'rId1', 'own', 'rId3', undefined])
})

test('get keeps the old result for attributes without prefixes', () => {
    const attributes: string[] = []
    const handler: XmlHandler = { wantsText: false, open(_name, found) { attributes.push(found.get('r') ?? '-', found.get('t') ?? '-') }, text() {}, close() {} }
    new XmlScanner(handler, 'a.xml').write('<c r="A1" t="s"><v/></c><c r="A2"/>')
    assert.deepEqual(attributes, ['A1', 's', '-', '-', 'A2', '-'])
})

const TOKENS: [string, (chars: number) => string][] = [
    ['a text', chars => 'x'.repeat(chars)],
    ['a start tag', chars => `<b c="${'x'.repeat(chars - 8)}"></b>`],
    ['an empty tag', chars => `<b c="${'x'.repeat(chars - 9)}"/>`],
    ['an end tag', chars => `<b></b${' '.repeat(chars - 4)}>`],
    ['a comment', chars => `<!--${'x'.repeat(chars - 7)}-->`],
    ['a CDATA section', chars => `<![CDATA[${'x'.repeat(chars - 12)}]]>`],
    ['an instruction', chars => `<?p ${'x'.repeat(chars - 6)}?>`]
]

function resultOf(content: string, blockSize: number, skip?: string): string {
    const recorder = new Recorder()
    recorder.skip = skip
    const scanner = new XmlScanner(recorder, 'part.xml')
    recorder.scanner = scanner
    try {
        for (let at = 0; at < content.length; at += blockSize) scanner.write(content.substring(at, at + blockSize))
        scanner.end()
        return 'read'
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, String(error))
        return `${error.code}: ${error.message}`
    }
}

test('the token limit does not depend on the place where a block ends', () => {
    const tooLong = 'LIMIT: part.xml has a tag, a text or a comment longer than 1048576 characters'
    for (const [name, make] of TOKENS) {
        const largest = `<a>${make(MAX_XML_TOKEN_CHARS)}</a>`
        const longer = `<a>${make(MAX_XML_TOKEN_CHARS + 1)}</a>`
        for (const blockSize of [100000, MAX_XML_TOKEN_CHARS + 10, Infinity]) {
            assert.equal(resultOf(largest, blockSize), 'read', `${name}, blocks of ${blockSize}`)
            assert.equal(resultOf(longer, blockSize), tooLong, `${name}, blocks of ${blockSize}`)
            if (name === 'a text') continue
            assert.equal(resultOf(largest, blockSize, 'a'), 'read', `${name} in a skipped element, blocks of ${blockSize}`)
            assert.equal(resultOf(longer, blockSize, 'a'), tooLong, `${name} in a skipped element, blocks of ${blockSize}`)
        }
    }
    assert.equal(resultOf(`<a>${'x'.repeat(2 * MAX_XML_TOKEN_CHARS)}</a>`, 100000, 'a'), 'read', 'a skipped text')
})

test('a token with no end fails soon after the limit', () => {
    const block = 'x'.repeat(16384)
    for (const start of ['<a>', '<a b="', '<a><!--', '<a><![CDATA[', '<a><?p ', '<a></a']) {
        const recorder = new Recorder()
        const scanner = new XmlScanner(recorder, 'part.xml')
        recorder.scanner = scanner
        let given = start.length
        assert.throws(() => {
            scanner.write(start)
            for (; given < 8 * MAX_XML_TOKEN_CHARS; given += block.length) scanner.write(block)
            scanner.end()
        }, (error: unknown) => error instanceof XlsxReadError && error.code === 'LIMIT', start)
        assert.ok(given <= MAX_XML_TOKEN_CHARS + block.length, `${start}: the scanner took ${given} characters`)
    }
})
