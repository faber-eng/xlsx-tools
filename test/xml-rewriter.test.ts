import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { rewriteXml, XmlRewriter, XmlRewriteHandler, XmlTagEdit, XML_OUTPUT_BUFFER_CHARS, MAX_HELD_CHARS } from '../src/xml-rewriter'
import { XlsxReadError } from '../src/xlsx-read-error'

async function* split(bytes: Buffer, size: number): AsyncGenerator<Uint8Array> {
    for (let at = 0; at < bytes.length; at += size) yield bytes.subarray(at, Math.min(at + size, bytes.length))
}

async function run(xml: string, handler: XmlRewriteHandler, size = 1 << 20, maxHeldChars?: number): Promise<string> {
    const parts: Buffer[] = []
    await rewriteXml(split(Buffer.from(xml), size), handler, 'test.xml', bytes => { parts.push(Buffer.from(bytes)) }, maxHeldChars)
    return Buffer.concat(parts).toString('utf8')
}

const SAMPLE = '\uFEFF<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<!-- c < > -->\n<worksheet xmlns="urn:a" xmlns:x="urn:x">\n  <dimension ref="A1:C3"/>\n  <sheetData>\n    <row r="1" spans="1:3"><c r="A1" t="s"><v>0</v></c><c r="B1"><f t="shared" si="0" ref="B1:B2">A1+1</f><v>2</v></c></row>\n    <row r="2"><c r="A2" t="inlineStr"><is><t xml:space="preserve">a &amp; b &lt; c ü 日本</t></is></c><x:ext a=\'1\' b="x>y"/></row>\n  </sheetData>\n  <![CDATA[ raw <> ]]>\n</worksheet>\n'

test('with no edits the output equals the input for every block size', async () => {
    for (const size of [1, 2, 3, 5, 7, 16, 64, 1000, 1 << 20]) {
        assert.equal(await run(SAMPLE, {}, size), SAMPLE, `size ${size}`)
    }
})

test('with a handler that edits nothing the output equals the input', async () => {
    const handler: XmlRewriteHandler = { wantsText: true, open() {}, close() {}, text() {} }
    for (const size of [1, 4, 33, 1 << 20]) assert.equal(await run(SAMPLE, handler, size), SAMPLE, `size ${size}`)
})

test('setAttribute changes one value and keeps the rest of the tag', async () => {
    const handler: XmlRewriteHandler = {
        open(name, attributes, edit) {
            if (name === 'c' && attributes.get('r') === 'A2') edit.setAttribute('r', 'A<"9">&')
            if (name === 'dimension') edit.removeAttribute('ref')
            if (name === 'row' && attributes.get('r') === '2') edit.setAttribute('ht', '20')
        }
    }
    const expected = SAMPLE
        .replace('<dimension ref="A1:C3"/>', '<dimension/>')
        .replace('<c r="A2"', '<c r="A&lt;&quot;9&quot;&gt;&amp;"')
        .replace('<row r="2">', '<row r="2" ht="20">')
    for (const size of [1, 7, 1 << 20]) assert.equal(await run(SAMPLE, handler, size), expected, `size ${size}`)
})

test('setAttribute works with single quotes and a prefix name', async () => {
    const xml = '<a><x:ext a=\'1\' x:b="2"/></a>'
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'ext') { edit.setAttribute('a', "it's"); edit.setAttribute('b', '3') } } }
    assert.equal(await run(xml, {}), xml)
    assert.equal(await run(xml, handler), '<a><x:ext a=\'it&apos;s\' x:b="3"/></a>')
})

test('replaceContent changes the text of an element and escapes it', async () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) { if (name === 'f') edit.replaceContent('SUM(A1:A2)&"<') }
    }
    const expected = SAMPLE.replace('>A1+1</f>', '>SUM(A1:A2)&amp;&quot;&lt;</f>')
    for (const size of [1, 9, 1 << 20]) assert.equal(await run(SAMPLE, handler, size), expected, `size ${size}`)
})

test('replaceContent opens an empty element', async () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'f') edit.replaceContent('1+1') } }
    assert.equal(await run('<c><f t="x"/><v>1</v></c>', handler), '<c><f t="x">1+1</f><v>1</v></c>')
    assert.equal(await run('<c><f/></c>', handler), '<c><f>1+1</f></c>')
    assert.equal(await run('<c><f></f></c>', handler), '<c><f>1+1</f></c>')
})

test('transformContent gets the decoded text and drops child elements', async () => {
    const seen: string[] = []
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name === 'f') edit.transformContent(text => { seen.push(text); return text.toUpperCase() + '&' })
        }
    }
    const xml = '<c><f>a&amp;b<!-- x --><![CDATA[<c>]]></f><v>1</v></c>'
    for (const size of [1, 5, 1 << 20]) {
        seen.length = 0
        assert.equal(await run(xml, handler, size), '<c><f>A&amp;B&lt;C&gt;&amp;</f><v>1</v></c>', `size ${size}`)
        assert.deepEqual(seen, ['a&b<c>'])
    }
})

test('transformContent refuses text past its limit', async () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'f') edit.transformContent(text => text, 10) } }
    await assert.rejects(run('<c><f>' + 'x'.repeat(50) + '</f></c>', handler), (error: unknown) => error instanceof XlsxReadError && error.code === 'LIMIT')
})

test('drop removes an element with its children, also a nested element of the same name', async () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'drop') edit.drop() } }
    const xml = '<a>1<drop><drop>x</drop><b/></drop>2<drop/>3</a>'
    for (const size of [1, 3, 1 << 20]) assert.equal(await run(xml, handler, size), '<a>123</a>', `size ${size}`)
})

test('insertBefore and insertAfter write raw XML around tags', async () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name === 'b') {
                edit.insertBefore('<pre/>')
                edit.insertAfter('<first/>')
            }
        },
        close(name, edit) {
            if (name === 'a') edit.insertBefore('<last/>')
            if (name === 'b') edit.insertAfter('<post/>')
        }
    }
    for (const size of [1, 4, 1 << 20]) assert.equal(await run('<a><b>t</b><c/></a>', handler, size), '<a><pre/><b><first/>t</b><post/><c/><last/></a>', `size ${size}`)
})

test('events inside a dropped element do not reach the handler', async () => {
    const names: string[] = []
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            names.push(name)
            if (name === 'x') edit.drop()
        }
    }
    await run('<a><x><y/></x><z/></a>', handler)
    assert.deepEqual(names, ['a', 'x', 'z'])
})

test('a broken document fails with BAD_XML', async () => {
    await assert.rejects(run('<a><b></a', {}), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_XML')
    await assert.rejects(run('<a>', {}), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_XML')
})

test('a large part goes out in pieces and the pieces stay small', async () => {
    const rows = 40000
    let xml = '<sheetData>'
    for (let row = 1; row <= rows; row++) xml += `<row r="${row}"><c r="A${row}"><f>A${row}+1</f></c></row>`
    xml += '</sheetData>'
    const handler: XmlRewriteHandler = {
        open(name, attributes, edit) {
            if (name === 'row') edit.setAttribute('r', String(Number(attributes.get('r')) + 1))
            if (name === 'f') edit.replaceContent('X'.repeat(200))
        }
    }
    const sizes: number[] = []
    let total = 0
    await rewriteXml(split(Buffer.from(xml), 65536), handler, 'big.xml', bytes => { sizes.push(bytes.length); total += bytes.length })
    assert.ok(sizes.length > 100)
    let largest = 0
    for (let index = 0; index < sizes.length; index++) largest = Math.max(largest, sizes[index])
    assert.ok(largest < 4 * XML_OUTPUT_BUFFER_CHARS, `largest piece ${largest}`)
    assert.ok(total > xml.length)
})


test('the handler gets close for an element with replaced or transformed content, and its edits apply', async () => {
    const closed: string[] = []
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name === 'f') edit.replaceContent('1')
            if (name === 'g') edit.transformContent(text => text + '!')
        },
        close(name, edit) {
            closed.push(name)
            if (name === 'f') {
                edit.insertBefore('<in/>')
                edit.insertAfter('<out/>')
            }
        }
    }
    for (const size of [1, 6, 1 << 20]) {
        closed.length = 0
        assert.equal(await run('<a><f>old</f><g>x<h/></g><f/></a>', handler, size), '<a><f>1<in/></f><out/><g>x!</g><f>1<in/></f><out/></a>', `size ${size}`)
        assert.deepEqual(closed, ['f', 'g', 'f', 'a'])
    }
})

test('the handler gets no close for a dropped element, and two content edits are refused', async () => {
    const closed: string[] = []
    await run('<a><x><y/></x></a>', { open(name, _attributes, edit) { if (name === 'x') edit.drop() }, close(name) { closed.push(name) } })
    assert.deepEqual(closed, ['a'])
    const refused = (error: unknown): boolean => error instanceof Error && !(error instanceof XlsxReadError)
    await assert.rejects(run('<a><x/></a>', { open(_name, _attributes, edit) { edit.replaceContent('1'); edit.drop() } }), refused)
    await assert.rejects(run('<a><x/></a>', { open(_name, _attributes, edit) { edit.drop(); edit.transformContent(text => text) } }), refused)
    await assert.rejects(run('<a><x/></a>', { close(_name, edit) { edit.setAttribute('a', 'b') } }), refused)
})

test('the last attribute edit of a name wins', async () => {
    const run1 = (edits: (edit: XmlTagEdit) => void, xml: string): Promise<string> => run(xml, { open(name, _attributes, edit) { if (name === 'c') edits(edit) } })
    assert.equal(await run1(edit => { edit.setAttribute('t', 's'); edit.setAttribute('t', 'n') }, '<c t="x"/>'), '<c t="n"/>')
    assert.equal(await run1(edit => { edit.setAttribute('t', 's'); edit.removeAttribute('t') }, '<c t="x"/>'), '<c/>')
    assert.equal(await run1(edit => { edit.removeAttribute('t'); edit.setAttribute('t', 's') }, '<c t="x"/>'), '<c t="s"/>')
    assert.equal(await run1(edit => { edit.setAttribute('t', 's'); edit.setAttribute('t', 'n') }, '<c/>'), '<c t="n"/>')
    assert.equal(await run1(edit => { edit.setAttribute('t', 's'); edit.removeAttribute('t') }, '<c/>'), '<c/>')
    assert.equal(await run1(edit => { edit.setAttribute('b', '1'); edit.setAttribute('x:b', '2') }, '<c x:b="0"/>'), '<c x:b="2"/>')
})

test('setAttribute escapes line breaks and tabs', async () => {
    const result = await run('<c/>', { open(_name, _attributes, edit) { edit.setAttribute('v', 'a\nb\rc\td') } })
    assert.equal(result, '<c v="a&#10;b&#13;c&#9;d"/>')
})

test('edits at many block sizes while the output pauses give the same text', async () => {
    const rows = 1500
    let xml = '<sheetData>'
    let expected = '<sheetData>'
    const filler = 'X'.repeat(100)
    for (let row = 1; row <= rows; row++) {
        xml += `<row r="${row}"><c r="A${row}"><f>old${row}</f></c><c r="B${row}"/></row>`
        expected += `<row r="${row + 1}"><c r="A${row}"><f>${filler}</f></c><c r="B${row}"/></row>`
    }
    xml += '</sheetData>'
    expected += '</sheetData>'
    const handler: XmlRewriteHandler = {
        open(name, attributes, edit) {
            if (name === 'row') edit.setAttribute('r', String(Number(attributes.get('r')) + 1))
            if (name === 'f') edit.replaceContent(filler)
        }
    }
    for (const size of [1, 7, 100, 4093, 65536]) {
        const parts: Buffer[] = []
        let writes = 0
        await rewriteXml(split(Buffer.from(xml), size), handler, 'x.xml', async bytes => {
            writes++
            await new Promise<void>(resolve => setImmediate(resolve))
            parts.push(Buffer.from(bytes))
        })
        assert.equal(Buffer.concat(parts).toString(), expected, `size ${size}`)
        assert.ok(writes > 1, `size ${size} writes ${writes}`)
    }
})

test('an edit on the first tag after a byte order mark works', async () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'a') edit.setAttribute('x', '2') } }
    for (const size of [1, 2, 3, 1 << 20]) {
        assert.equal(await run('\uFEFF<a x="1"><b/></a>', handler, size), '\uFEFF<a x="2"><b/></a>', `size ${size}`)
        assert.equal(await run('\uFEFF<?xml version="1.0"?><a x="1"/>', handler, size), '\uFEFF<?xml version="1.0"?><a x="2"/>', `size ${size}`)
    }
})

test('a multi-byte character split across chunks inside an edited tag stays whole', async () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'a') edit.setAttribute('n', '日本') } }
    const xml = '<a t="日本語" u="é😀" n="x">ü日</a>'
    for (const size of [1, 2, 3, 4, 5]) {
        assert.equal(await run(xml, handler, size), '<a t="日本語" u="é😀" n="日本">ü日</a>', `size ${size}`)
    }
})

test('wantsText set in open works when the handler also edits the tag', async () => {
    for (const size of [1, 3, 1 << 20]) {
        const texts: string[] = []
        const handler: XmlRewriteHandler = {
            wantsText: false,
            open(name, _attributes, edit) {
                if (name !== 'n') return
                edit.setAttribute('k', '2')
                this.wantsText = true
            },
            close() { this.wantsText = false },
            text(text) { texts.push(text) }
        }
        assert.equal(await run('<n k="1">hello</n><m>no</m>', handler, size), '<n k="2">hello</n><m>no</m>', `size ${size}`)
        assert.deepEqual(texts, ['hello'], `size ${size}`)
        const around: string[] = []
        const withInsert: XmlRewriteHandler = {
            open(name, _attributes, edit) { if (name === 'n') { edit.insertBefore('<b/>'); this.wantsText = true } },
            close() { this.wantsText = false },
            text(text) { around.push(text) }
        }
        await run('<n>hello</n><m>no</m>', withInsert, size)
        assert.deepEqual(around, ['hello'], `size ${size}`)
    }
})

test('wantsText cleared in close stops the next text', async () => {
    for (const size of [1, 3, 1 << 20]) {
        const texts: string[] = []
        const handler: XmlRewriteHandler = {
            wantsText: true,
            close(name, edit) {
                if (name === 'a') { this.wantsText = false; edit.insertAfter('<z/>') }
            },
            text(text) { texts.push(text) }
        }
        assert.equal(await run('<r><a>one</a>two<b>three</b></r>', handler, size), '<r><a>one</a><z/>two<b>three</b></r>', `size ${size}`)
        assert.deepEqual(texts, ['one'], `size ${size}`)
        const plain: string[] = []
        await run('<r><a>one</a>two</r>', { wantsText: true, close(name) { if (name === 'a') this.wantsText = false }, text(text) { plain.push(text) } }, size)
        assert.deepEqual(plain, ['one'], `size ${size}`)
    }
})

test('insertBefore in close gives the same result for an empty element in both forms', async () => {
    const handler: XmlRewriteHandler = { close(name, edit) { if (name === 'sheetData') edit.insertBefore('<row/>') } }
    for (const size of [1, 3, 1 << 20]) {
        assert.equal(await run('<w><sheetData/></w>', handler, size), '<w><sheetData><row/></sheetData></w>', `self ${size}`)
        assert.equal(await run('<w><sheetData></sheetData></w>', handler, size), '<w><sheetData><row/></sheetData></w>', `pair ${size}`)
        assert.equal(await run('<w><x:sheetData a="1" /></w>', handler, size), '<w><x:sheetData a="1" ><row/></x:sheetData></w>', `prefix ${size}`)
        assert.equal(await run('<w><sheetData a="1" /></w>', handler, size), '<w><sheetData a="1" ><row/></sheetData></w>', `attribute ${size}`)
        assert.equal(await run('<w><sheetData><c/></sheetData></w>', handler, size), '<w><sheetData><c/><row/></sheetData></w>', `content ${size}`)
    }
})

test('an edited empty element with insertBefore in close expands, and keeps both insertAfter parts', async () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) { if (name === 's') { edit.setAttribute('k', '2'); edit.insertBefore('<o1/>'); edit.insertAfter('<a1/>') } },
        close(name, edit) { if (name === 's') { edit.insertBefore('<b2/>'); edit.insertAfter('<a2/>') } }
    }
    const noBefore: XmlRewriteHandler = {
        open: handler.open,
        close(name, edit) { if (name === 's') edit.insertAfter('<a2/>') }
    }
    for (const size of [1, 3, 1 << 20]) {
        assert.equal(await run('<w><s k="1"/></w>', handler, size), '<w><o1/><s k="2"><a1/><b2/></s><a2/></w>', `size ${size}`)
        assert.equal(await run('<w><s k="1"/></w>', noBefore, size), '<w><o1/><s k="2"/><a1/><a2/></w>', `size ${size}`)
        assert.equal(await run('<w><s k="1"></s></w>', handler, size), '<w><o1/><s k="2"><a1/><b2/></s><a2/></w>', `size ${size}`)
    }
})

test('an unprefixed attribute wins over a prefixed one with the same local name', async () => {
    const seen: (string | undefined)[] = []
    const handler: XmlRewriteHandler = {
        open(name, attributes, edit) {
            if (name !== 'c') return
            seen.push(attributes.get('r'))
            edit.setAttribute('r', 'Z9')
        }
    }
    assert.equal(await run('<c x:r="A1" r="B2"/>', handler), '<c x:r="A1" r="Z9"/>')
    assert.equal(await run('<c r="B2" x:r="A1"/>', handler), '<c r="Z9" x:r="A1"/>')
    assert.equal(await run('<c x:r="A1"/>', handler), '<c x:r="Z9"/>')
    assert.deepEqual(seen, ['B2', 'B2', 'A1'])
    assert.equal(await run('<c x:r="A1" r="B2"/>', { open(name, _attributes, edit) { if (name === 'c') edit.removeAttribute('r') } }), '<c x:r="A1"/>')
})

test('an edit with the prefixed choice goes to the prefixed attribute first', async () => {
    const seen: (string | undefined)[] = []
    const handler: XmlRewriteHandler = {
        open(name, attributes, edit) {
            if (name !== 'sheet') return
            seen.push(attributes.getPrefixed('id'))
            edit.setAttribute('id', 'rId9', true)
        }
    }
    assert.equal(await run('<sheet id="rId2" r:id="rId1"/>', handler), '<sheet id="rId2" r:id="rId9"/>')
    assert.equal(await run('<sheet r:id="rId1" id="rId2"/>', handler), '<sheet r:id="rId9" id="rId2"/>')
    assert.equal(await run('<sheet id="rId2"/>', handler), '<sheet id="rId9"/>')
    assert.deepEqual(seen, ['rId1', 'rId1', 'rId2'])
    assert.equal(await run('<sheet id="rId2" r:id="rId1"/>', { open(name, _attributes, edit) { if (name === 'sheet') edit.removeAttribute('id', true) } }), '<sheet id="rId2"/>')
})

test('rawTag returns the tag text as it is in the input', async () => {
    const tags: string[] = []
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) { if (name === 'c' || name === 'e') tags.push(edit.rawTag()) },
        close(name, edit) { if (name === 'e') tags.push(edit.rawTag()) }
    }
    const xml = '<w><c  r="A1"\n s=\'2\'>t</c><e a="1"/><e></e></w>'
    for (const size of [1, 3, 1 << 20]) {
        tags.length = 0
        assert.equal(await run(xml, handler, size), xml, `size ${size}`)
        assert.deepEqual(tags, ['<c  r="A1"\n s=\'2\'>', '<e a="1"/>', '<e a="1"/>', '<e>', '</e>'], `size ${size}`)
    }
})

test('rawTag is the unchanged text for a tag whose attribute is edited, and for a held-back self-closing tag', async () => {
    const seen: string[] = []
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name !== 's') return
            seen.push(edit.rawTag())
            edit.setAttribute('k', '2')
            edit.insertAfter('<a/>')
            seen.push(edit.rawTag())
        },
        close(name, edit) { if (name === 's') edit.insertBefore('<b/>') }
    }
    assert.equal(await run('<w><s k="1"/></w>', handler), '<w><s k="2"><a/><b/></s></w>')
    assert.deepEqual(seen, ['<s k="1"/>', '<s k="1"/>'])
})

function pausedRun(xml: string, handler: XmlRewriteHandler, size: number, atPause: (rewriter: XmlRewriter) => string): string {
    const rewriter = new XmlRewriter(handler, 'test.xml')
    let output = ''
    for (let at = 0; at < xml.length; at += size) {
        rewriter.write(xml.substring(at, at + size))
        while (rewriter.paused) {
            output += rewriter.takeOutput() + atPause(rewriter)
            rewriter.resume()
        }
    }
    rewriter.end()
    return output + rewriter.takeOutput()
}

test('pauseBefore pauses with the output up to the tag, and the tag follows after resume', () => {
    const handler: XmlRewriteHandler = {
        open(name, attributes, edit) { if (name === 'row' && attributes.get('r') === '2') edit.pauseBefore() }
    }
    const xml = '<w><row r="1"><c/></row><row r="2"><c/></row><row r="3"/></w>'
    for (const size of [1, 2, 7, 1 << 20]) {
        const seenAtPause: string[] = []
        const output = pausedRun(xml, handler, size, rewriter => { seenAtPause.push(rewriter.outputLength.toString()); return '<mid/>' })
        assert.equal(output, '<w><row r="1"><c/></row><mid/><row r="2"><c/></row><row r="3"/></w>', `size ${size}`)
        assert.deepEqual(seenAtPause, ['0'], `size ${size}`)
    }
})

test('pauseBefore on a self-closing tag and on an end tag keeps the tag after the written text', () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) { if (name === 'e') edit.pauseBefore() },
        close(name, edit) { if (name === 'sheetData') edit.pauseBefore() }
    }
    const xml = '<w><sheetData><e a="1"/><x/></sheetData></w>'
    for (const size of [1, 4, 1 << 20]) {
        let count = 0
        const output = pausedRun(xml, handler, size, () => `<p${++count}/>`)
        assert.equal(output, '<w><sheetData><p1/><e a="1"/><x/><p2/></sheetData></w>', `size ${size}`)
    }
})

test('a self-closing tag with an attribute edit still waits for its close, with pauseBefore on the next tag', () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name === 'e') edit.setAttribute('a', '2')
            if (name === 'n') edit.pauseBefore()
        },
        close(name, edit) { if (name === 'e') edit.insertBefore('<in/>') }
    }
    const xml = '<w><e a="1"/><n/></w>'
    for (const size of [1, 5, 1 << 20]) {
        const output = pausedRun(xml, handler, size, () => '<mid/>')
        assert.equal(output, '<w><e a="2"><in/></e><mid/><n/></w>', `size ${size}`)
    }
})

test('pauseBefore with setAttribute and removeAttribute writes the tag with the new attributes after the resume', () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name === 'e') { edit.setAttribute('a', '2'); edit.removeAttribute('b'); edit.pauseBefore() }
            if (name === 's') { edit.setAttribute('k', '9'); edit.pauseBefore() }
        }
    }
    const xml = '<w><a/><e a="1" b="x"><t/></e><s k="1"/><z/></w>'
    for (const size of [1, 2, 3, 7, 1 << 20]) {
        let count = 0
        const output = pausedRun(xml, handler, size, () => `<p${++count}/>`)
        assert.equal(output, '<w><a/><p1/><e a="2"><t/></e><p2/><s k="9"/><z/></w>', `size ${size}`)
    }
})

test('pauseBefore on two tags in a row pauses two times', () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'a' || name === 'b') edit.pauseBefore() } }
    for (const size of [1, 2, 3, 7, 1 << 20]) {
        let count = 0
        const output = pausedRun('<w><a/><b x="1"/></w>', handler, size, () => `<p${++count}/>`)
        assert.equal(output, '<w><p1/><a/><p2/><b x="1"/></w>', `size ${size}`)
    }
})

test('pauseBefore with drop drops the element after the resume', () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'e') { edit.pauseBefore(); edit.drop() } } }
    for (const size of [1, 2, 3, 7, 1 << 20]) {
        const output = pausedRun('<w><a/><e k="1"><t/></e><z/></w>', handler, size, () => '<p/>')
        assert.equal(output, '<w><a/><p/><z/></w>', `size ${size}`)
    }
})

test('pauseBefore with an edit that it cannot do refuses with a clear error', () => {
    const refused: [string, (edit: XmlTagEdit) => void][] = [
        ['insertBefore', edit => edit.insertBefore('<in/>')],
        ['insertAfter', edit => edit.insertAfter('<in/>')],
        ['replaceContent', edit => edit.replaceContent('x')],
        ['transformContent', edit => edit.transformContent(text => text)],
        ['holdForChild', edit => edit.holdForChild()],
        ['keepHeld', edit => edit.keepHeld()],
        ['dropHeld', edit => edit.dropHeld()]
    ]
    for (const [label, apply] of refused) {
        const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'e') { edit.setAttribute('a', '2'); apply(edit); edit.pauseBefore() } } }
        for (const size of [1, 7, 1 << 20]) {
            assert.throws(() => pausedRun('<w><a/><e a="1">t</e></w>', handler, size, () => '<p/>'), new Error(`pauseBefore does not work with ${label} on a start tag`), `${label} size ${size}`)
        }
    }
})

test('pauseBefore in an end tag with insertBefore or insertAfter refuses with a clear error', () => {
    for (const label of ['insertBefore', 'insertAfter'] as const) {
        const handler: XmlRewriteHandler = { close(name, edit) { if (name === 'e') { edit[label]('<in/>'); edit.pauseBefore() } } }
        for (const size of [1, 7, 1 << 20]) {
            assert.throws(() => pausedRun('<w><e>t</e></w>', handler, size, () => '<p/>'), new Error(`pauseBefore does not work with ${label} on an end tag`), `${label} size ${size}`)
        }
    }
})

test('pauseBefore with an attribute edit on a self-closing tag refuses insertBefore in its end event', () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) { if (name === 'e') { edit.setAttribute('a', '2'); edit.pauseBefore() } },
        close(name, edit) { if (name === 'e') edit.insertBefore('<in/>') }
    }
    for (const size of [1, 7, 1 << 20]) {
        assert.throws(() => pausedRun('<w><a/><e a="1"/><z/></w>', handler, size, () => '<p/>'), /insertBefore in the end event of a self-closing tag/, `size ${size}`)
    }
})

const HELD_XML = '<r><c r="A1" t="str" s="1"> <f>x</f><v>1</v></c><c r="B1" t="str"><v>keep</v></c><c r="C1" t="b"/><c r="D1" t="e"></c></r>'

function heldHandler(): XmlRewriteHandler {
    let inFormula = false
    return {
        open(name, attributes, edit) {
            if (name === 'c') {
                inFormula = false
                if (attributes.get('t') !== undefined) edit.holdForChild()
            } else if (name === 'f') {
                inFormula = true
                edit.removeHeldAttribute('t')
            } else if (name === 'v' && inFormula) {
                edit.drop()
            }
        }
    }
}

test('holdForChild lets the next tag remove an attribute of the held tag, for every block size', async () => {
    const expected = '<r><c r="A1" s="1"> <f>x</f></c><c r="B1" t="str"><v>keep</v></c><c r="C1" t="b"/><c r="D1" t="e"></c></r>'
    for (const size of [1, 2, 3, 5, 7, 16, 1 << 20]) assert.equal(await run(HELD_XML, heldHandler(), size), expected, `size ${size}`)
})

test('holdForChild with edits of the same tag keeps the attribute edits and the text between the tags', async () => {
    const handler: XmlRewriteHandler = {
        open(name, _attributes, edit) {
            if (name === 'c') {
                edit.setAttribute('r', 'Z9')
                edit.holdForChild()
            } else if (name === 'f') {
                edit.removeHeldAttribute('t')
            }
        }
    }
    for (const size of [1, 4, 1 << 20]) assert.equal(await run('<r><c r="A1" t="str">\n  <f>x</f></c></r>', handler, size), '<r><c r="Z9">\n  <f>x</f></c></r>', `size ${size}`)
})

const HELD_FILLERS: Record<string, (length: number) => string> = {
    comments: length => '<!--' + 'x'.repeat(length - 7) + '-->',
    manyComments: length => '<!--c-->'.repeat(Math.floor(length / 8)),
    instructions: length => '<?p ' + 'x'.repeat(length - 6) + '?>',
    manyInstructions: length => '<?p?>'.repeat(Math.floor(length / 5)),
    cdata: length => '<![CDATA[' + 'x'.repeat(length - 12) + ']]>',
    whitespace: length => ' \n'.repeat(Math.floor(length / 2)),
    text: length => 'ab'.repeat(Math.floor(length / 2))
}

function heldWithFiller(filler: string): string {
    return `<r><c r="A1" t="str" s="1">${filler}<f>x</f><v>1</v></c><c r="B1"/></r>`
}

test('a held tag followed by a long run of non-element tokens is a LIMIT error, and a run under the limit is correct', async () => {
    const limit = 3000
    const expected = (filler: string): string => `<r><c r="A1" s="1">${filler}<f>x</f></c><c r="B1"/></r>`
    for (const [kind, make] of Object.entries(HELD_FILLERS)) {
        for (const size of [1, 3, 4096, 65536]) {
            const under = make(limit - 200)
            assert.equal(await run(heldWithFiller(under), heldHandler(), size, limit), expected(under), `${kind} under, size ${size}`)
            await assert.rejects(
                () => run(heldWithFiller(make(limit + 200)), heldHandler(), size, limit),
                (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes(`more than ${limit} characters after a held tag`),
                `${kind} over, size ${size}`
            )
        }
    }
})

test('the held tag limit is 4 MiB, and one large block cannot pass it', async () => {
    assert.equal(MAX_HELD_CHARS, 4 * 1048576)
    const over = heldWithFiller(HELD_FILLERS.manyComments(MAX_HELD_CHARS + 1000))
    for (const size of [4096, 65536, over.length]) {
        await assert.rejects(() => run(over, heldHandler(), size), (error: XlsxReadError) => error.code === 'LIMIT' && error.message.includes(`more than ${MAX_HELD_CHARS} characters after a held tag`), `size ${size}`)
    }
    const under = HELD_FILLERS.manyComments(MAX_HELD_CHARS - 100000)
    const output = await run(heldWithFiller(under), heldHandler(), 65536)
    assert.equal(output, `<r><c r="A1" s="1">${under}<f>x</f></c><c r="B1"/></r>`)
})

test('the window stays under the limit while a tag is held, with the check at each write', () => {
    const limit = 5000
    const block = 700
    const rewriter = new XmlRewriter(heldHandler(), 'test.xml', limit)
    rewriter.write('<r><c r="A1" t="str">')
    let largest = 0
    assert.throws(() => {
        for (let count = 0; count < 1000; count++) {
            rewriter.write('<!--' + 'x'.repeat(block - 7) + '-->')
            largest = Math.max(largest, rewriter.windowLength)
        }
    }, (error: XlsxReadError) => error.code === 'LIMIT')
    assert.ok(largest <= limit, `window ${largest}`)
})

test('a tag that pauses the rewriter cannot grow the window: the scanner refuses a write until resume', () => {
    const handler: XmlRewriteHandler = { open(name, _attributes, edit) { if (name === 'c') edit.pauseBefore() } }
    const rewriter = new XmlRewriter(handler, 'test.xml', 5000)
    rewriter.write('<r><c r="A1"/>')
    assert.equal(rewriter.paused, true)
    assert.throws(() => rewriter.write('<!--c-->'), /paused/)
})

test('holdForChild with a held self-closing tag and a drop still give the old output', async () => {
    assert.equal(await run(HELD_XML, heldHandler(), 1, 100), '<r><c r="A1" s="1"> <f>x</f></c><c r="B1" t="str"><v>keep</v></c><c r="C1" t="b"/><c r="D1" t="e"></c></r>')
})
