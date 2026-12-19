import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { rewriteXml, XmlRewriteHandler, XML_OUTPUT_BUFFER_CHARS } from '../src/xml-rewriter'
import { XlsxReadError } from '../src/xlsx-read-error'

async function* split(bytes: Buffer, size: number): AsyncGenerator<Uint8Array> {
    for (let at = 0; at < bytes.length; at += size) yield bytes.subarray(at, Math.min(at + size, bytes.length))
}

async function run(xml: string, handler: XmlRewriteHandler, size = 1 << 20): Promise<string> {
    const parts: Buffer[] = []
    await rewriteXml(split(Buffer.from(xml), size), handler, 'test.xml', bytes => { parts.push(Buffer.from(bytes)) })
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

