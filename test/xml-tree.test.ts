import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { parseXmlTree } from './support/xml-tree'

test('the test XML reader gives names, attributes and text', () => {
    const root = parseXmlTree('<?xml version="1.0"?>\n<a x="1 &amp; 2"><b>one<c/> &lt;two</b><!-- no --><b><![CDATA[<3>]]></b></a>\n')
    assert.equal(root.attribute('x'), '1 & 2')
    assert.deepEqual(root.childrenNamed('b').map(child => child.text), ['one <two', '<3>'])
    assert.equal(root.descendants('c').length, 1)
    assert.equal(root.child('missing'), undefined)
})

test('the test XML reader refuses an element that must occur one time and occurs two times', () => {
    assert.throws(() => parseXmlTree('<a><b/><b/></a>').child('b'), /<a> has 2 <b> elements/)
})

test('the test XML reader refuses XML that is not well formed', () => {
    const bad = ['<a x="1" x="2"/>', 'text<a/>', '<a/>text', '<a></b>', '<a>', '<a/><b/>', '<a x=1/>', '<a>&bad;</a>', '<a/><![CDATA[x]]>', '']
    for (const xml of bad) assert.throws(() => parseXmlTree(xml), Error, xml)
})
