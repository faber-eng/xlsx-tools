import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { HtmlAttributes, HtmlTokenHandler, HtmlTokenizer } from '../src/html-tokenizer'

class Recorder implements HtmlTokenHandler {
    wantsText = true
    pauseRequested = false
    pauseEvery = 0
    events: string[] = []
    private count = 0

    private step(): void {
        this.count++
        if (this.pauseEvery > 0 && this.count % this.pauseEvery === 0) this.pauseRequested = true
    }

    startTag(name: string, attributes: HtmlAttributes | undefined, offset: number): void {
        let text = `<${name}@${offset}`
        if (attributes !== undefined) {
            for (let index = 0; index < attributes.count; index++) text += ` ${attributes.names[index]}=${attributes.values[index]}`
        }
        this.events.push(text)
        this.step()
    }

    endTag(name: string, offset: number, endOffset: number): void {
        this.events.push(`</${name}@${offset}-${endOffset}`)
        this.step()
    }

    text(text: string): void {
        this.events.push(`t:${text}`)
        this.step()
    }

    styleText(text: string): void {
        this.events.push(`s:${text}`)
        this.step()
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

function tokenize(html: string, blockSize: number, pauseEvery = 0, baseOffset = 0): string[] {
    const recorder = new Recorder()
    recorder.pauseEvery = pauseEvery
    const tokenizer = new HtmlTokenizer(recorder, 'utf8', new Set(['td', 'meta']), baseOffset)
    const view = Buffer.from(html, 'utf8').toString('latin1')
    for (let position = 0; position < view.length; position += blockSize) {
        tokenizer.write(view.substring(position, position + blockSize))
        while (tokenizer.paused) {
            recorder.pauseRequested = false
            tokenizer.resume()
        }
    }
    tokenizer.end()
    return joinedText(recorder.events)
}

const sample = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>td{a:b}</style><script>x="<td>"</script></head><body><!-- <td>no</td> -->' +
    '<table><tr><td colspan=2 title="a>b" data-x=\'q\'>café &amp; &#233; &unknown; &lt;<br/></td><TD>x</TD></tr></table><textarea></td></textarea>tail &amp x &#169 y &#x41z &notit; &le; &#' + '0'.repeat(40) + '65 &am</body></html>'

test('block size does not change the events', () => {
    const expected = tokenize(sample, 1000000)
    assert.ok(expected.length > 20)
    for (const size of [1, 2, 3, 7, 64, 65536]) assert.deepEqual(tokenize(sample, size), expected, `block ${size}`)
})

test('pause and resume', () => {
    const expected = tokenize(sample, 1000000)
    for (const size of [1, 3, 65536]) {
        for (const pauseEvery of [1, 2, 3]) assert.deepEqual(tokenize(sample, size, pauseEvery), expected, `block ${size}, pause ${pauseEvery}`)
    }
})

test('offsets', () => {
    const html = '<table><tr><td a=1>x</td></tr></table>'
    const events = tokenize(html, 5, 0, 1000)
    assert.deepEqual(events, [
        '<table@1000', '<tr@1007', '<td@1011 a=1', 't:x', '</td@1020-1025', '</tr@1025-1030', '</table@1030-1038'
    ])
    assert.equal(1000 + html.length, 1038)
})

test('attributes: quotes, no value, upper case names and references', () => {
    const events = tokenize('<td A="1&amp;2" b c=d e = \'f g\' F>', 1000)
    assert.deepEqual(events, ['<td@0 a=1&2 b= c=d e=f g f='])
})

test('raw text elements end only at their own end tag', () => {
    assert.deepEqual(tokenize('<script>a</scriptx></script >b', 1), ['<script@0', '</script@19-29', 't:b'])
    assert.deepEqual(tokenize('<style>a{}</style>', 3), ['<style@0', 's:a{}', '</style@10-18'])
})

test('a style element beyond the file budget is dropped', () => {
    const big = `<style>${'a'.repeat(1048576)}</style><style>b{}</style>`
    const events = tokenize(big, 65536)
    assert.equal(events.length, 5)
    assert.equal(events[1].length, 2 + 1048576)
    assert.deepEqual([events[0], events[2], events[3], events[4]], ['<style@0', '</style@1048583-1048591', '<style@1048591', '</style@1048601-1048609'])
})

test('a lone less-than sign at the end of the input is text', () => {
    for (const size of [1, 2, 1000]) {
        assert.deepEqual(tokenize('<td>a<', size), ['<td@0', 't:a<'], `block ${size}`)
        assert.deepEqual(tokenize('a <', size), ['t:a <'], `block ${size}`)
        assert.deepEqual(tokenize('<', size), ['t:<'], `block ${size}`)
    }
    assert.deepEqual(tokenize('<td>a<b', 1000), ['<td@0', 't:a'])
})

test('references that the old table missed decode, whatever the block size', () => {
    const html = '<td>&le; &hearts; &AMP &copy x &#169 y &#x41z &notit;</td>'
    const expected = ['<td@0', 't:≤ ♥ & © x © y Az ¬it;', '</td@53-58']
    for (const size of [1, 2, 3, 5, 1000]) assert.deepEqual(tokenize(html, size), expected, `block ${size}`)
})

test('a reference in an attribute value follows the attribute rule', () => {
    assert.deepEqual(tokenize('<td title="?a=1&copy=2&amp;&#169 &le;">x</td>', 3), ['<td@0 title=?a=1&copy=2&© ≤', 't:x', '</td@40-45'])
})
