import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { HTML_NAMED_REFERENCES } from '../src/html-entities'

test('the named reference table has 143 names', () => {
    assert.equal(HTML_NAMED_REFERENCES.size, 143)
})

test('ten sample names', () => {
    const samples: [string, string][] = [
        ['amp', '&'], ['lt', '<'], ['nbsp', ' '], ['iexcl', '¡'], ['yuml', 'ÿ'],
        ['eacute', 'é'], ['euro', '€'], ['hellip', '…'], ['trade', '™'], ['minus', '−']
    ]
    for (const [name, text] of samples) assert.equal(HTML_NAMED_REFERENCES.get(name), text, name)
    assert.equal(HTML_NAMED_REFERENCES.get('alpha'), undefined)
})
