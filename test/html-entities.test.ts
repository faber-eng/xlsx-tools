import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { htmlNamedReferences } from '../src/html-entities'
import { resolveReferences } from '../src/html-tokenizer'

test('the table has the 2,231 names of the WHATWG list, 106 of them without a semicolon', () => {
    const table = htmlNamedReferences()
    let legacy = 0
    for (const name of table.keys()) if (!name.endsWith(';')) legacy++
    assert.equal(table.size, 2231)
    assert.equal(legacy, 106)
})

test('every HTML 4 name is in the table', () => {
    const html4 = ('nbsp iexcl cent pound curren yen brvbar sect uml copy ordf laquo not shy reg macr deg plusmn sup2 sup3 acute micro para middot cedil sup1 ordm raquo '
        + 'frac14 frac12 frac34 iquest Agrave Aacute Acirc Atilde Auml Aring AElig Ccedil Egrave Eacute Ecirc Euml Igrave Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml '
        + 'times Oslash Ugrave Uacute Ucirc Uuml Yacute THORN szlig agrave aacute acirc atilde auml aring aelig ccedil egrave eacute ecirc euml igrave iacute icirc iuml eth ntilde '
        + 'ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc uuml yacute thorn yuml quot amp lt gt OElig oelig Scaron scaron Yuml circ tilde ensp emsp thinsp zwnj zwj '
        + 'lrm rlm ndash mdash lsquo rsquo sbquo ldquo rdquo bdquo dagger Dagger permil lsaquo rsaquo euro fnof Alpha Beta Gamma Delta Epsilon Zeta Eta Theta Iota Kappa Lambda Mu Nu Xi '
        + 'Omicron Pi Rho Sigma Tau Upsilon Phi Chi Psi Omega alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigmaf sigma tau upsilon phi chi '
        + 'psi omega thetasym upsih piv bull hellip prime Prime oline frasl weierp image real trade alefsym larr uarr rarr darr harr crarr lArr uArr rArr dArr hArr forall part exist '
        + 'empty nabla isin notin ni prod sum minus lowast radic prop infin ang and or cap cup int there4 sim cong asymp ne equiv le ge sub sup nsub sube supe oplus otimes perp sdot '
        + 'lceil rceil lfloor rfloor lang rang loz spades clubs hearts diams').split(' ')
    assert.equal(html4.length, 252)
    const table = htmlNamedReferences()
    for (let index = 0; index < html4.length; index++) assert.ok(table.has(html4[index] + ';'), html4[index])
})

test('names that the old table missed now decode', () => {
    assert.equal(resolveReferences('&le; &ge; &ne; &infin; &alpha; &check; &rArr; &hearts;'), '≤ ≥ ≠ ∞ α ✓ ⇒ ♥')
    assert.equal(resolveReferences('&NotEqualTilde;'), '≂̸')
    assert.equal(resolveReferences('&NewLine;&Tab;'), '\n\t')
    assert.equal(resolveReferences('&CounterClockwiseContourIntegral;'), '∳')
})

test('names are case sensitive, and the legacy upper case names work', () => {
    assert.equal(resolveReferences('&AMP; &AMP &LT &GT &QUOT &COPY'), '& & < > " ©')
    assert.equal(resolveReferences('&Amp; &LE; &alpha;'), '&Amp; &LE; α')
})

test('a legacy name works without a semicolon, and the longest legacy name wins', () => {
    assert.equal(resolveReferences('a &amp b &copy c &eacute d'), 'a & b © c é d')
    assert.equal(resolveReferences('&notit; &ampersand &notin;'), '¬it; &ersand ∉')
    assert.equal(resolveReferences('&ltx &lte'), '<x <e')
})

test('a name without a semicolon that is not a legacy name stays as written', () => {
    assert.equal(resolveReferences('&alpha &hearts &le'), '&alpha &hearts &le')
    assert.equal(resolveReferences('AT&T R&D &x; & &;'), 'AT&T R&D &x; & &;')
})

test('in an attribute value, a legacy name without a semicolon stays when a letter, a digit or = follows', () => {
    assert.equal(resolveReferences('?a=1&copy=2&amp;x&ampx&amp', true), '?a=1&copy=2&x&ampx&')
    assert.equal(resolveReferences('&copy=2 &copy', false), '©=2 ©')
})

test('numeric references work with and without a semicolon', () => {
    assert.equal(resolveReferences('&#169 x &#x41 &#xa9;&#65;&#X41'), '© x A ©AA')
    assert.equal(resolveReferences('&#169x &#65a &#x41g'), '©x Aa Ag')
    assert.equal(resolveReferences('&#128 &#x80;'), '€ €')
})

test('a numeric reference with no digit, or with too many digits, stays as written', () => {
    assert.equal(resolveReferences('&# &#; &#x; &#xg'), '&# &#; &#x; &#xg')
    const long = '&#' + '0'.repeat(40) + '65'
    assert.equal(resolveReferences(long), long)
})

test('a numeric reference that is not a character gives U+FFFD', () => {
    assert.equal(resolveReferences('&#0 &#xD800 &#x110000 &#99999999999999'), '\uFFFD \uFFFD \uFFFD \uFFFD')
})

test('the table loads on the first name that needs it', () => {
    const script = [
        "const { resolveReferences } = require('./src/html-tokenizer')",
        "const loaded = () => Object.keys(require.cache).some(key => key.includes('html-entity-table'))",
        "const first = resolveReferences('&amp; &lt; &#65; AT&T') + String(loaded())",
        "const second = resolveReferences('&hearts;') + String(loaded())",
        'console.log(JSON.stringify([first, second]))'
    ].join(';')
    const output = execFileSync(process.execPath, ['-r', 'ts-node/register/transpile-only', '-e', script], { cwd: process.cwd(), encoding: 'utf8' })
    assert.deepEqual(JSON.parse(output.trim().split('\n').pop() as string), ['& < A AT&Tfalse', '♥true'])
})
