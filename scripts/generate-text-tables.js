const crypto = require('crypto')
const fs = require('fs')
const path = require('path')
const zlib = require('zlib')

// The index files are from the WHATWG Encoding Standard, https://encoding.spec.whatwg.org/.
// Copyright (c) WHATWG (Apple, Google, Mozilla, Microsoft). CC BY 4.0. BSD 3-Clause License for the part in source code.
// The notice is in THIRD_PARTY_NOTICES.md.
const BASE_URL = 'https://encoding.spec.whatwg.org/'
const ROOT = path.join(__dirname, '..')
const TS_DIR = path.join(ROOT, 'src', 'encoding-tables')
const BIN_DIR = path.join(ROOT, 'encoding-tables')

const SOURCES = [
    { name: 'jis0208', kind: 'index', sha256: '341dcde7e8b984e9c7bbf5ed75c8da7c6087d47083a1a2b3ed558bfd5bef9468' },
    { name: 'jis0212', kind: 'index', sha256: '6ac698a473822b282ff4f4d4f17873b970612ef9bd232e03941854c09b67c7ee' },
    { name: 'gb18030', kind: 'index', sha256: '746b3c55f1a8ec4b90b451f384437a17fd37cd51cd668456a28071a758d10784' },
    { name: 'gb18030-ranges', kind: 'ranges', sha256: '874c6b6f6f74cf7d427ad228d5b41ddd9354fffd92a2259bf429f86e6baa7a1e' },
    { name: 'big5', kind: 'index', sha256: '08e24270c8e95d998c994c03f907e972480dc01f58743e078654cc466203c8ff' },
    { name: 'euc-kr', kind: 'index', sha256: '89af20dd867c84cefb710b1790229786cfef2bf11916361a210d81b90381e267' },
    { name: 'windows-1250', kind: 'single', sha256: '857f28be0681aae376f1671ab388d8e141cff9648a68803b53887bfdf950f464' },
    { name: 'windows-1251', kind: 'single', sha256: 'bf29b6293d8b5f8011804c575b78a3b589a3fd6a4ace29ff788e3445157a13c0' },
    { name: 'windows-1252', kind: 'single', sha256: '2c5fa192d566f92b8b9e6e116255b1f94016b4ece5b9dacb3b98be70b8c60795' },
    { name: 'ibm866', kind: 'single', sha256: '1796f4955dbc5c94e3951a940e9250c819580ce5dd1c9ac396ef73a26e938264' },
    { name: 'iso-8859-2', kind: 'single', sha256: '86a09a772c5ff8631dc47b8838f0b7751dc31d53fd2eb4262f0fc858e638468b' },
    { name: 'iso-8859-3', kind: 'single', sha256: 'd49c03f3e8cab4fbf861b4471ce121beb937dbd56dfd3106b997326c4b97da0d' },
    { name: 'iso-8859-4', kind: 'single', sha256: 'd93b8b6606e1a12ccf28418a629911b497cb7a354c8a740207992059c50917b3' },
    { name: 'iso-8859-5', kind: 'single', sha256: 'b42bf0bb8d49701efbd8c0fb2bc7330985ce84c576ac51efe86aeff6b47aea5d' },
    { name: 'iso-8859-6', kind: 'single', sha256: '84b979a90c6a4fb2a2dffe37994647cd4836f918550b46d329b0d798f4b84d52' },
    { name: 'iso-8859-7', kind: 'single', sha256: 'fc1d4295d73dfd0dd6e1b2c2ee3de7a52c6e94ddb09358161d02a2adb08a5151' },
    { name: 'iso-8859-8', kind: 'single', sha256: '25a8f4366e7935f2c5d59f34e59c400683a1df86546776e7d4e527ae7235cc9e' },
    { name: 'iso-8859-10', kind: 'single', sha256: '6c1863fca2ad99eed23cc77cce075fcd3cac6bd7b50a584d3067456c2180f16e' },
    { name: 'iso-8859-13', kind: 'single', sha256: '5c5fe48042ef633a88d1aeed72dd3a2e1fb5202b70c5b7696b53e76ac5e56752' },
    { name: 'iso-8859-14', kind: 'single', sha256: '310ec047fbd33d8c02de309f0bc8562e453e7d873cc2093005a5d954fc8f0032' },
    { name: 'iso-8859-15', kind: 'single', sha256: '1171d20bd7c98b5755e8802480d2799527a99847531284cd8d860ffda7cde449' },
    { name: 'iso-8859-16', kind: 'single', sha256: 'e7bee177fdf60c5167b7c44351cd25f51caf9780889493c7855c0eb222a31660' },
    { name: 'koi8-r', kind: 'single', sha256: '482889b92f244a03fd33ceee13a248a5fd479a3d1633019cc3b21910b8824f52' },
    { name: 'koi8-u', kind: 'single', sha256: '3b8bfcaa2b7fb125e9790cc4964c4c9e51eee2c9c6e2a80ba7dfd8901546a2c6' },
    { name: 'macintosh', kind: 'single', sha256: '5e2b0aa162f3032cf6c96a119f59f698da80c16d58014080a6bd246d7ade3c38' },
    { name: 'windows-874', kind: 'single', sha256: '81b42398e8bef2acc004f38ed6ae2c4d162dfdc367e5ddfcb1cb752ac8814a1e' },
    { name: 'windows-1253', kind: 'single', sha256: '38390cd918ac2c78c47be62bd486598e7d129e0adceb140c8a7f0165ddbbf3f5' },
    { name: 'windows-1254', kind: 'single', sha256: '88b7acb81b616bec879521d371eee5766b9306eb050b814e4dce9468e0725822' },
    { name: 'windows-1255', kind: 'single', sha256: '4a3ca10dd8ef4ce06b929f6bf66d7ea8932ab3c06e07162b0f8a9536a692e6ac' },
    { name: 'windows-1256', kind: 'single', sha256: 'a3e9e6fcf4c3eda90275c791d5d7dad08700374ebe67b17cabdfff1e48f984c1' },
    { name: 'windows-1257', kind: 'single', sha256: '7e56420f3460befff856365b37733f9eabc1342e82be5999ce34c5eb518fddda' },
    { name: 'windows-1258', kind: 'single', sha256: '2236cdac45f5970629881d09908d13af96965f1c67617160734cbefb54aa3176' },
    { name: 'x-mac-cyrillic', kind: 'single', sha256: 'a01be0035d0cfbb8da0af780eeb6e7c6169ab26d748d03d15ccd4cd969c5b786' }
]

function constantName(name) {
    return name.toUpperCase().replace(/-/g, '_') + '_DEFLATED_BASE64'
}

function parsePairs(text) {
    const pairs = []
    const lines = text.split('\n')
    for (let index = 0; index < lines.length; index++) {
        const match = /^\s*(\d+)\s+0x([0-9A-Fa-f]+)/.exec(lines[index])
        if (match !== null) pairs.push([parseInt(match[1], 10), parseInt(match[2], 16)])
    }
    return pairs
}

function pushVarint(bytes, value) {
    while (value >= 0x80) {
        bytes.push((value & 0x7f) | 0x80)
        value = Math.floor(value / 128)
    }
    bytes.push(value)
}

function zigzag(delta) {
    return delta >= 0 ? delta * 2 : -delta * 2 - 1
}

function unzigzag(value) {
    return value % 2 === 0 ? value / 2 : -(value + 1) / 2
}

function encodeIndex(pairs, minimumSize) {
    let size = minimumSize
    for (let index = 0; index < pairs.length; index++) {
        if (pairs[index][0] + 1 > size) size = pairs[index][0] + 1
    }
    const codePoints = new Array(size).fill(0)
    for (let index = 0; index < pairs.length; index++) {
        const codePoint = pairs[index][1]
        if (codePoint === 0 || codePoint > 0x10ffff || (codePoint >= 0xd800 && codePoint <= 0xdfff)) throw new Error(`Bad code point ${codePoint}`)
        codePoints[pairs[index][0]] = codePoint
    }
    const bytes = []
    pushVarint(bytes, size)
    let previous = 0
    for (let pointer = 0; pointer < size; pointer++) {
        const codePoint = codePoints[pointer]
        if (codePoint === 0) {
            bytes.push(0)
            continue
        }
        pushVarint(bytes, zigzag(codePoint - previous) + 1)
        previous = codePoint
    }
    return Uint8Array.from(bytes)
}

function encodeRanges(pairs) {
    const bytes = []
    pushVarint(bytes, pairs.length)
    let previousPointer = 0
    let previousCodePoint = 0
    for (let index = 0; index < pairs.length; index++) {
        if (pairs[index][0] < previousPointer) throw new Error('The ranges are not sorted')
        pushVarint(bytes, pairs[index][0] - previousPointer)
        pushVarint(bytes, zigzag(pairs[index][1] - previousCodePoint))
        previousPointer = pairs[index][0]
        previousCodePoint = pairs[index][1]
    }
    return Uint8Array.from(bytes)
}

function readVarint(bytes, cursor) {
    let value = 0
    let scale = 1
    for (;;) {
        const byte = bytes[cursor.at++]
        value += (byte & 0x7f) * scale
        if (byte < 0x80) return value
        scale *= 128
    }
}

function decodeIndex(bytes) {
    const cursor = { at: 0 }
    const size = readVarint(bytes, cursor)
    const codePoints = new Array(size)
    let previous = 0
    for (let pointer = 0; pointer < size; pointer++) {
        const token = readVarint(bytes, cursor)
        if (token === 0) {
            codePoints[pointer] = 0
            continue
        }
        previous += unzigzag(token - 1)
        codePoints[pointer] = previous
    }
    return codePoints
}

function decodeRanges(bytes) {
    const cursor = { at: 0 }
    const count = readVarint(bytes, cursor)
    const pairs = []
    let pointer = 0
    let codePoint = 0
    for (let index = 0; index < count; index++) {
        pointer += readVarint(bytes, cursor)
        codePoint += unzigzag(readVarint(bytes, cursor))
        pairs.push([pointer, codePoint])
    }
    return pairs
}

async function fetchChecked(source) {
    const url = `${BASE_URL}index-${source.name}.txt`
    let lastError
    for (let attempt = 0; attempt < 4; attempt++) {
        try {
            const response = await fetch(url)
            if (!response.ok) throw new Error(`Cannot fetch ${url}: ${response.status}`)
            const bytes = Buffer.from(await response.arrayBuffer())
            const hash = crypto.createHash('sha256').update(bytes).digest('hex')
            if (hash !== source.sha256) throw new Error(`The SHA-256 of ${url} is ${hash}. Expected ${source.sha256}.`)
            return bytes.toString('utf8')
        } catch (error) {
            lastError = error
            if (/SHA-256/.test(error.message)) throw error
        }
    }
    throw lastError
}

function checkRoundTrip(source, pairs, delta, deflated) {
    const inflated = zlib.inflateRawSync(deflated)
    if (source.kind === 'ranges') {
        if (JSON.stringify(decodeRanges(inflated)) !== JSON.stringify(pairs)) throw new Error(`Round trip failed for ${source.name}`)
        return
    }
    const actual = decodeIndex(inflated)
    for (let pair = 0; pair < pairs.length; pair++) {
        if (actual[pairs[pair][0]] !== pairs[pair][1]) throw new Error(`Round trip failed for ${source.name} at pointer ${pairs[pair][0]}`)
    }
    const expected = decodeIndex(delta)
    for (let pointer = 0; pointer < expected.length; pointer++) {
        if (expected[pointer] !== actual[pointer]) throw new Error(`Round trip failed for ${source.name} at ${pointer}`)
    }
    if (source.kind === 'single' && actual.length !== 128) throw new Error(`${source.name} must have 128 entries`)
}

async function main() {
    fs.mkdirSync(TS_DIR, { recursive: true })
    fs.mkdirSync(BIN_DIR, { recursive: true })
    const texts = await Promise.all(SOURCES.map(fetchChecked))
    let totalBytes = 0
    for (let index = 0; index < SOURCES.length; index++) {
        const source = SOURCES[index]
        const pairs = parsePairs(texts[index])
        const delta = source.kind === 'ranges' ? encodeRanges(pairs) : encodeIndex(pairs, source.kind === 'single' ? 128 : 0)
        const deflated = zlib.deflateRawSync(delta, { level: 9 })
        checkRoundTrip(source, pairs, delta, deflated)
        fs.writeFileSync(path.join(BIN_DIR, `${source.name}.bin`), deflated)
        const base64 = deflated.toString('base64')
        const header = '// Generated by scripts/generate-text-tables.js. Do not edit.\n'
            + `// Source: ${BASE_URL}index-${source.name}.txt\n`
            + `// SHA-256: ${source.sha256}\n`
            + '// The WHATWG Encoding Standard. See THIRD_PARTY_NOTICES.md.\n'
        fs.writeFileSync(path.join(TS_DIR, `${source.name}.ts`), `${header}export const ${constantName(source.name)}: string = '${base64}'\n`)
        totalBytes += deflated.length
        console.log(`${source.name}: ${pairs.length} entries, ${delta.length} bytes delta, ${deflated.length} bytes deflated, ${base64.length} base64`)
    }
    console.log(`total ${totalBytes} bytes deflated`)
}

main().catch(error => {
    console.error(error.message)
    process.exit(1)
})
