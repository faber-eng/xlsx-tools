const fs = require('fs')
const path = require('path')

const ENCODINGS = ['shift_jis', 'euc-jp', 'gbk', 'gb18030', 'big5', 'euc-kr', 'windows-1250', 'windows-1251', 'windows-1252']
const RANDOM_PER_ENCODING = 230

const NAMED = [
    ['shift_jis', 'f040', [0xe000], 'user-defined area, pointer 8836'],
    ['shift_jis', 'f9fc', [0xe000 + 10715 - 8836], 'user-defined area, pointer 10715'],
    ['shift_jis', '80', [0x80], 'byte 0x80 is U+0080'],
    ['shift_jis', 'a1', [0xff61], 'half-width katakana'],
    ['shift_jis', 'a0', [0xfffd], 'byte 0xA0 is invalid'],
    ['shift_jis', 'fd', [0xfffd], 'byte 0xFD is invalid'],
    ['shift_jis', '81', [0xfffd], 'lone lead byte at the end'],
    ['shift_jis', '8120', [0xfffd, 0x20], 'invalid pair with an ASCII trail byte'],
    ['shift_jis', '817f', [0xfffd, 0x7f], 'invalid pair with the trail byte 0x7F'],
    ['shift_jis', '8140', [0x3000], 'pointer 0'],
    ['euc-jp', '8ea1', [0xff61], 'half-width katakana'],
    ['euc-jp', '8e80', [0xfffd], 'one replacement character'],
    ['euc-jp', '8fa0a0', [0xfffd, 0xfffd], 'two replacement characters'],
    ['euc-jp', '8f', [0xfffd], 'lone lead byte at the end'],
    ['euc-jp', 'a141', [0xfffd, 0x41], 'invalid pair with an ASCII trail byte'],
    ['euc-jp', 'a1a1', [0x3000], 'jis0208 pointer 0'],
    ['euc-jp', '80', [0xfffd], 'byte 0x80 is invalid'],
    ['gb18030', '81308130', [0x80], 'four bytes, first range'],
    ['gb18030', '8135f437', [0xe7c7], 'pointer 7457'],
    ['gb18030', 'a6d9', [0xfe10], 'GB18030-2022 change'],
    ['gb18030', '80', [0x20ac], 'byte 0x80 is the euro sign'],
    ['gbk', '80', [0x20ac], 'GBK uses the gb18030 decoder'],
    ['gbk', '81308130', [0x80], 'GBK reads four bytes'],
    ['gb18030', '8130', [0xfffd], 'two pending bytes at the end give one replacement character'],
    ['gb18030', '813081', [0xfffd], 'three pending bytes at the end give one replacement character'],
    ['gb18030', '81', [0xfffd], 'lone lead byte at the end'],
    ['gb18030', '813041', [0xfffd, 0x30, 0x41], 'the bytes after an invalid third byte are read again'],
    ['gb18030', '81304141', [0xfffd, 0x30, 0x41, 0x41], 'the bytes after an invalid third byte are read again'],
    ['gb18030', '8130814a', [0xfffd, 0x30, 20003], 'invalid fourth byte, then a valid two-byte pair'],
    ['gb18030', '8431a439', [0xffff], 'last pointer before the astral planes'],
    ['gb18030', '8431a530', [0xfffd], 'pointer 39420 has no code point'],
    ['gb18030', 'e3329a35', [0x10ffff], 'last pointer 1237575'],
    ['gb18030', 'e3329a36', [0xfffd], 'pointer past 1237575'],
    ['gb18030', 'ff', [0xfffd], 'byte 0xFF is invalid'],
    ['big5', '8740', [0x43f0], 'HKSCS'],
    ['big5', 'a3c0', [0x2400], 'pointer in the ETEN extension'],
    ['big5', '8862', [0xca, 0x304], 'pointer 1133 gives two code points'],
    ['big5', '8864', [0xca, 0x30c], 'pointer 1135 gives two code points'],
    ['big5', '88a3', [0xea, 0x304], 'pointer 1164 gives two code points'],
    ['big5', '88a5', [0xea, 0x30c], 'pointer 1166 gives two code points'],
    ['big5', '8141', [0xfffd, 0x41], 'invalid pair with an ASCII trail byte keeps the ASCII byte'],
    ['big5', '81', [0xfffd], 'lone lead byte at the end'],
    ['big5', 'ff', [0xfffd], 'byte 0xFF is invalid'],
    ['big5', '80', [0xfffd], 'byte 0x80 is invalid'],
    ['euc-kr', '8141', [0xac02], 'UHC extension'],
    ['euc-kr', '8120', [0xfffd, 0x20], 'invalid pair with an ASCII trail byte'],
    ['euc-kr', '81', [0xfffd], 'lone lead byte at the end'],
    ['euc-kr', '80', [0xfffd], 'byte 0x80 is invalid'],
    ['windows-1250', '81', [0x81], 'unmapped bytes keep the control code point'],
    ['windows-1250', '80', [0x20ac], 'euro sign'],
    ['windows-1251', '98', [0x98], 'unmapped bytes keep the control code point'],
    ['windows-1251', 'c0', [0x410], 'Cyrillic A'],
    ['windows-1252', '80', [0x20ac], 'euro sign'],
    ['windows-1252', '81', [0x81], 'unmapped bytes keep the control code point']
]

function random(seed) {
    let state = seed >>> 0
    return () => {
        state = (state + 0x6d2b79f5) >>> 0
        let t = state
        t = Math.imul(t ^ (t >>> 15), t | 1)
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }
}

function toHex(bytes) {
    let hex = ''
    for (let index = 0; index < bytes.length; index++) hex += bytes[index].toString(16).padStart(2, '0')
    return hex
}

function codePointsOf(text) {
    const codePoints = []
    for (const character of text) codePoints.push(character.codePointAt(0))
    return codePoints
}

function randomBytes(next, encoding) {
    const length = 1 + Math.floor(next() * 8)
    const bytes = new Uint8Array(length)
    const pairHeavy = next() < 0.6
    for (let index = 0; index < length; index++) {
        const roll = next()
        if (roll < 0.25) bytes[index] = 0x20 + Math.floor(next() * 0x5f)
        else if (pairHeavy && encoding === 'gb18030' && roll < 0.45) bytes[index] = 0x30 + Math.floor(next() * 10)
        else bytes[index] = 0x80 + Math.floor(next() * 0x80)
    }
    return bytes
}

function main() {
    const vectors = []
    for (let index = 0; index < NAMED.length; index++) {
        const [encoding, hex, expected, note] = NAMED[index]
        const bytes = Uint8Array.from(Buffer.from(hex, 'hex'))
        const codePoints = codePointsOf(new TextDecoder(encoding).decode(bytes))
        if (JSON.stringify(codePoints) !== JSON.stringify(expected)) {
            throw new Error(`${encoding} ${hex}: ${note}: expected ${JSON.stringify(expected)}, got ${JSON.stringify(codePoints)}`)
        }
        vectors.push({ encoding, hex, codePoints, note })
    }
    const next = random(20260617)
    for (let index = 0; index < ENCODINGS.length; index++) {
        const encoding = ENCODINGS[index]
        const decoder = new TextDecoder(encoding)
        for (let count = 0; count < RANDOM_PER_ENCODING; count++) {
            const bytes = randomBytes(next, encoding)
            vectors.push({ encoding, hex: toHex(bytes), codePoints: codePointsOf(decoder.decode(bytes)) })
        }
    }
    const lines = vectors.map(vector => '    ' + JSON.stringify(vector))
    fs.writeFileSync(path.join(__dirname, 'vectors.json'), `[\n${lines.join(',\n')}\n]\n`)
    console.log(`${vectors.length} vectors`)
}

main()
