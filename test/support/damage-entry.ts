const CENTRAL_SIGNATURE = 0x02014b50

/** Changes the CRC-32, or the declared size, of one entry in the central directory and in its local header. */
export function damage(zip: Buffer, name: string, change: { crc?: boolean, size?: number }): Buffer {
    const result = Buffer.from(zip)
    for (let offset = 0; offset + 46 <= result.length; offset++) {
        if (result.readUInt32LE(offset) !== CENTRAL_SIGNATURE) continue
        const nameLength = result.readUInt16LE(offset + 28)
        if (result.toString('utf8', offset + 46, offset + 46 + nameLength) !== name) continue
        const local = result.readUInt32LE(offset + 42)
        if (change.crc === true) {
            const crc = (result.readUInt32LE(offset + 16) ^ 0x5a5a5a5a) >>> 0
            result.writeUInt32LE(crc, offset + 16)
            result.writeUInt32LE(crc, local + 14)
        }
        if (change.size !== undefined) {
            result.writeUInt32LE(change.size, offset + 24)
            result.writeUInt32LE(change.size, local + 22)
        }
        return result
    }
    throw new Error(`no entry ${name}`)
}
