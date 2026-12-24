import { Cipher, createCipheriv, randomBytes } from 'crypto'

const BLOCK_BYTES = 16

/**
 * AES-256-CTR for the temporary files of one export with a password. The key is only in memory. Bytes that go to the same place two
 * times need a new start value, because one key stream for two contents gives away their difference.
 */
export class SpoolCipher {
    private readonly key = randomBytes(32)
    private cleared = false

    newStart(): Buffer {
        return randomBytes(BLOCK_BYTES)
    }

    /** Encrypts and decrypts, because CTR does the same for both. The result starts at `offset` of the content that has the start value `start`. */
    cipherAt(start: Buffer, offset: number): Cipher {
        if (this.cleared) throw new Error('The writer is closed')
        const counter = Buffer.from(start)
        let carry = Math.floor(offset / BLOCK_BYTES)
        for (let index = BLOCK_BYTES - 1; index >= 0 && carry > 0; index--) {
            const sum = counter[index] + carry % 256
            counter[index] = sum & 255
            carry = Math.floor(carry / 256) + (sum >>> 8)
        }
        const cipher = createCipheriv('aes-256-ctr', this.key, counter)
        const skipped = offset % BLOCK_BYTES
        if (skipped > 0) cipher.update(Buffer.alloc(skipped))
        return cipher
    }

    clear(): void {
        this.cleared = true
        this.key.fill(0)
    }
}
