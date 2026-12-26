import { Cipher } from 'crypto'
import * as fs from 'fs'
import * as path from 'path'
import { utf8Bytes } from './zip-writer'
import { SpoolCipher } from './spool-cipher'

const BUFFER_LENGTH = 64 * 1024

/** The text of one part of a sheet. It goes to a temporary file through a buffer of 64 KiB. A small part never touches the disk. */
export class SpooledText {
    private pending = ''
    private descriptor: number | undefined
    private file: string | undefined
    private readonly start: Buffer | undefined
    private encryption: Cipher | undefined

    /** With `cipher`, the temporary file holds encrypted bytes. */
    constructor(private readonly directory: () => string, private readonly name: string, private readonly cipher?: SpoolCipher) {
        this.start = cipher?.newStart()
    }

    add(text: string): void {
        this.pending += text
        if (this.pending.length >= BUFFER_LENGTH) this.flush()
    }

    *pieces(header: string, footer: string): Generator<Uint8Array> {
        if (this.descriptor === undefined) {
            yield utf8Bytes(header + this.pending + footer)
            return
        }
        this.flush()
        yield utf8Bytes(header)
        const block = Buffer.allocUnsafe(BUFFER_LENGTH)
        const decryption = this.cipher?.cipherAt(this.start as Buffer, 0)
        let position = 0
        for (;;) {
            const read = fs.readSync(this.descriptor, block, 0, BUFFER_LENGTH, position)
            if (read === 0) break
            const piece = block.subarray(0, read)
            yield decryption === undefined ? piece : decryption.update(piece)
            position += read
        }
        yield utf8Bytes(footer)
    }

    close(): void {
        if (this.descriptor !== undefined) {
            try {
                fs.closeSync(this.descriptor)
            } catch {}
            this.descriptor = undefined
        }
        if (this.file !== undefined) {
            fs.rmSync(this.file, { force: true })
            this.file = undefined
        }
        this.pending = ''
    }

    private flush(): void {
        if (this.pending === '') return
        if (this.descriptor === undefined) {
            this.file = path.join(this.directory(), this.name)
            this.descriptor = fs.openSync(this.file, 'wx+', 0o600)
            this.encryption = this.cipher?.cipherAt(this.start as Buffer, 0)
        }
        const text = Buffer.from(this.pending, 'utf8')
        const bytes = this.encryption === undefined ? text : this.encryption.update(text)
        let offset = 0
        while (offset < bytes.length) offset += fs.writeSync(this.descriptor, bytes, offset, bytes.length - offset, null)
        this.pending = ''
    }
}
