import type { ByteSink } from './byte-sink'

/**
 * The one check of an export: without a password, the writer gets the output as it is. The encryption code is loaded only for a password,
 * and before a file or a folder exists.
 */
export function openOutput(open: () => ByteSink, password: string | undefined, tempDir?: string): ByteSink {
    if (password === undefined) return open()
    const { EncryptingSink } = require('./encrypted-sink') as typeof import('./encrypted-sink')
    return new EncryptingSink(open, password, tempDir)
}
