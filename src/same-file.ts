import * as fs from 'fs'
import { ConvertError } from './convert-error'

function realPath(path: string): string | undefined {
    try {
        return fs.realpathSync.native(path)
    } catch {
        return undefined
    }
}

function fileStat(file: string | number): fs.BigIntStats | undefined {
    try {
        const stat = typeof file === 'number' ? fs.fstatSync(file, { bigint: true }) : fs.statSync(file, { bigint: true })
        return stat.isFile() ? stat : undefined
    } catch {
        return undefined
    }
}

/**
 * Compares a path or an open descriptor with a path. False when one of the two is missing or is not a normal file.
 * Some file systems give the inode 0, so the real paths decide then.
 */
export function isSameFile(first: string | number, second: string): boolean {
    const firstStat = fileStat(first)
    const secondStat = fileStat(second)
    if (firstStat === undefined || secondStat === undefined) return false
    if (firstStat.ino !== 0n && secondStat.ino !== 0n) return firstStat.dev === secondStat.dev && firstStat.ino === secondStat.ino
    if (typeof first === 'number') return false
    const real = realPath(first)
    return real !== undefined && real === realPath(second)
}

function readsFile(source: unknown, file: string): boolean {
    if (typeof source === 'string') return isSameFile(source, file)
    if (source === process.stdin) return isSameFile(0, file)
    if (!(source instanceof fs.ReadStream)) return false
    const { fd, path } = source as unknown as { fd: unknown, path: unknown }
    if (typeof fd === 'number' && isSameFile(fd, file)) return true
    return (typeof path === 'string' || Buffer.isBuffer(path)) && isSameFile(path.toString(), file)
}

/** The output opens before the input is read to its end, so the same file for both loses data. */
export function assertOtherFile(source: unknown, destination: unknown): void {
    if (typeof destination !== 'string' || !readsFile(source, destination)) return
    throw new ConvertError('BAD_OPTION', `The input and the output are the same file: ${destination}. Use another output file.`)
}
