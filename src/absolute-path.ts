import * as path from 'path'

/**
 * Fixes the folder of a path at this moment, so a later `process.chdir` cannot point the library at a file of somebody else.
 * On POSIX it keeps `..` and a slash at the end, because `path.resolve` changes which file they name.
 */
export function absolutePath(file: string): string {
    if (file === '') return file
    if (process.platform !== 'win32') return path.isAbsolute(file) ? file : `${process.cwd()}/${file}`
    if (file.startsWith('\\\\.\\')) return file
    const resolved = path.resolve(file)
    return /[\\/]$/.test(file) && !/[\\/]$/.test(resolved) ? resolved + path.sep : resolved
}
