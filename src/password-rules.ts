import { XlsxReadError } from './xlsx-read-error'

/** Excel encrypts an .xls workbook that has only a protected structure with this password, and the .xlsx that a person saves from it. */
export const FIXED_PASSWORD = 'VelvetSweatshop'
export const MAX_FIXED_PASSWORD_SPIN = 100000
export const MAX_PASSWORD_UNITS = 255
export const STANDARD_SPIN_COUNT = 50000
/** The rounds of a password hash between two turns of the event loop. */
export const ROUNDS_PER_SLICE = 4096

export interface StopSignal {
    readonly closed: boolean
}

export function checkPassword(password: unknown, option = 'password'): asserts password is string {
    if (typeof password !== 'string' || password.length === 0 || password.length > MAX_PASSWORD_UNITS) {
        throw new TypeError(`${option} must be a string of 1 to ${MAX_PASSWORD_UNITS} UTF-16 units`)
    }
    if (/\p{Surrogate}/u.test(password)) throw new TypeError(`${option} must not have a lone surrogate`)
}

/** `undefined` means a file without a password. */
export function checkOutputPassword(password: unknown, option = 'password'): asserts password is string | undefined {
    if (password === undefined) return
    checkPassword(password, option)
    if (password === FIXED_PASSWORD) {
        throw new TypeError(`${option} must not be the fixed password of Excel. Excel opens such a file without a question, so it protects nothing.`)
    }
}

export function passwordsToTry(spinCount: number, password: string | undefined): string[] {
    const passwords = password === undefined ? [] : [password]
    if (spinCount <= MAX_FIXED_PASSWORD_SPIN && password !== FIXED_PASSWORD) passwords.push(FIXED_PASSWORD)
    return passwords
}

export function passwordNeededError(option = 'password'): XlsxReadError {
    return new XlsxReadError('ENCRYPTED', `The file has a password. Give it with the option "${option}".`)
}

export function wrongPasswordError(): XlsxReadError {
    return new XlsxReadError('WRONG_PASSWORD', 'The password is wrong.')
}

export function damagedEncryption(): XlsxReadError {
    return new XlsxReadError('BAD_ZIP', 'The encrypted file is damaged, or a program changed it after the encryption.')
}
