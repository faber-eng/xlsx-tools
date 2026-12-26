import { hash as hashOnce, randomBytes } from 'crypto'
import { ROUNDS_PER_SLICE, StopSignal } from './office-password'
import { checkPassword } from './password-rules'

export type ProtectionAction =
    | 'formatCells' | 'formatColumns' | 'formatRows' | 'insertColumns' | 'insertRows' | 'insertHyperlinks' | 'deleteColumns' | 'deleteRows'
    | 'sort' | 'autoFilter' | 'pivotTables' | 'editObjects' | 'editScenarios' | 'selectLockedCells' | 'selectUnlockedCells'

/**
 * Sheet protection is not security. It stops an accident. Each person can remove it, and each program can read the cells.
 * To protect the content, use `password`.
 */
export interface SheetProtection {
    /** The password to remove the protection in Excel, 1 to 255 UTF-16 units. It does not stop a person who opens the file. */
    password?: string
    /** What a person can do on the protected sheet. `selectLockedCells` and `selectUnlockedCells` are `true` by default. All other actions are `false`. */
    allow?: { readonly [action in ProtectionAction]?: boolean }
}

const SPIN_COUNT = 100000
const SALT_BYTES = 16
const HASH_BYTES = 64

/** Mutable for tests, which need the same bytes in two files. */
export const PROTECTION_RANDOM = { salt: (): Buffer => randomBytes(SALT_BYTES) }

/** In the order of the attributes in the schema. `inSchema` is the value of a missing attribute there, where 1 means "not allowed". */
const ACTIONS: readonly { action: ProtectionAction, attribute: string, inSchema: 0 | 1, allowed: boolean }[] = [
    { action: 'editObjects', attribute: 'objects', inSchema: 0, allowed: false },
    { action: 'editScenarios', attribute: 'scenarios', inSchema: 0, allowed: false },
    { action: 'formatCells', attribute: 'formatCells', inSchema: 1, allowed: false },
    { action: 'formatColumns', attribute: 'formatColumns', inSchema: 1, allowed: false },
    { action: 'formatRows', attribute: 'formatRows', inSchema: 1, allowed: false },
    { action: 'insertColumns', attribute: 'insertColumns', inSchema: 1, allowed: false },
    { action: 'insertRows', attribute: 'insertRows', inSchema: 1, allowed: false },
    { action: 'insertHyperlinks', attribute: 'insertHyperlinks', inSchema: 1, allowed: false },
    { action: 'deleteColumns', attribute: 'deleteColumns', inSchema: 1, allowed: false },
    { action: 'deleteRows', attribute: 'deleteRows', inSchema: 1, allowed: false },
    { action: 'selectLockedCells', attribute: 'selectLockedCells', inSchema: 0, allowed: true },
    { action: 'sort', attribute: 'sort', inSchema: 1, allowed: false },
    { action: 'autoFilter', attribute: 'autoFilter', inSchema: 1, allowed: false },
    { action: 'pivotTables', attribute: 'pivotTables', inSchema: 1, allowed: false },
    { action: 'selectUnlockedCells', attribute: 'selectUnlockedCells', inSchema: 0, allowed: true }
]

/** The number of a round comes after the hash here. In the key of a file password it comes before. */
async function sheetPasswordHash(password: string, salt: Buffer, stop: StopSignal): Promise<Buffer> {
    const units = Buffer.from(password, 'utf16le')
    const start = Buffer.concat([salt, units])
    units.fill(0)
    const block = Buffer.alloc(HASH_BYTES + 4)
    block.write(hashOnce('sha512', start, 'binary'), 0, 'latin1')
    start.fill(0)
    try {
        for (let round = 0; round < SPIN_COUNT;) {
            if (round > 0) {
                await new Promise(resolve => setImmediate(resolve))
                if (stop.closed) throw new Error('The writer is closed')
            }
            for (const end = Math.min(SPIN_COUNT, round + ROUNDS_PER_SLICE); round < end; round++) {
                block.writeUInt32LE(round, HASH_BYTES)
                block.write(hashOnce('sha512', block, 'binary'), 0, 'latin1')
            }
        }
        return Buffer.from(block.subarray(0, HASH_BYTES))
    } finally {
        block.fill(0)
    }
}

async function passwordAttributes(password: string, stop: StopSignal): Promise<string | Error> {
    try {
        const salt = PROTECTION_RANDOM.salt()
        const hash = await sheetPasswordHash(password, salt, stop)
        const attributes = `algorithmName="SHA-512" hashValue="${hash.toString('base64')}" saltValue="${salt.toString('base64')}" spinCount="${SPIN_COUNT}" `
        hash.fill(0)
        return attributes
    } catch (error) {
        return error as Error
    }
}

/** Keeps the hash of the last password, so that many sheets with one password cost one derivation. */
export class ProtectionHashes {
    #password: string | undefined
    #attributes: Promise<string | Error> | undefined

    /** The promise never rejects, because nothing waits for it after an abort. */
    of(password: string, stop: StopSignal): Promise<string | Error> {
        if (this.#attributes === undefined || password !== this.#password) {
            this.#password = password
            this.#attributes = passwordAttributes(password, stop)
        }
        return this.#attributes
    }
}

/** A checked `protection` option. The password is in a private field, so that `util.inspect` of a writer does not show it. */
export class SheetProtectionPlan {
    readonly #password: string | undefined

    constructor(password: string | undefined, private readonly actions: string) {
        this.#password = password
    }

    passwordAttributes(hashes: ProtectionHashes, stop: StopSignal): Promise<string | Error> | undefined {
        return this.#password === undefined ? undefined : hashes.of(this.#password, stop)
    }

    elementXml(passwordAttributes: string): string {
        return `<sheetProtection ${passwordAttributes}sheet="1"${this.actions}/>`
    }
}

function isSettings(value: unknown): value is Record<string, unknown> {
    return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function actionAttributes(allow: unknown): string {
    if (allow !== undefined && !isSettings(allow)) throw new Error('protection.allow must be an object')
    const settings = allow ?? {}
    for (const name of Object.keys(settings)) {
        if (!ACTIONS.some(known => known.action === name)) throw new Error(`protection.allow has no action "${name}"`)
        if (settings[name] !== undefined && typeof settings[name] !== 'boolean') throw new Error(`protection.allow.${name} must be true or false`)
    }
    let attributes = ''
    for (let index = 0; index < ACTIONS.length; index++) {
        const { action, attribute, inSchema, allowed } = ACTIONS[index]
        const value = (settings[action] ?? allowed) === true ? 0 : 1
        if (value !== inSchema) attributes += ` ${attribute}="${value}"`
    }
    return attributes
}

/** `undefined` means a sheet without protection. */
export function protectionPlan(value: unknown): SheetProtectionPlan | undefined {
    if (value === undefined || value === false) return undefined
    if (value instanceof SheetProtectionPlan) return value
    if (value === true) return new SheetProtectionPlan(undefined, actionAttributes(undefined))
    if (!isSettings(value)) throw new Error('protection must be true, false or an object')
    for (const key of Object.keys(value)) {
        if (key !== 'password' && key !== 'allow') throw new Error(`protection has no setting "${key}". It has "password" and "allow".`)
    }
    const { password, allow } = value
    if (password !== undefined) checkPassword(password, 'protection.password')
    return new SheetProtectionPlan(password as string | undefined, actionAttributes(allow))
}
