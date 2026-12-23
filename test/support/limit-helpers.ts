import * as assert from 'node:assert/strict'
import { DEFAULT_LIMITS, LimitName } from '../../src/limits'

export async function withDefault<T>(name: LimitName, value: number, run: () => Promise<T>): Promise<T> {
    const original = DEFAULT_LIMITS[name]
    DEFAULT_LIMITS[name] = value
    try {
        return await run()
    } finally {
        DEFAULT_LIMITS[name] = original
    }
}

export function assertLimitError(error: unknown, name: LimitName, isDefault: boolean): true {
    const { code, message } = error as Error & { code?: string }
    assert.equal(code, 'LIMIT', message)
    const ending = isDefault ? `This is the default of ${name}. Set a higher value, or Infinity for no limit.` : `This is the ${name} limit.`
    assert.ok(message.endsWith(ending), message)
    return true
}

/** The default path with a low default, the explicit value, a higher value and `Infinity`. */
export async function assertStops(name: LimitName, low: number, run: (options: { [key in LimitName]?: number }) => Promise<unknown>): Promise<void> {
    await withDefault(name, low, async () => {
        await assert.rejects(run({}), error => assertLimitError(error, name, true))
        await run({ [name]: 1e9 })
        await run({ [name]: Infinity })
    })
    await assert.rejects(run({ [name]: low }), error => assertLimitError(error, name, false))
    await run({})
}
