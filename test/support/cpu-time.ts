import * as assert from 'node:assert/strict'

/** The processor time of this process in milliseconds. Other programs on the computer do not change it, as they change the time of the clock. */
export async function cpuTimed<T>(run: () => T | Promise<T>): Promise<{ result: T, milliseconds: number }> {
    const started = process.cpuUsage()
    const result = await run()
    const used = process.cpuUsage(started)
    return { result, milliseconds: (used.user + used.system) / 1000 }
}

export interface Elapsed {
    milliseconds: number
    text: string
}

/** A long clock time with a short processor time means that the computer was busy with other work. */
export function startClock(): () => Elapsed {
    const started = Date.now()
    const processor = process.cpuUsage()
    return () => {
        const milliseconds = Date.now() - started
        const used = process.cpuUsage(processor)
        return { milliseconds, text: `${milliseconds} ms on the clock, ${Math.round((used.user + used.system) / 1000)} ms of processor time` }
    }
}

export function assertWithin(elapsed: Elapsed, limit: number, label = 'the work'): void {
    assert.ok(elapsed.milliseconds < limit, `${label} took ${elapsed.text}, and the limit is ${limit} ms`)
}
