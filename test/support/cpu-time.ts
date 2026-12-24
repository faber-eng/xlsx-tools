/** The processor time of this process in milliseconds. Other programs on the computer do not change it, as they change the time of the clock. */
export async function cpuTimed<T>(run: () => T | Promise<T>): Promise<{ result: T, milliseconds: number }> {
    const started = process.cpuUsage()
    const result = await run()
    const used = process.cpuUsage(started)
    return { result, milliseconds: (used.user + used.system) / 1000 }
}
