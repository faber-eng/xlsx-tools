import * as v8 from 'v8'
import * as vm from 'vm'

export const isBun = typeof process.versions.bun === 'string'

export function collectGarbage(): void {
    if (isBun) {
        (globalThis as unknown as { Bun: { gc(force: boolean): void } }).Bun.gc(true)
        return
    }
    v8.setFlagsFromString('--expose-gc')
    vm.runInNewContext('gc')()
}
