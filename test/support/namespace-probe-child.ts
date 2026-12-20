import { openTemplate } from '../../index'
import { nestedNamespaceTemplate } from './namespace-probe'

async function main(): Promise<void> {
    const [depth, declarations] = process.argv.slice(2).map(Number)
    const source = nestedNamespaceTemplate(depth, declarations)
    global.gc?.()
    const before = process.resourceUsage().maxRSS
    const cpu = process.cpuUsage()
    let code = 'OPENED'
    let message = ''
    try {
        const template = await openTemplate(source)
        await template.close()
    } catch (error) {
        code = (error as { code: string }).code
        message = (error as Error).message
    }
    const used = process.cpuUsage(cpu)
    console.log(JSON.stringify({ code, message, cpuMs: (used.user + used.system) / 1000, rssMB: (process.resourceUsage().maxRSS - before) / 1024 }))
}

main()
