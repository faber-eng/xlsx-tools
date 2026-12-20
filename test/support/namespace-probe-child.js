'use strict'

const { openTemplate } = require(process.argv[2])

async function main() {
    const source = process.argv[3]
    global.gc()
    const before = process.resourceUsage().maxRSS
    const cpu = process.cpuUsage()
    let code = 'OPENED'
    let message = ''
    try {
        const template = await openTemplate(source)
        await template.close()
    } catch (error) {
        code = error.code
        message = error.message
    }
    const used = process.cpuUsage(cpu)
    console.log(JSON.stringify({ code, message, cpuMs: (used.user + used.system) / 1000, rssMB: (process.resourceUsage().maxRSS - before) / 1024 }))
}

main()
