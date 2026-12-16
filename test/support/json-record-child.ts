import { jsonToXlsx } from '../../index'

const [outputPath, kind, unitsArgument] = process.argv.slice(2)
const units = Number(unitsArgument)
const body = (kind === 'array' ? '[],' : '{},').repeat(units).slice(0, -1)
const input = Buffer.from('{"a":[' + body + ']}\n')

jsonToXlsx(input, outputPath, { format: 'ndjson' }).then(() => {
    console.log(JSON.stringify({ ok: true }))
})
