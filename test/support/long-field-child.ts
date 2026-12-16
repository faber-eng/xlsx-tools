import { csvToXlsx } from '../../index'

const [outputPath, fieldsArgument] = process.argv.slice(2)
const fieldCount = Number(fieldsArgument)
const field = '&'.repeat(32760)
let line = ''
for (let index = 0; index < fieldCount; index++) line += (index === 0 ? '' : ',') + field
const input = Buffer.from(line + '\n')
line = ''

csvToXlsx(input, outputPath, { header: false }).then(() => {
    console.log(JSON.stringify({ ok: true }))
})
