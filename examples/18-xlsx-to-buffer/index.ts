import * as fs from 'fs'
import { HtmlFragment, convertToBuffer, html, readRows } from '../../index'
import { outputPath } from '../shared/output-path'

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

const items = [
    { sku: 'A-100', name: 'Laptop', units: 4, price: 1299.5 },
    { sku: 'B-200', name: 'Monitor', units: 10, price: 299.05 },
    { sku: 'C-300', name: 'Dock', units: 7, price: 149.11 }
]

async function main(): Promise<void> {
    const body: HtmlFragment[] = []
    for (const item of items) {
        body.push(html`<tr><td>${item.sku}</td><td>${item.name}</td><td>${item.units}</td><td>${item.price}</td></tr>`)
    }

    const buffer = await convertToBuffer(html`
        <table>
            <tr><th>SKU</th><th>Name</th><th>Units</th><th>Price</th></tr>
            ${body}
        </table>`, { detectNumbers: true })
    console.log(`Buffer: ${buffer.length} bytes`)

    const mail = {
        from: 'reports@example.com',
        to: 'team@example.com',
        subject: 'Stock list',
        text: 'The stock list is attached.',
        attachments: [{ filename: 'stock.xlsx', content: buffer, contentType: XLSX_TYPE }]
    }
    console.log(`E-mail: ${mail.attachments[0].filename}, ${mail.attachments[0].content.length} bytes`)

    const response = {
        statusCode: 200,
        isBase64Encoded: true,
        headers: { 'Content-Type': XLSX_TYPE, 'Content-Disposition': 'attachment; filename="stock.xlsx"' },
        body: buffer.toString('base64')
    }
    console.log(`Response: status ${response.statusCode}, base64 body of ${response.body.length} characters`)

    fs.writeFileSync(outputPath('18-stock.xlsx'), mail.attachments[0].content)
    for await (const row of readRows(mail.attachments[0].content)) {
        console.log(JSON.stringify(row.values))
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
