import { createXlsxWriter, image } from '../../index'
import { solidPng } from '../shared/make-png'
import { outputPath } from '../shared/output-path'

const logo = solidPng(120, 40, 31, 78, 121)
const products = [
    { sku: 'CH-100', name: 'Office chair', price: 189.9, photo: solidPng(64, 64, 200, 70, 60) },
    { sku: 'DK-210', name: 'Standing desk', price: 429, photo: solidPng(64, 64, 60, 140, 200) },
    { sku: 'LM-305', name: 'Desk lamp', price: 39.5, photo: solidPng(64, 64, 240, 180, 40) }
]

async function main(): Promise<void> {
    const file = outputPath('15-catalog.xlsx')
    const writer = createXlsxWriter(file, { sheetName: 'Catalog', columnWidths: [12, 24, 12, 14, 4, 20] })

    try {
        await writer.addImage(logo, { cell: 'F1', alt: 'Company logo' })

        const objects: Record<string, unknown>[] = []
        for (const product of products) {
            objects.push({
                sku: product.sku,
                name: product.name,
                price: product.price,
                photo: image(product.photo, { width: 48, alt: product.name })
            })
        }
        await writer.writeObjects(objects, [
            { key: 'sku', header: 'SKU' },
            { key: 'name', header: 'Name' },
            { key: 'price', header: 'Price', type: 'number', format: '#,##0.00' },
            { key: 'photo', header: 'Photo' }
        ])

        const result = await writer.end()
        console.log(`Wrote ${result.rows} rows and ${result.images} pictures to ${file}`)
    } catch (error) {
        await writer.abort(error as Error)
        throw error
    }
}

main().catch(error => {
    console.error(error)
    process.exitCode = 1
})
