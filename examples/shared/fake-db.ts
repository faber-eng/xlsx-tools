import * as fs from 'fs'
import * as path from 'path'

export interface Order {
    id: number
    order_id: number
    order_number: string
    customer: string
    ordered_at: string
    item_count: number
    product: string
    quantity: number
    unit_price: number
}

export interface RegionSales {
    id: number
    region: string
    branch_count: number
    branch: string
    q1: number
    q2: number
    q3: number
    q4: number
}

export interface Transaction {
    id: number
    booked_at: string
    description: string
    amount: number
    currency: string
    status: 'posted' | 'pending' | 'failed'
}

export function loadTable<T>(name: 'orders' | 'sales-by-region' | 'transactions'): T[] {
    const file = path.join(__dirname, '..', 'data', `${name}.json`)
    return JSON.parse(fs.readFileSync(file, 'utf8')) as T[]
}

function firstIndexAfter(rows: { id: number }[], cursor: number): number {
    let low = 0
    let high = rows.length
    while (low < high) {
        const middle = (low + high) >>> 1
        if (rows[middle].id <= cursor) low = middle + 1
        else high = middle
    }
    return low
}

/**
 * Gives the rows in pages, like this SQL query:
 * SELECT * FROM table WHERE id > $cursor ORDER BY id LIMIT $pageSize
 * Only one page is in memory at a time.
 */
export async function* keysetPages<T extends { id: number }>(table: T[], pageSize: number): AsyncGenerator<T[]> {
    let cursor = 0
    while (true) {
        const start = firstIndexAfter(table, cursor)
        const page = table.slice(start, start + pageSize)
        if (page.length === 0) return
        yield page
        cursor = page[page.length - 1].id
    }
}

const descriptions = ['Office supplies', 'Client lunch', 'Software licence', 'Taxi', 'Customer payment', 'Server hosting']
const statuses: Transaction['status'][] = ['posted', 'posted', 'posted', 'pending', 'failed']

/**
 * Makes a large transaction table one page at a time. It does not keep the rows.
 * Use it to test an export with millions of rows.
 */
export async function* generatedTransactionPages(totalRows: number, pageSize: number): AsyncGenerator<Transaction[]> {
    for (let start = 1; start <= totalRows; start += pageSize) {
        const end = Math.min(start + pageSize - 1, totalRows)
        const page: Transaction[] = new Array(end - start + 1)
        for (let id = start; id <= end; id++) {
            const negative = id % 9 === 0
            page[id - start] = {
                id,
                booked_at: `2026-${String((id % 12) + 1).padStart(2, '0')}-${String((id % 28) + 1).padStart(2, '0')}`,
                description: descriptions[id % descriptions.length],
                amount: negative ? -((id % 5000) * 13) : (id % 100000) * 7.5,
                currency: 'IDR',
                status: statuses[id % statuses.length]
            }
        }
        yield page
    }
}
