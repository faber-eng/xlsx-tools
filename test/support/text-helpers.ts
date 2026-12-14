import * as assert from 'node:assert/strict'
import { CellValue, openWorkbook, ReadOptions, XlsxReadError } from '../../index'
import type { OpenWorkbookOptions, XlsxSource } from '../../index'

export type Cells = CellValue[]

export async function rowsOf(source: XlsxSource, sheet?: string | number, options: ReadOptions & OpenWorkbookOptions = {}): Promise<{ number: number, values: Cells }[]> {
    const workbook = await openWorkbook(source, options)
    try {
        const rows: { number: number, values: Cells }[] = []
        for await (const row of workbook.rows(sheet, options)) rows.push({ number: row.number, values: row.values })
        return rows
    } finally {
        await workbook.close()
    }
}

export async function valuesOf(source: XlsxSource, sheet?: string | number, options: ReadOptions & OpenWorkbookOptions = {}): Promise<Cells[]> {
    const rows = await rowsOf(source, sheet, options)
    const result: Cells[] = []
    for (let index = 0; index < rows.length; index++) result.push(rows[index].values)
    return result
}

export async function formatOf(source: XlsxSource): Promise<string> {
    const workbook = await openWorkbook(source)
    try {
        return workbook.format
    } finally {
        await workbook.close()
    }
}

export async function failureOf(source: XlsxSource, options: ReadOptions & OpenWorkbookOptions = {}): Promise<XlsxReadError> {
    try {
        const workbook = await openWorkbook(source, options)
        try {
            for (let sheet = 0; sheet < workbook.sheets.length; sheet++) {
                for await (const _row of workbook.rows(sheet, options)) {}
            }
        } finally {
            await workbook.close()
        }
    } catch (error) {
        assert.ok(error instanceof XlsxReadError, `expected XlsxReadError, got ${(error as Error)?.stack}`)
        return error
    }
    throw new assert.AssertionError({ message: 'The read did not fail' })
}

export function table(rows: string): Buffer {
    return Buffer.from(`<html><body><table>${rows}</table></body></html>`)
}

export function spreadsheetMl(sheets: string, head = ''): Buffer {
    return Buffer.from(`<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">${head}${sheets}</Workbook>`)
}

export function worksheet(rows: string, name = 'Sheet1'): string {
    return `<Worksheet ss:Name="${name}"><Table>${rows}</Table></Worksheet>`
}

export function cellData(type: string, text: string): string {
    return `<Cell><Data ss:Type="${type}">${text}</Data></Cell>`
}
