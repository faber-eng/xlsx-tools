export const EXCEL_MAX_COLUMNS = 16384
export const MAX_SHEETS = 4096
export const MAX_ZIP32_BYTES = 0xFFFFFFFF
/** The most entries of a zip file. The reader and the writer have the same limit, so the reader opens each file of the writer. */
export const MAX_ZIP_ENTRIES = 20000
export const ZIP_END_RECORD_BYTES = 22
export const ZIP_DIRECTORY_ENTRY_BYTES = 46

export class WorkbookLimitError extends Error {
    readonly code = 'LIMIT'

    constructor(message: string) {
        super(message)
        this.name = 'WorkbookLimitError'
    }
}

export const MAX_SHEET_ROWS = 1048576
