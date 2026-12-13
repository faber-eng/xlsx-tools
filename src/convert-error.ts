export type ConvertErrorCode =
    | 'BAD_OPTION'
    | 'BAD_CSV'
    | 'BAD_JSON'
    | 'BAD_VALUE'
    | 'FIELD_TOO_LONG'
    | 'TOO_MANY_FIELDS'
    | 'RECORD_TOO_LARGE'
    | 'TOO_DEEP'
    | 'UNKNOWN_KEY'

/** The error that the conversion functions throw for bad CSV or JSON input, a bad option, or an input limit. `code` tells the cause. */
export class ConvertError extends Error {
    readonly code: ConvertErrorCode
    /** The number of the record (CSV record or JSON element) where the error happened, from 1. */
    readonly record?: number

    constructor(code: ConvertErrorCode, message: string, record?: number) {
        super(message)
        this.name = 'ConvertError'
        this.code = code
        if (record !== undefined) this.record = record
    }
}
