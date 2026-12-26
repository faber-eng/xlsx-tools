export type XlsxReadErrorCode =
    | 'NOT_ZIP'
    | 'BAD_ZIP'
    | 'BAD_XLS'
    | 'ENCRYPTED'
    | 'WRONG_PASSWORD'
    | 'MISSING_PART'
    | 'BAD_XML'
    | 'BAD_VALUE'
    | 'LIMIT'
    | 'UNSUPPORTED'
    | 'UNKNOWN_SHEET'
    | 'CLOSED'
    | 'IO'

/** The error that the reader throws for a file it cannot read or a limit that it enforces. `code` tells the cause. */
export class XlsxReadError extends Error {
    readonly code: XlsxReadErrorCode

    constructor(code: XlsxReadErrorCode, message: string, cause?: unknown) {
        super(message, cause === undefined ? undefined : { cause })
        this.name = 'XlsxReadError'
        this.code = code
    }
}
