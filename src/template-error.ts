export type TemplateErrorCode =
    | 'NO_AREA'
    | 'BAD_AREA'
    | 'NO_KEYS'
    | 'UNKNOWN_KEYS'
    | 'UNSUPPORTED_FEATURE'
    | 'MACROS'
    | 'ACTIVE_CONTENT'
    | 'MISSING_VALUE'
    | 'AREA_ORDER'
    | 'TOO_MANY_CELLS'

/** The error that `openTemplate` and the template writer throw for a template rule. A problem with the file itself is an `XlsxReadError`. */
export class TemplateError extends Error {
    readonly code: TemplateErrorCode

    constructor(code: TemplateErrorCode, message: string) {
        super(message)
        this.name = 'TemplateError'
        this.code = code
    }
}
