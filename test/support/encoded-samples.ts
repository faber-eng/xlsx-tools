export interface EncodedCase {
    name: string
    label: string
    sample: [string, string]
    boundary: [string, string]
    lead: string | undefined
    invalid: string | undefined
    fourByte: boolean
}

export interface BuiltFile {
    bytes: Buffer
    rows: string[][]
    boundaryOffset: number
}

interface EncodedSamples {
    BLOCK: number
    CASES: EncodedCase[]
    build(caseData: EncodedCase, format: 'html' | 'xml' | 'tsv'): BuiltFile
    fileName(caseData: EncodedCase, format: 'html' | 'xml' | 'tsv'): string
}

const samples = require('../fixtures/read/encoded-samples') as EncodedSamples

export const ENCODED_BLOCK = samples.BLOCK
export const ENCODED_CASES = samples.CASES
export const buildEncoded = samples.build
export const encodedFileName = samples.fileName
