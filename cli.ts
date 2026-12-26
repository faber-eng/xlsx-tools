#!/usr/bin/env node
import * as fs from 'fs'
import * as path from 'path'
import * as util from 'util'
import { csvToXlsx, jsonToXlsx, openWorkbook, xlsToXlsx, xlsxToCsv, xlsxToJson } from './index'
import { checkOutputPassword, checkPassword } from './src/password-rules'
import { isSameFile } from './src/same-file'
import { labelEncoding, TEXT_ENCODING_NAMES } from './src/text-encoding'
import type { CsvToXlsxOptions, JsonToXlsxOptions, XlsToXlsxOptions, XlsxToCsvOptions, XlsxToJsonOptions } from './index'

const EXIT_OK = 0
const EXIT_CONVERSION_ERROR = 1
const EXIT_USAGE_ERROR = 2

const PASSWORD_VARIABLE = 'XLSX_TOOLS_PASSWORD'
const OUTPUT_PASSWORD_VARIABLE = 'XLSX_TOOLS_OUTPUT_PASSWORD'
const MAX_PASSWORD_FILE_BYTES = 4096
const PASSWORD_WAYS = `Use --password-file <file> or the variable ${PASSWORD_VARIABLE}.`
const OUTPUT_PASSWORD_WAYS = `For the password of an .xlsx output, use --output-password-file <file> or the variable ${OUTPUT_PASSWORD_VARIABLE}.`

type Format = 'xlsx' | 'workbook' | 'csv' | 'tsv' | 'json' | 'ndjson'

const FORMAT_NAMES: Record<string, Format> = {
    xlsx: 'xlsx', xls: 'workbook', ods: 'workbook', html: 'workbook', xml: 'workbook', spreadsheetml: 'workbook', csv: 'csv', tsv: 'tsv', json: 'json', ndjson: 'ndjson'
}
const FORMAT_LIST = 'xlsx, xls, ods, html, xml, spreadsheetml, csv, tsv, json or ndjson'
const EXTENSIONS: Record<string, Format> = {
    '.xlsx': 'xlsx', '.xls': 'workbook', '.ods': 'workbook', '.ots': 'workbook', '.fods': 'workbook', '.htm': 'workbook', '.html': 'workbook', '.xml': 'workbook',
    '.csv': 'csv', '.tsv': 'tsv', '.json': 'json', '.ndjson': 'ndjson', '.jsonl': 'ndjson'
}
const DELIMITER_NAMES: Record<string, string> = { tab: '\t', '\\t': '\t', comma: ',', semicolon: ';', pipe: '|' }

const HELP = `xlsx-tools: convert .xlsx files, .xls files, .ods files, HTML tables, SpreadsheetML 2003 files and tab-separated text to and from CSV and JSON. Memory use stays flat.

Usage:
  xlsx-tools convert <input> <output> [options]
  xlsx-tools sheets <input> [--password-file <file>]
  xlsx-tools --help
  xlsx-tools --version

Commands:
  convert   Convert a file. The formats come from the file extensions:
            .xlsx, .xls, .ods, .ots, .htm, .html, .xml, .csv, .tsv, .json, .ndjson and .jsonl.
            You can convert a workbook to CSV or JSON, CSV or JSON to .xlsx, and a workbook to .xlsx.
            A workbook is an .xlsx file, an .xls file (Excel 97-2003, BIFF8), an OpenDocument spreadsheet
            (.ods or .ots, no password), an HTML table file, a SpreadsheetML 2003 file (.xml) or a tab-separated text file with the name .xls.
            The tool finds the format from the first bytes, not from the name.
            For a .txt file with tabs, use --from xls.
            The tool does not write .xls, .ods, HTML or XML files. It does not read flat .fods files.
            A conversion from CSV to JSON is not supported. Convert to .xlsx first.
            Use - for standard input or standard output. Then --from or --to is required.
  sheets    Print one line for each sheet: index, name, state and type, separated by tabs.

Files with a password, for convert and sheets:
  --password-file <file>     The first line of the file is the password of an .xlsx or .xls input. The file has 4,096 bytes at most.
  XLSX_TOOLS_PASSWORD        The variable gives the password when there is no --password-file.
  There is no --password option, because other users of the computer can see the arguments of a process.

An .xlsx output with a password, for convert:
  --output-password-file <file>
                             The first line of the file is the password to open the output. The file has 4,096 bytes at most.
  XLSX_TOOLS_OUTPUT_PASSWORD The variable gives the password when there is no --output-password-file.
  Without one of them, the output has no password, also when the input has one.
  A CSV or JSON output cannot have a password. With the option or the variable set, such a conversion fails.
  A lost password cannot be found again.

Options for all conversions:
  --from <format>            xlsx, xls, ods, html, xml, spreadsheetml, csv, tsv, json or ndjson. Overrides the extension of the input.
                             The names xls, ods, html, xml and spreadsheetml all mean a workbook file.
  --to <format>              The same list. Overrides the extension of the output.
  --sheet <name|index>       The sheet to read from a workbook file. An HTML file has the sheets Table1, Table2 and so on. The default is the first worksheet.
                             For an .xlsx output from CSV or JSON, this is the name of the sheet.
  --delimiter <character>    The CSV delimiter. Also: tab, comma, semicolon, pipe.
                             For CSV input the default is auto, for CSV output a comma.
  --encoding <label>         The text encoding of the input. It applies to CSV input and to HTML, SpreadsheetML and tab-separated input.
                             Labels: utf-8, utf-16le, utf-16be, windows-1250, windows-1251, windows-1252 (latin1), shift_jis (sjis, cp932), euc-jp,
                             gbk (gb2312, cp936), gb18030, big5 (cp950) and euc-kr (cp949). A byte order mark in the file wins.
                             For CSV the default is utf-8. For a workbook file the tool reads the declaration or the bytes.
  --sheet-overflow <mode>    error (default) or new-sheet. For .xlsx output: what to do when a sheet is full.
  --extra-keys <mode>        error (default) or ignore. For JSON input: what to do with a key that the first object does not have.

From a workbook file:
  --no-types                 For HTML tables and tab-separated text: give all cells as text. Without it, numbers, dates and TRUE or FALSE get types.
  --bom                      Write the UTF-8 byte order mark to CSV output, so that Excel opens it as UTF-8.
  --eol <lf|crlf>            The line end of CSV output. The default is crlf.
  --escape-formulas          Put a ' before CSV text that starts with =, +, -, @, tab or CR.
  --format <json|ndjson>     JSON output as one array (json, default) or one object on each line.
  --arrays                   JSON output: an array of values for each row, with no header keys.
  --header-row <number>      JSON output: the row number of the header row.
  --utc                      Write and read dates in UTC. The default is the local time zone.
  --serial-dates             Write the serial number of a date cell, not a date text.

Limits. Each option takes a number or none, for no limit:
  --max-uncompressed-bytes <number>
                             The most bytes that the reader takes from the file. Stops a zip bomb. The default is none.
  --max-source-bytes <number>
                             The largest input in bytes. Stops a huge file or a huge stream on standard input. The default is none.
  --max-text-chars <number>  The most text that the reader gives out, in UTF-16 characters. Stops a file that repeats one long string.
                             The default is 1073741824 (1 GiB).
  --max-cells <number>       From a workbook file: the most cell slots that the reader gives out. A row has one slot for each column up to its last cell.
                             From CSV or JSON: the most cells that the tool writes, with the cells that fill a short row.
                             The default is 500000000.
  --max-output-bytes <number>
                             CSV or JSON output: the most bytes that the tool writes. The default is 4294967296 (4 GiB).

To .xlsx:
  --no-header                The first CSV record is data, not a header.
  --no-types                 Write all CSV cells as text. Without it, numbers, dates and TRUE or FALSE get types.
  --types                    JSON input: also write numbers and dates in strings as typed cells.
  --no-auto-width            Do not calculate the column widths. The tool then holds back no rows, so the first rows reach the file sooner.
  --max-column-width <n>     The largest calculated column width, in characters, from 1 to 255. The default is 50.

From a workbook file to .xlsx:
  The tool copies the values of one sheet. It copies no formulas, styles or other sheets.
  These options work: --sheet (the sheet to read; the new sheet has the same name), --utc, --serial-dates,
  --no-header, --no-types, --no-auto-width, --max-column-width, --sheet-overflow, --max-uncompressed-bytes, --max-source-bytes, --max-text-chars and --max-cells.

Exit codes: 0 done, 1 conversion error, 2 usage error.
`

class UsageError extends Error {}

function fail(message: string): never {
    throw new UsageError(message)
}

const OPTIONS = {
    from: { type: 'string' },
    to: { type: 'string' },
    sheet: { type: 'string' },
    delimiter: { type: 'string' },
    bom: { type: 'boolean' },
    eol: { type: 'string' },
    'escape-formulas': { type: 'boolean' },
    'no-types': { type: 'boolean' },
    types: { type: 'boolean' },
    'no-header': { type: 'boolean' },
    'no-auto-width': { type: 'boolean' },
    'max-column-width': { type: 'string' },
    'header-row': { type: 'string' },
    format: { type: 'string' },
    arrays: { type: 'boolean' },
    utc: { type: 'boolean' },
    'serial-dates': { type: 'boolean' },
    'max-uncompressed-bytes': { type: 'string' },
    'max-source-bytes': { type: 'string' },
    'max-text-chars': { type: 'string' },
    'max-cells': { type: 'string' },
    'max-output-bytes': { type: 'string' },
    'sheet-overflow': { type: 'string' },
    'extra-keys': { type: 'string' },
    'password-file': { type: 'string' },
    'output-password-file': { type: 'string' },
    encoding: { type: 'string' },
    help: { type: 'boolean', short: 'h' },
    version: { type: 'boolean', short: 'v' }
} as const

type Values = { [key in keyof typeof OPTIONS]?: (typeof OPTIONS)[key]['type'] extends 'boolean' ? boolean : string }

function packageVersion(): string {
    let directory = __dirname
    for (let level = 0; level < 5; level++) {
        const file = path.join(directory, 'package.json')
        if (fs.existsSync(file)) {
            const manifest = JSON.parse(fs.readFileSync(file, 'utf8'))
            if (manifest.name === '@faber-eng/xlsx-tools') return manifest.version
        }
        directory = path.dirname(directory)
    }
    return 'unknown'
}

function asFormat(value: string, option: string): Format {
    const format = Object.prototype.hasOwnProperty.call(FORMAT_NAMES, value) ? FORMAT_NAMES[value] : undefined
    if (format === undefined) fail(`${option} must be one of: ${FORMAT_LIST}`)
    return format
}

function resolveFormat(file: string, explicit: string | undefined, option: string): Format {
    if (explicit !== undefined) return asFormat(explicit, option)
    if (file === '-') fail(`${option} is required when the file is - (standard input or output)`)
    const format = EXTENSIONS[path.extname(file).toLowerCase()]
    if (format === undefined) fail(`Cannot find the format of "${file}" from its extension. Use ${option} with one of: ${FORMAT_LIST}`)
    return format
}

function delimiterOf(value: string | undefined, format: Format): string | undefined {
    if (value === undefined) return format === 'tsv' ? '\t' : undefined
    const named = DELIMITER_NAMES[value.toLowerCase()]
    if (named !== undefined) return named
    if (value === 'auto') return value
    if (value.length !== 1 || value === '"' || value === '\r' || value === '\n') {
        fail('--delimiter must be one character that is not a quote, CR or LF. Names: tab, comma, semicolon, pipe, auto.')
    }
    return value
}

function choice<T extends string>(value: string | undefined, allowed: readonly T[], option: string): T | undefined {
    if (value === undefined) return undefined
    if (!(allowed as readonly string[]).includes(value)) fail(`${option} must be one of: ${allowed.join(', ')}`)
    return value as T
}

function encodingOf(value: string | undefined): string | undefined {
    if (value === undefined) return undefined
    if (labelEncoding(value) === undefined) fail(`--encoding must be one of: ${TEXT_ENCODING_NAMES.join(', ')}`)
    return value
}

function headerRowOf(value: string | undefined): number | undefined {
    if (value === undefined) return undefined
    if (!/^[1-9]\d*$/.test(value)) fail('--header-row must be a row number of 1 or more')
    return Number(value)
}

/** `none` gives `Infinity`. */
function limitOf(option: string, value: string | undefined): number | undefined {
    if (value === undefined) return undefined
    if (value === 'none') return Infinity
    if (!/^\d+$/.test(value)) fail(`${option} must be a number, 0 or more, or none`)
    return Number(value)
}

/** For the two limits that are off by default: the library takes no `Infinity` for them. */
function finiteLimitOf(option: string, value: string | undefined): number | undefined {
    const limit = limitOf(option, value)
    return limit === Infinity ? undefined : limit
}

function columnWidthOf(value: string | undefined): number | undefined {
    if (value === undefined) return undefined
    const width = /^\d+(\.\d+)?$/.test(value) ? Number(value) : NaN
    if (!(width >= 1 && width <= 255)) fail('--max-column-width must be a number from 1 to 255')
    return width
}

/** The value of the option would be in the message of a parse error, so this check comes before the parser. */
function refusePasswordOption(argv: string[]): void {
    for (let index = 0; index < argv.length && argv[index] !== '--'; index++) {
        const name = argv[index].split('=', 1)[0]
        if (name === '--password' || name === '--output-password') {
            fail(`There is no ${name} option, because other users of the computer can see the arguments of a process. ${PASSWORD_WAYS} ${OUTPUT_PASSWORD_WAYS}`)
        }
    }
}

/** No message here names the path, because a user can give the password itself in its place. */
function firstLineOf(file: string): string {
    const bytes = Buffer.alloc(MAX_PASSWORD_FILE_BYTES + 1)
    let length = 0
    try {
        const descriptor = fs.openSync(file, 'r')
        try {
            for (let read = 1; read > 0 && length < bytes.length; length += read) read = fs.readSync(descriptor, bytes, length, bytes.length - length, null)
        } finally {
            fs.closeSync(descriptor)
        }
    } catch (error) {
        bytes.fill(0)
        fail(`Cannot read the password file (${(error as NodeJS.ErrnoException).code ?? 'error'}).`)
    }
    try {
        if (length > MAX_PASSWORD_FILE_BYTES) fail(`The password file has more than ${MAX_PASSWORD_FILE_BYTES} bytes.`)
        let text: string
        try {
            text = new TextDecoder('utf-8', { fatal: true }).decode(bytes.subarray(0, length))
        } catch {
            fail('The password file is not UTF-8 text.')
        }
        const end = text.indexOf('\n')
        const line = end === -1 ? text : text.substring(0, end)
        return line.endsWith('\r') ? line.substring(0, line.length - 1) : line
    } finally {
        bytes.fill(0)
    }
}

function validPassword(password: string, source: string, check: (password: string) => void): string {
    try {
        check(password)
    } catch (error) {
        fail(`The password in ${source} is not valid: ${(error as Error).message}`)
    }
    return password
}

function passwordOf(values: Values): string | undefined {
    const file = values['password-file']
    const password = file !== undefined ? firstLineOf(file) : process.env[PASSWORD_VARIABLE] || undefined
    if (password === undefined) return undefined
    return validPassword(password, file !== undefined ? 'the first line of the password file' : `the variable ${PASSWORD_VARIABLE}`, checkPassword)
}

/** An empty variable is an error here: the user asked for a password, and a plain output would look protected. */
function outputPasswordOf(values: Values): string | undefined {
    const file = values['output-password-file']
    const password = file !== undefined ? firstLineOf(file) : process.env[OUTPUT_PASSWORD_VARIABLE]
    if (password === undefined) return undefined
    return validPassword(password, file !== undefined ? 'the first line of the output password file' : `the variable ${OUTPUT_PASSWORD_VARIABLE}`, checkOutputPassword)
}

function refuseOutputPasswordFor(values: Values): void {
    if (values['output-password-file'] !== undefined) fail('--output-password-file works for an .xlsx output only. A CSV or JSON output cannot have a password.')
    if (process.env[OUTPUT_PASSWORD_VARIABLE] !== undefined) {
        fail(`The variable ${OUTPUT_PASSWORD_VARIABLE} is set, but a CSV or JSON output cannot have a password. Remove the variable, or write an .xlsx output.`)
    }
}

async function sheetOf(input: string, sheet: string | undefined, encoding?: string, password?: string): Promise<string | number | undefined> {
    if (sheet === undefined) return undefined
    if (!/^\d+$/.test(sheet)) return sheet
    if (input !== '-') {
        const workbook = await openWorkbook(input, { encoding, password })
        try {
            for (const info of workbook.sheets) {
                if (info.name === sheet) return sheet
            }
        } finally {
            await workbook.close()
        }
    }
    return Number(sheet)
}

function sameFile(input: string, output: string): boolean {
    return input !== '-' && output !== '-' && (path.resolve(input) === path.resolve(output) || isSameFile(input, output))
}

async function convert(positionals: string[], values: Values, streams: { stdinUsed: boolean }): Promise<void> {
    if (positionals.length !== 3) fail('The convert command needs an input and an output: xlsx-tools convert <input> <output>')
    const [, input, output] = positionals
    const from = resolveFormat(input, values.from, '--from')
    const to = resolveFormat(output, values.to, '--to')
    if (sameFile(input, output)) fail('The input and the output are the same file. Use another output file.')
    if (to === 'workbook') {
        const target = (values.to ?? path.extname(output)).replace(/^\./, '').toLowerCase()
        if (target === 'xls') fail('The tool does not write .xls files. Use .xlsx for the output.')
        if (target === 'ods' || target === 'ots' || target === 'fods') fail('The tool does not write .ods files. Use .xlsx, CSV or JSON for the output.')
        fail('The tool does not write HTML or XML files. Use .xlsx, CSV or JSON for the output.')
    }
    if (from === 'xlsx' && to === 'xlsx') fail('The input and the output are both .xlsx. Convert to CSV or JSON, or from CSV or JSON.')
    const readsWorkbook = from === 'xlsx' || from === 'workbook'
    if (!readsWorkbook && to !== 'xlsx') {
        fail(`Converting ${from} to ${to} is not supported. This tool converts to and from .xlsx. Convert to .xlsx first.`)
    }
    if (!readsWorkbook && values['password-file'] !== undefined) {
        fail(`--password-file opens a workbook file. ${OUTPUT_PASSWORD_WAYS}`)
    }
    if (to !== 'xlsx') refuseOutputPasswordFor(values)
    const password = readsWorkbook ? passwordOf(values) : undefined
    const outputPassword = to === 'xlsx' ? outputPasswordOf(values) : undefined

    const source: string | NodeJS.ReadableStream = input === '-' ? process.stdin : input
    if (input === '-') streams.stdinUsed = true
    const destination = output === '-' ? process.stdout : output
    const delimiter = delimiterOf(values.delimiter, readsWorkbook ? to : from)
    const overflow = choice(values['sheet-overflow'], ['error', 'new-sheet'] as const, '--sheet-overflow')
    const sheetOverflow = overflow === 'new-sheet' ? 'newSheet' as const : 'error' as const
    const timeZone = values.utc === true ? 'utc' as const : undefined
    const maxColumnWidth = columnWidthOf(values['max-column-width'])
    const autoWidth = values['no-auto-width'] === true ? false : undefined
    const encoding = encodingOf(values.encoding)

    if (from === 'workbook' && to === 'xlsx') {
        const options: XlsToXlsxOptions = {
            sheet: await sheetOf(input, values.sheet, encoding, password),
            sourcePassword: password,
            outputPassword,
            maxUncompressedBytes: finiteLimitOf('--max-uncompressed-bytes', values['max-uncompressed-bytes']),
            maxSourceBytes: finiteLimitOf('--max-source-bytes', values['max-source-bytes']),
            maxTextChars: limitOf('--max-text-chars', values['max-text-chars']),
            maxCells: limitOf('--max-cells', values['max-cells']),
            header: values['no-header'] === true ? false : undefined,
            types: values['no-types'] === true ? false : undefined,
            sheetOverflow,
            dateTimeZone: timeZone,
            autoWidth,
            maxColumnWidth,
            encoding
        }
        if (values['serial-dates']) options.dates = false
        await xlsToXlsx(source as string, destination, options)
        return
    }

    if (readsWorkbook) {
        const maxUncompressedBytes = finiteLimitOf('--max-uncompressed-bytes', values['max-uncompressed-bytes'])
        const maxSourceBytes = finiteLimitOf('--max-source-bytes', values['max-source-bytes'])
        const maxTextChars = limitOf('--max-text-chars', values['max-text-chars'])
        const maxCells = limitOf('--max-cells', values['max-cells'])
        const maxOutputBytes = limitOf('--max-output-bytes', values['max-output-bytes'])
        const sheet = await sheetOf(input, values.sheet, encoding, password)
        if (to === 'csv' || to === 'tsv') {
            const types = values['no-types'] === true ? false : undefined
            const options: XlsxToCsvOptions = { password, sheet, types, maxUncompressedBytes, maxSourceBytes, maxTextChars, maxCells, maxOutputBytes, encoding, delimiter: delimiter ?? (to === 'tsv' ? '\t' : ','), bom: values.bom, escapeFormulas: values['escape-formulas'], dateTimeZone: timeZone }
            const eol = choice(values.eol, ['lf', 'crlf'] as const, '--eol')
            if (eol !== undefined) options.eol = eol === 'lf' ? '\n' : '\r\n'
            if (values['serial-dates']) options.dates = false
            await xlsxToCsv(source as string, destination, options)
        } else {
            const format = choice(values.format, ['json', 'ndjson'] as const, '--format') ?? (to === 'ndjson' ? 'ndjson' : 'json')
            const options: XlsxToJsonOptions = { password, sheet, types: values['no-types'] === true ? false : undefined, maxUncompressedBytes, maxSourceBytes, maxTextChars, maxCells, maxOutputBytes, encoding, format, rows: values.arrays === true ? 'arrays' : 'objects', headerRow: headerRowOf(values['header-row']), dateTimeZone: timeZone }
            if (values['serial-dates']) options.dates = false
            await xlsxToJson(source as string, destination, options)
        }
        return
    }

    if (from === 'csv' || from === 'tsv') {
        const options: CsvToXlsxOptions = {
            password: outputPassword,
            delimiter: delimiter ?? 'auto',
            header: values['no-header'] === true ? false : undefined,
            types: values['no-types'] === true ? false : undefined,
            sheetOverflow,
            sheetName: values.sheet,
            dateTimeZone: timeZone,
            autoWidth,
            maxColumnWidth,
            maxCells: limitOf('--max-cells', values['max-cells']),
            encoding: encoding as CsvToXlsxOptions['encoding']
        }
        await csvToXlsx(source as string, destination, options)
    } else {
        const options: JsonToXlsxOptions = {
            password: outputPassword,
            format: from === 'ndjson' ? 'ndjson' : 'auto',
            types: values.types === true ? true : undefined,
            extraKeys: choice(values['extra-keys'], ['error', 'ignore'] as const, '--extra-keys'),
            sheetOverflow,
            sheetName: values.sheet,
            dateTimeZone: timeZone,
            autoWidth,
            maxColumnWidth,
            maxCells: limitOf('--max-cells', values['max-cells'])
        }
        await jsonToXlsx(source as string, destination, options)
    }
}

async function listSheets(positionals: string[], values: Values, streams: { stdinUsed: boolean }): Promise<void> {
    if (positionals.length !== 2) fail('The sheets command needs one input: xlsx-tools sheets <input>')
    const input = positionals[1]
    if (values['output-password-file'] !== undefined) fail('The sheets command writes no file. Remove --output-password-file.')
    const password = passwordOf(values)
    if (input === '-') streams.stdinUsed = true
    const workbook = await openWorkbook(input === '-' ? process.stdin : input, { password })
    try {
        let text = ''
        for (const sheet of workbook.sheets) text += `${sheet.index}\t${sheet.name}\t${sheet.state}\t${sheet.type}\n`
        process.stdout.write(text)
    } finally {
        await workbook.close()
    }
}

function describe(error: unknown): string {
    const message = error instanceof Error ? error.message : String(error)
    const code = (error as { code?: unknown } | undefined)?.code
    if (typeof code !== 'string') return message
    const ways = code === 'ENCRYPTED' && message.includes('Give it with the option') ? ` ${PASSWORD_WAYS}` : ''
    return `${message} [${code}]${ways}`
}

function isBrokenPipe(error: unknown): boolean {
    const code = (error as { code?: unknown } | undefined)?.code
    return code === 'EPIPE' || code === 'ENOTCONN'
}

/** Runs the command line. Returns the exit code: 0 done, 1 conversion error, 2 usage error. */
export async function main(argv: string[]): Promise<number> {
    const streams = { stdinUsed: false }
    let outputBroken = false
    process.stdout.on('error', error => { if (isBrokenPipe(error)) outputBroken = true })
    try {
        if (typeof util.parseArgs !== 'function') fail('This command line tool needs Node.js 18.3 or later')
        refusePasswordOption(argv)
        let parsed
        try {
            parsed = util.parseArgs({ args: argv, options: OPTIONS, allowPositionals: true, strict: true })
        } catch (error) {
            fail((error as Error).message)
        }
        const values = parsed.values as Values
        const positionals = parsed.positionals
        if (values.help) {
            process.stdout.write(HELP)
            return EXIT_OK
        }
        if (values.version) {
            process.stdout.write(`${packageVersion()}\n`)
            return EXIT_OK
        }
        if (positionals.length === 0) {
            process.stderr.write(HELP)
            return EXIT_USAGE_ERROR
        }
        if (positionals[0] === 'convert') await convert(positionals, values, streams)
        else if (positionals[0] === 'sheets') await listSheets(positionals, values, streams)
        else fail(`Unknown command "${positionals[0]}". Use convert or sheets.`)
        return EXIT_OK
    } catch (error) {
        if (outputBroken || isBrokenPipe(error)) return EXIT_OK
        if (error instanceof UsageError) {
            process.stderr.write(`xlsx-tools: ${error.message}\nRun xlsx-tools --help for the usage.\n`)
            return EXIT_USAGE_ERROR
        }
        process.stderr.write(`xlsx-tools: error: ${describe(error)}\n`)
        return EXIT_CONVERSION_ERROR
    } finally {
        if (streams.stdinUsed) process.stdin.destroy()
    }
}

if (require.main === module) {
    main(process.argv.slice(2)).then(code => { process.exitCode = code })
}
