import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'

const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-test-'))
for (const name of ['TMPDIR', 'TEMP', 'TMP']) process.env[name] = folder
process.on('exit', () => fs.rmSync(folder, { recursive: true, force: true }))

/** The temporary folders of the .ods reader. Import this file first, so that a test file does not see the folders of another one. */
export function odsTemporaryFolders(): string[] {
    return fs.readdirSync(os.tmpdir()).filter(name => name.startsWith('xlsx-tools-ods-'))
}
