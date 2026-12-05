import * as fs from 'fs'
import * as path from 'path'

export function outputPath(fileName: string): string {
    const directory = path.join(__dirname, '..', 'output')
    fs.mkdirSync(directory, { recursive: true })
    return path.join(directory, fileName)
}
