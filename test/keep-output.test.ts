import { after, test } from 'node:test'
import * as assert from 'node:assert/strict'
import realFs from 'fs'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { spawn, spawnSync } from 'child_process'
import { openTemplate, openWorkbook, TemplateWriter, XlsxTemplate } from '../index'
import { ByteSink } from '../src/byte-sink'
import { openFileOutput } from '../src/file-output'
import { simpleTemplate } from './support/build-template'
import { isBun } from './support/runtime'

const workFolder = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-keep-output-'))
const isWindows = process.platform === 'win32'
const isRoot = process.geteuid?.() === 0
const onPosix = { skip: isWindows ? 'POSIX only' : false }
const asRoot = { skip: isRoot ? false : 'needs root' }
const asUser = { skip: isWindows || isRoot ? 'needs a POSIX user that is not root' : false }
const NO_PATCH = 'Bun does not let a test replace a function of fs'
const withPatch = { skip: isBun ? NO_PATCH : false }
const withPatchOnPosix = { skip: isBun ? NO_PATCH : onPosix.skip }
const TEMPORARY_NAME = /^\.xlsx-tools-[0-9a-f]{16}\.tmp$/
const ROWS = [{ date: 1, item: 'a', qty: 1 }, { date: 2, item: 'b', qty: 2 }]

after(() => fs.rmSync(workFolder, { recursive: true, force: true }))

let folders = 0
function newFolder(): string {
    const folder = path.join(workFolder, `case-${++folders}`)
    fs.mkdirSync(folder)
    return folder
}

function oldReport(mode = 0o644): { folder: string, target: string } {
    const folder = newFolder()
    const target = path.join(folder, 'report.xlsx')
    fs.writeFileSync(target, 'old')
    if (!isWindows) fs.chmodSync(target, mode)
    return { folder, target }
}

function assertOldFileAlone(folder: string, target: string): void {
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
}

type Patch = { on: object, name: string, value: unknown }

async function patched<T>(patches: Patch[], run: () => T | Promise<T>): Promise<T> {
    const saved = patches.map(({ on, name }) => (on as Record<string, unknown>)[name])
    for (const { on, name, value } of patches) (on as Record<string, unknown>)[name] = value
    try {
        return await run()
    } finally {
        patches.forEach(({ on, name }, index) => { (on as Record<string, unknown>)[name] = saved[index] })
    }
}

function failWith(code: string): Error {
    return Object.assign(new Error(`${code}: simulated`), { code })
}

function throwing(code: string): () => never {
    return () => { throw failWith(code) }
}

async function writeAndClose(target: string, text = 'new'): Promise<void> {
    const sink = openFileOutput(target)
    sink.write(Buffer.from(text))
    await sink.close()
}

function modeOf(file: string): string {
    return (fs.statSync(file).mode & 0o777).toString(8)
}

let sharedTemplate: Promise<XlsxTemplate> | undefined
async function template(): Promise<XlsxTemplate> {
    sharedTemplate ??= simpleTemplate().then(source => openTemplate(source))
    return sharedTemplate
}

test('a template fill replaces the old file only at the end', async () => {
    const { folder, target } = oldReport()
    const writer = (await template()).createWriter(target)
    await writer.writeObjects(ROWS)
    const during = fs.readdirSync(folder).filter(name => name !== 'report.xlsx')
    assert.equal(during.length, 1)
    assert.match(during[0], TEMPORARY_NAME)
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
    await writer.end()
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    const workbook = await openWorkbook(target)
    let rows = 0
    for await (const row of workbook.rows(0)) if (row.values.includes('a') || row.values.includes('b')) rows++
    await workbook.close()
    assert.equal(rows, 2)
})

const failures: [string, (writer: TemplateWriter) => Promise<unknown>][] = [
    ['an unknown key in the first write', writer => writer.writeObjects([{ unknown: 1 }])],
    ['an unknown key after some rows', async writer => { await writer.writeObjects(ROWS); await writer.writeObjects([{ unknown: 1 }]) }],
    ['an abort after some rows', async writer => { await writer.writeObjects(ROWS); await writer.abort(new Error('stop')); throw new Error('stop') }],
    ['an abort before the first row', async writer => { await writer.abort(); throw new Error('stop') }]
]

for (const [name, run] of failures) {
    test(`a template fill keeps the old file after ${name}`, async () => {
        const { folder, target } = oldReport()
        await assert.rejects(run((await template()).createWriter(target)))
        assertOldFileAlone(folder, target)
    })

    test(`a template fill leaves an empty folder after ${name}`, async () => {
        const folder = newFolder()
        await assert.rejects(run((await template()).createWriter(path.join(folder, 'report.xlsx'))))
        assert.deepEqual(fs.readdirSync(folder), [])
    })
}

test('close() of the template keeps the old file of a writer that is open', async () => {
    const { folder, target } = oldReport()
    const own = await openTemplate(await simpleTemplate())
    const writer = own.createWriter(target)
    await writer.writeObjects(ROWS)
    await own.close()
    assertOldFileAlone(folder, target)
})

test('a failed write, sync or rename keeps the old file, and the caller gets the first error', withPatch, async () => {
    const lateError = (code: string) => (...values: unknown[]) => { setImmediate(values[values.length - 1] as (error: Error) => void, failWith(code)) }
    const cases: [string, Patch[]][] = [
        ['ENOSPC', [{ on: realFs, name: 'writev', value: lateError('ENOSPC') }]],
        ['EIO', [{ on: realFs, name: 'fsync', value: lateError('EIO') }]],
        ['EXDEV', [{ on: realFs.promises, name: 'rename', value: async () => { throw failWith('EXDEV') } }]]
    ]
    for (const [code, patches] of cases) {
        const { folder, target } = oldReport()
        await patched(patches, async () => {
            const writer = (await template()).createWriter(target)
            await assert.rejects(writer.writeObjects(ROWS).then(() => writer.end()), (error: NodeJS.ErrnoException) => error.code === code)
        })
        assertOldFileAlone(folder, target)
    }
})

test('a file system without fsync still gets the file', withPatch, async () => {
    const { target } = oldReport()
    for (const code of ['EINVAL', 'ENOTSUP', 'ENOSYS']) {
        await patched([{ on: realFs, name: 'fsync', value: (_descriptor: number, done: (error: Error) => void) => done(failWith(code)) }], () => writeAndClose(target, code))
        assert.equal(fs.readFileSync(target, 'utf8'), code)
    }
})

test('the end waits for the disk only when an old file exists', withPatch, async () => {
    const original = realFs.fsync
    let synced = 0
    const counted = (descriptor: number, done: (error: Error | null) => void) => {
        synced++
        original(descriptor, done)
    }
    const syncsOf = async (target: string, duringExport?: () => void) => {
        synced = 0
        await patched([{ on: realFs, name: 'fsync', value: counted }], async () => {
            const sink = openFileOutput(target)
            sink.write(Buffer.from('new'))
            duringExport?.()
            await sink.close()
        })
        assert.equal(fs.readFileSync(target, 'utf8'), 'new')
        return synced
    }
    const appears = path.join(newFolder(), 'report.xlsx')
    const disappears = oldReport().target
    assert.equal(await syncsOf(path.join(newFolder(), 'report.xlsx')), 0)
    assert.equal(await syncsOf(oldReport().target), 1)
    assert.equal(await syncsOf(appears, () => fs.writeFileSync(appears, 'old')), 1)
    assert.equal(await syncsOf(disappears, () => fs.unlinkSync(disappears)), 0)
})

test('short writes give the complete file in the right order', withPatch, async () => {
    const { target } = oldReport()
    const original = realFs.writev
    const short = (descriptor: number, chunks: Uint8Array[], done: (error: Error | null, written: number) => void) => {
        const all = Buffer.concat(chunks)
        const part = all.subarray(0, Math.max(1, Math.floor(all.length / 3)))
        ;(original as (...values: unknown[]) => void)(descriptor, [part], (error: Error | null) => done(error, part.length))
    }
    const expected: Buffer[] = []
    await patched([{ on: realFs, name: 'writev', value: short }], async () => {
        const sink = openFileOutput(target)
        for (let index = 0; index < 50; index++) {
            const chunk = Buffer.alloc(997 + index, index)
            expected.push(chunk)
            sink.write(chunk)
        }
        await sink.flushed()
        await sink.close()
    })
    assert.ok(fs.readFileSync(target).equals(Buffer.concat(expected)))
})

test('an abort during the sync wins and keeps the old file', withPatch, async () => {
    const { folder, target } = oldReport()
    let sink: ByteSink | undefined
    let aborted: Promise<void> | undefined
    const original = realFs.fsync
    const abortFirst = (descriptor: number, done: (error: Error | null) => void) => {
        aborted = sink?.abort(new Error('stop in the sync'))
        original(descriptor, done)
    }
    await patched([{ on: realFs, name: 'fsync', value: abortFirst }], async () => {
        sink = openFileOutput(target)
        sink.write(Buffer.from('new'))
        await assert.rejects(sink.close(), /stop in the sync/)
    })
    await aborted
    assertOldFileAlone(folder, target)
})

test('an abort after the commit changes nothing and settles after the end', async () => {
    const { folder, target } = oldReport()
    const order: string[] = []
    let sink: ByteSink | undefined
    let aborted: Promise<unknown> | undefined
    const original = realFs.promises.rename
    const abortFirst = async (from: string, to: string) => {
        aborted = sink?.abort(new Error('too late')).then(() => order.push('abort'))
        await new Promise(resolve => setTimeout(resolve, 30))
        await original(from, to)
        order.push('rename')
    }
    await patched([{ on: realFs.promises, name: 'rename', value: abortFirst }], async () => {
        sink = openFileOutput(target)
        sink.write(Buffer.from('new'))
        await sink.close()
    })
    await aborted
    assert.deepEqual(order, ['rename', 'abort'])
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
})

test('an abort after the end, or a second abort, does nothing', async () => {
    const { folder, target } = oldReport()
    const sink = openFileOutput(target)
    sink.write(Buffer.from('new'))
    await sink.close()
    await sink.abort()
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
    const second = openFileOutput(target)
    second.write(Buffer.from('other'))
    await Promise.all([second.abort(), second.abort()])
    await assert.rejects(second.close())
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
})

test('a temporary file that cannot be removed is named in the error', async () => {
    const { folder, target } = oldReport()
    await patched([{ on: realFs.promises, name: 'unlink', value: async () => { throw failWith('EIO') } }], async () => {
        const writer = (await template()).createWriter(target)
        const failure = await writer.writeObjects([{ unknown: 1 }]).then(() => undefined, error => error as Error & { code?: string })
        const [leftover] = fs.readdirSync(folder).filter(name => TEMPORARY_NAME.test(name))
        assert.equal(failure?.code, 'UNKNOWN_KEYS')
        assert.ok(failure?.message.includes(path.join(folder, leftover)), failure?.message)
        const sink = openFileOutput(target)
        await assert.rejects(sink.abort(), /could not remove the temporary file/)
    })
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
})

test('a temporary file that is gone is not a failure of the abort', async () => {
    const { folder, target } = oldReport()
    const sink = openFileOutput(target)
    await patched([{ on: realFs.promises, name: 'unlink', value: async () => { throw failWith('ENOENT') } }], () => sink.abort())
    assert.equal(fs.readdirSync(folder).length, 2)
})

test('the writer never touches a file that has the temporary name already', withPatch, async () => {
    const { folder, target } = oldReport()
    const original = realFs.openSync
    const taken: string[] = []
    const openSync = (file: string, flags: string | number, mode?: number) => {
        if (flags === 'wx' && taken.length < 2) {
            fs.writeFileSync(file, 'not yours')
            taken.push(file)
        }
        return original(file, flags, mode)
    }
    await patched([{ on: realFs, name: 'openSync', value: openSync }], () => writeAndClose(target))
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
    assert.equal(taken.length, 2)
    for (const file of taken) assert.equal(fs.readFileSync(file, 'utf8'), 'not yours')
    assert.equal(fs.readdirSync(folder).length, 3)
})

test('a folder, a missing folder and a path that ends with a slash fail before a change', async () => {
    const folder = newFolder()
    const inside = path.join(folder, 'inside')
    fs.mkdirSync(inside)
    const codeFor = (file: string) => { try { openFileOutput(file) } catch (error) { return (error as NodeJS.ErrnoException).code } return 'no error' }
    assert.equal(codeFor(inside), 'EISDIR')
    assert.equal(codeFor(path.join(folder, 'missing', 'report.xlsx')), 'ENOENT')
    assert.notEqual(codeFor(`${path.join(folder, 'missing')}${path.sep}`), 'no error')
    assert.notEqual(codeFor(''), 'no error')
    assert.deepEqual(fs.readdirSync(folder), ['inside'])
})

test('a path through a file gives ENOTDIR, also behind a link', onPosix, () => {
    const { folder, target } = oldReport()
    const through = path.join(target, 'new.xlsx')
    assert.throws(() => openFileOutput(through), { code: 'ENOTDIR' })
    const link = path.join(newFolder(), 'link.xlsx')
    fs.symlinkSync(through, link)
    assert.throws(() => openFileOutput(link), { code: 'ENOTDIR' })
    assertOldFileAlone(folder, target)
})

test('a new file causes no error inside the library', withPatch, async () => {
    let thrown = 0
    const counted = (name: 'statSync' | 'lstatSync'): Patch => {
        const original = realFs[name] as (...values: unknown[]) => unknown
        return {
            on: realFs, name, value: (...values: unknown[]) => {
                try {
                    return original(...values)
                } catch (error) {
                    thrown++
                    throw error
                }
            }
        }
    }
    await patched([counted('statSync'), counted('lstatSync')], () => writeAndClose(path.join(newFolder(), 'new.xlsx')))
    assert.equal(thrown, 0)
})

test('a read-only old file stops the export at the start', { skip: isRoot ? 'root can write to each file' : false }, () => {
    const { folder, target } = oldReport()
    fs.chmodSync(target, 0o444)
    assert.throws(() => openFileOutput(target), (error: NodeJS.ErrnoException) => (error.code === 'EACCES' || error.code === 'EPERM') && error.path === target)
    fs.chmodSync(target, 0o644)
    assertOldFileAlone(folder, target)
})

test('a folder where no file can be made gives an error that names the stream', withPatch, async () => {
    const { folder, target } = oldReport()
    const original = realFs.openSync
    const openSync = (file: string, flags: string | number, mode?: number) => flags === 'wx' ? throwing('EACCES')() : original(file, flags, mode)
    await patched([{ on: realFs, name: 'openSync', value: openSync }], () => {
        assert.throws(() => openFileOutput(target), (error: NodeJS.ErrnoException) => error.code === 'EACCES' && error.message.includes('fs.createWriteStream(path)'))
    })
    assertOldFileAlone(folder, target)
})

test('a folder without the right to make files (real)', asUser, () => {
    const { folder, target } = oldReport()
    fs.chmodSync(folder, 0o555)
    try {
        assert.throws(() => openFileOutput(target), { code: 'EACCES' })
    } finally {
        fs.chmodSync(folder, 0o755)
    }
    assertOldFileAlone(folder, target)
})

test('a new file gets the mode of the system, and an old file keeps its mode', onPosix, async () => {
    const folder = newFolder()
    const reference = path.join(folder, 'reference')
    fs.writeFileSync(reference, '')
    const made = path.join(folder, 'made.xlsx')
    await writeAndClose(made)
    assert.equal(modeOf(made), modeOf(reference))
    for (const mode of [0o600, 0o640, 0o644, 0o604, 0o666, 0o755]) {
        const { target } = oldReport(mode)
        await writeAndClose(target)
        assert.equal(modeOf(target), mode.toString(8))
        assert.equal(fs.readFileSync(target, 'utf8'), 'new')
    }
})

test('nobody else can read the temporary file of a private report during the export', onPosix, async () => {
    const { folder, target } = oldReport(0o600)
    const sink = openFileOutput(target)
    const [temporary] = fs.readdirSync(folder).filter(name => TEMPORARY_NAME.test(name))
    assert.equal(modeOf(path.join(folder, temporary)), '600')
    await sink.abort()
})

function withOwner(target: string, uid: number, gid: number): Patch {
    const original = realFs.lstatSync
    const lstatSync = (file: string, options?: fs.StatSyncOptions) => {
        const stat = original(file, options) as fs.Stats
        if (file === target) Object.assign(stat, { uid, gid })
        return stat
    }
    return { on: realFs, name: 'lstatSync', value: lstatSync }
}

test('the bits get smaller when the group or the owner cannot stay', withPatchOnPosix, async () => {
    const refuse: Patch = { on: realFs, name: 'fchownSync', value: throwing('EPERM') }
    const { uid, gid } = fs.statSync(oldReport().target)
    const cases: [number, number, number, string][] = [
        [0o640, uid, gid + 7, '600'],
        [0o644, uid, gid + 7, '644'],
        [0o604, uid, gid + 7, '600'],
        [0o664, uid, gid + 7, '644'],
        [0o644, uid + 7, gid, '644'],
        [0o466, uid + 7, gid, '444']
    ]
    for (const [mode, owner, group, expected] of cases) {
        const { target } = oldReport(mode === 0o466 ? 0o666 : mode)
        const stat = withOwner(target, owner, group)
        const inner = stat.value as (file: string, options?: fs.StatSyncOptions) => fs.Stats
        stat.value = (file: string, options?: fs.StatSyncOptions) => {
            const result = inner(file, options)
            if (file === target) result.mode = (result.mode & ~0o777) | mode
            return result
        }
        await patched([refuse, stat], () => writeAndClose(target))
        assert.equal(modeOf(target), expected, `${mode.toString(8)} with owner ${owner - uid} and group ${group - gid}`)
    }
})

test('a mount that refuses the mode: the result decides', withPatchOnPosix, async () => {
    const refuse: Patch[] = [{ on: realFs, name: 'fchownSync', value: throwing('EPERM') }, { on: realFs, name: 'fchmodSync', value: throwing('EPERM') }]
    const narrow = oldReport(0o644)
    await patched(refuse, () => writeAndClose(narrow.target))
    assert.equal(modeOf(narrow.target), '600')

    const fstatSync = realFs.fstatSync
    const reports = (mode: number): Patch => ({
        on: realFs, name: 'fstatSync', value: (descriptor: number, options?: fs.StatOptions) => {
            const stat = fstatSync(descriptor, options) as fs.Stats
            stat.mode = (stat.mode & ~0o777) | mode
            return stat
        }
    })
    const same = oldReport(0o755)
    await patched([...refuse, reports(0o755)], () => writeAndClose(same.target))
    assert.equal(fs.readFileSync(same.target, 'utf8'), 'new')

    const wide = oldReport(0o600)
    await patched([...refuse, reports(0o777)], () => {
        assert.throws(() => openFileOutput(wide.target), (error: NodeJS.ErrnoException) => error.code === 'EPERM' && error.message.includes('More people could read it'))
    })
    assertOldFileAlone(wide.folder, wide.target)
})

test('a mode that changes during the export, or a file that appears, decides the mode of the new file', onPosix, async () => {
    const changed = oldReport(0o644)
    const first = openFileOutput(changed.target)
    first.write(Buffer.from('new'))
    fs.chmodSync(changed.target, 0o600)
    await first.close()
    assert.equal(modeOf(changed.target), '600')

    const appeared = path.join(newFolder(), 'report.xlsx')
    const second = openFileOutput(appeared)
    second.write(Buffer.from('new'))
    fs.writeFileSync(appeared, 'private', { mode: 0o600 })
    await second.close()
    assert.equal(modeOf(appeared), '600')
    assert.equal(fs.readFileSync(appeared, 'utf8'), 'new')
})

test('root keeps the owner, the group and the mode of the old file', asRoot, async () => {
    const { target } = oldReport(0o640)
    fs.chownSync(target, 33, 33)
    await writeAndClose(target)
    const { uid, gid } = fs.statSync(target)
    assert.deepEqual([uid, gid, modeOf(target)], [33, 33, '640'])
})

test('a sticky folder with a file of a different user stops the export at the start', withPatchOnPosix, async () => {
    const { folder, target } = oldReport(0o666)
    fs.chmodSync(folder, 0o1777)
    const statSync = realFs.statSync
    const otherOwner = (file: string, options?: fs.StatSyncOptions) => Object.assign(statSync(file, options) as fs.Stats, { uid: 4242 })
    await patched([{ on: realFs, name: 'statSync', value: otherOwner }, withOwner(target, 4242, 4242), { on: process, name: 'geteuid', value: () => 1000 }], () => {
        assert.throws(() => openFileOutput(target), (error: NodeJS.ErrnoException) => error.code === 'EPERM' && error.message.includes('sticky'))
    })
    assertOldFileAlone(folder, target)
    await writeAndClose(target)
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
})

test('a mounted file stops the export at the start', { skip: isBun ? NO_PATCH : process.platform === 'linux' ? false : 'Linux only' }, async () => {
    const { folder, target } = oldReport()
    const original = realFs.readFileSync
    let mounts = 0
    const differentMounts = (file: string, options?: BufferEncoding) => String(file).startsWith('/proc/self/fdinfo/') ? `pos:\t0\nmnt_id:\t${++mounts}\n` : original(file, options)
    await patched([{ on: realFs, name: 'readFileSync', value: differentMounts }], () => {
        assert.throws(() => openFileOutput(target), (error: NodeJS.ErrnoException) => error.code === 'EBUSY' && error.message.includes('Mount its folder'))
    })
    assertOldFileAlone(folder, target)
})

const mountedFile = process.env.KEEP_OUTPUT_MOUNTED_FILE
test('a mounted file (real)', { skip: mountedFile === undefined ? 'needs KEEP_OUTPUT_MOUNTED_FILE' : false }, () => {
    const file = mountedFile as string
    const before = fs.readFileSync(file, 'utf8')
    assert.throws(() => openFileOutput(file), { code: 'EBUSY' })
    assert.equal(fs.readFileSync(file, 'utf8'), before)
    assert.deepEqual(fs.readdirSync(path.dirname(file)).filter(name => TEMPORARY_NAME.test(name)), [])
})

test('links: the link stays, and the file behind it is new', onPosix, async () => {
    const { folder, target } = oldReport()
    const outside = newFolder()
    const link = path.join(outside, 'link.xlsx')
    fs.symlinkSync(path.join('..', path.basename(folder), 'report.xlsx'), link)
    await writeAndClose(link)
    assert.ok(fs.lstatSync(link).isSymbolicLink())
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
    assert.deepEqual(fs.readdirSync(outside), ['link.xlsx'])

    const dangling = path.join(outside, 'dangling.xlsx')
    fs.symlinkSync('made.xlsx', dangling)
    await writeAndClose(dangling)
    assert.ok(fs.lstatSync(dangling).isSymbolicLink())
    assert.equal(fs.readFileSync(path.join(outside, 'made.xlsx'), 'utf8'), 'new')

    fs.symlinkSync('loop-b', path.join(outside, 'loop-a'))
    fs.symlinkSync('loop-a', path.join(outside, 'loop-b'))
    assert.throws(() => openFileOutput(path.join(outside, 'loop-a')), { code: 'ELOOP' })
})

test('a folder link with ".." after it: the temporary file is in the folder that the system uses', onPosix, async () => {
    const root = newFolder()
    fs.mkdirSync(path.join(root, 'releases', '5'), { recursive: true })
    fs.mkdirSync(path.join(root, 'releases', 'shared'))
    fs.symlinkSync('releases/5', path.join(root, 'current'))
    fs.symlinkSync('../shared/report.xlsx', path.join(root, 'releases', '5', 'report.xlsx'))
    const shared = path.join(root, 'releases', 'shared')
    for (const output of [`${root}/current/report.xlsx`, `${root}/current/../shared/report.xlsx`]) {
        for (const old of [true, false]) {
            const target = path.join(shared, 'report.xlsx')
            if (old) fs.writeFileSync(target, 'old')
            else fs.rmSync(target, { force: true })
            const sink = openFileOutput(output)
            assert.equal(fs.readdirSync(shared).filter(name => TEMPORARY_NAME.test(name)).length, 1, output)
            sink.write(Buffer.from('new'))
            await sink.close()
            assert.equal(fs.readFileSync(target, 'utf8'), 'new')
            assert.deepEqual(fs.readdirSync(shared), ['report.xlsx'])
        }
    }
    assert.deepEqual(fs.readdirSync(root).sort(), ['current', 'releases'])
    assert.ok(fs.lstatSync(path.join(root, 'releases', '5', 'report.xlsx')).isSymbolicLink())
})

test('a link of a different user in a sticky folder is not followed', withPatchOnPosix, async () => {
    const { folder, target } = oldReport()
    const shared = newFolder()
    const link = path.join(shared, 'link.xlsx')
    fs.symlinkSync(target, link)
    const lstatSync = realFs.lstatSync
    const otherOwner: Patch = { on: realFs, name: 'lstatSync', value: (file: string) => Object.assign(lstatSync(file), { uid: 4242 }) }
    fs.chmodSync(shared, 0o1777)
    await patched([otherOwner], () => {
        assert.throws(() => openFileOutput(link), (error: NodeJS.ErrnoException) => error.code === 'EACCES' && error.path === link)
    })
    assertOldFileAlone(folder, target)
    fs.chmodSync(shared, 0o755)
    await patched([otherOwner], () => writeAndClose(link, 'first'))
    fs.chmodSync(shared, 0o1777)
    await writeAndClose(link, 'second')
    assert.equal(fs.readFileSync(target, 'utf8'), 'second')
})

test('a normal file behind /proc/self/cwd is not an open descriptor: a failure keeps the old file', { skip: process.platform === 'linux' ? false : 'Linux only' }, async () => {
    const { folder, target } = oldReport()
    const sink = openFileOutput(`/proc/self/cwd/${path.relative(process.cwd(), target)}`)
    sink.write(Buffer.from('new'))
    await sink.abort()
    assertOldFileAlone(folder, target)
})

test('flushed() waits while more than 64 KB are in the queue, and reports a failed write', withPatch, async () => {
    const { folder, target } = oldReport()
    const writev = realFs.writev as (...values: unknown[]) => void
    let release = () => {}
    const held = (...values: unknown[]) => { release = () => writev(...values) }
    await patched([{ on: realFs, name: 'writev', value: held }], async () => {
        const sink = openFileOutput(target)
        sink.write(Buffer.alloc(100 * 1024))
        let settled = false
        const waiting = sink.flushed().then(() => { settled = true })
        await new Promise(resolve => setTimeout(resolve, 50))
        assert.equal(settled, false)
        release()
        await waiting
        await sink.abort()
    })
    await patched([{ on: realFs, name: 'writev', value: (...values: unknown[]) => setImmediate(values[2] as (error: Error) => void, failWith('ENOSPC')) }], async () => {
        const sink = openFileOutput(target)
        sink.write(Buffer.alloc(100 * 1024))
        await assert.rejects(sink.flushed(), { code: 'ENOSPC' })
        await sink.abort()
    })
    assertOldFileAlone(folder, target)
})

test('each descriptor is closed after the end, an abort and a failed start', withPatch, async () => {
    const { target } = oldReport()
    const openSync = realFs.openSync
    const opened: number[] = []
    const record: Patch = { on: realFs, name: 'openSync', value: (file: string, flags: string | number, mode?: number) => { const descriptor = openSync(file, flags, mode); opened.push(descriptor); return descriptor } }
    const assertClosed = (count: number) => {
        assert.equal(opened.length, count)
        for (const descriptor of opened.splice(0)) assert.throws(() => fs.fstatSync(descriptor), { code: 'EBADF' })
    }
    await patched([record], () => writeAndClose(target))
    assertClosed(2)
    await patched([record], async () => { const sink = openFileOutput(target); sink.write(Buffer.from('x')); await sink.abort() })
    assertClosed(2)
    if (isWindows) return
    const wide: Patch[] = [{ on: realFs, name: 'fchmodSync', value: throwing('EPERM') }, { on: realFs, name: 'fstatSync', value: (descriptor: number) => Object.assign(fstatSync(descriptor), { mode: 0o100777 }) }]
    const fstatSync = realFs.fstatSync
    await patched([record, ...wide], () => assert.throws(() => openFileOutput(target), { code: 'EPERM' }))
    assertClosed(2)
})

test('many small chunks arrive complete', async () => {
    const { target } = oldReport()
    const sink = openFileOutput(target)
    const expected: Buffer[] = []
    for (let index = 0; index < 5000; index++) {
        const chunk = Buffer.from(`${index},`)
        expected.push(chunk)
        sink.write(chunk)
    }
    await sink.close()
    assert.ok(fs.readFileSync(target).equals(Buffer.concat(expected)))
})

test('a hard link: the other name keeps the old bytes', async () => {
    const { folder, target } = oldReport()
    const other = path.join(folder, 'other.xlsx')
    fs.linkSync(target, other)
    await writeAndClose(target)
    assert.equal(fs.readFileSync(other, 'utf8'), 'old')
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
})

test('a device gets the bytes directly, and a failure does not remove it', async () => {
    const devices = isWindows ? ['\\\\.\\NUL'] : ['/dev/null']
    for (const device of devices) {
        const complete = openFileOutput(device)
        complete.write(Buffer.from('new'))
        await complete.close()
        const stopped = openFileOutput(device)
        stopped.write(Buffer.from('new'))
        await stopped.abort()
        if (!isWindows) assert.ok(fs.statSync(device).isCharacterDevice())
    }
})

test('a named pipe gets the bytes and stays after a failure', onPosix, async () => {
    const pipe = path.join(newFolder(), 'pipe')
    assert.equal(spawnSync('mkfifo', [pipe]).status, 0)
    for (const stop of [false, true]) {
        const reader = spawn('cat', [pipe])
        const chunks: Buffer[] = []
        reader.stdout.on('data', chunk => chunks.push(chunk))
        const closed = new Promise(resolve => reader.once('close', resolve))
        const sink = openFileOutput(pipe)
        sink.write(Buffer.from('new'))
        if (stop) {
            await sink.flushed()
            await new Promise(resolve => reader.stdout.once('data', resolve))
            await sink.abort()
        } else await sink.close()
        await closed
        assert.equal(Buffer.concat(chunks).toString(), 'new')
        assert.ok(fs.statSync(pipe).isFIFO())
    }
})

test('/dev/stdout that goes to a file writes into that file', onPosix, () => {
    const { folder, target } = oldReport()
    const descriptor = fs.openSync(target, 'w')
    const script = `const { openFileOutput } = require(${JSON.stringify(path.resolve(__dirname, '../src/file-output'))}); const sink = openFileOutput('/dev/stdout'); sink.write(Buffer.from('new')); sink.close()`
    const before = fs.statSync(target).ino
    const run = spawnSync(process.execPath, ['-r', 'ts-node/register', '-e', script], { stdio: ['ignore', descriptor, 'pipe'], cwd: path.resolve(__dirname, '..') })
    fs.closeSync(descriptor)
    assert.equal(run.status, 0, run.stderr.toString())
    assert.deepEqual(fs.readdirSync(folder), ['report.xlsx'])
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')
    assert.equal(fs.statSync(target).ino, before)
})

test('a killed process keeps the old file and leaves one temporary file', async () => {
    const { folder, target } = oldReport()
    const script = `const { openFileOutput } = require(${JSON.stringify(path.resolve(__dirname, '../src/file-output'))}); const sink = openFileOutput(${JSON.stringify(target)}); sink.write(Buffer.from('new')); sink.flushed().then(() => { process.stdout.write('ready'); setInterval(() => {}, 1000) })`
    const child = spawn(process.execPath, ['-r', 'ts-node/register', '-e', script], { cwd: path.resolve(__dirname, '..') })
    const closed = new Promise(resolve => child.once('close', resolve))
    await Promise.race([new Promise(resolve => child.stdout.once('data', resolve)), closed])
    child.kill('SIGKILL')
    await closed
    assert.equal(fs.readFileSync(target, 'utf8'), 'old')
    const others = fs.readdirSync(folder).filter(name => name !== 'report.xlsx')
    assert.equal(others.length, 1)
    assert.match(others[0], TEMPORARY_NAME)
})

test('Windows (simulated): the rename tries again while another program has the file open', { skip: isWindows ? false : 'Windows only' }, async () => {
    const original = realFs.promises.rename
    const { target } = oldReport()
    let calls = 0
    const busyTwice = async (from: string, to: string) => { if (++calls <= 2) throw failWith('EPERM'); await original(from, to) }
    await patched([{ on: realFs.promises, name: 'rename', value: busyTwice }], () => writeAndClose(target))
    assert.equal(calls, 3)
    assert.equal(fs.readFileSync(target, 'utf8'), 'new')

    const locked = oldReport()
    const started = Date.now()
    await patched([{ on: realFs.promises, name: 'rename', value: async () => { throw failWith('EPERM') } }], async () => {
        await assert.rejects(writeAndClose(locked.target), (error: NodeJS.ErrnoException) => error.code === 'EPERM' && error.path === locked.target && error.message.includes('Another program has the file open'))
    })
    assert.ok(Date.now() - started >= 1900)
    assertOldFileAlone(locked.folder, locked.target)
})

test('Windows: a file that this process has open', { skip: isWindows ? false : 'Windows only' }, async () => {
    const { folder, target } = oldReport()
    const holder = fs.openSync(target, 'r')
    try {
        await assert.rejects(writeAndClose(target), /Another program has the file open/)
        assertOldFileAlone(folder, target)
        setTimeout(() => fs.closeSync(holder), 500)
        await writeAndClose(target)
        assert.equal(fs.readFileSync(target, 'utf8'), 'new')
    } catch (error) {
        try { fs.closeSync(holder) } catch {}
        throw error
    }
})
