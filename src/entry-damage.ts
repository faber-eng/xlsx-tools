import { TemplateError } from './template-error'
import { XlsxReadError } from './xlsx-read-error'

const NOT_FROM_CONTENT = new Set(['CLOSED', 'IO', 'BAD_ZIP', 'NOT_ZIP', 'ENCRYPTED', 'LIMIT'])
const TEMPLATE_CONTENT = new Set(['NO_AREA', 'BAD_AREA', 'NO_KEYS', 'UNSUPPORTED_FEATURE', 'MACROS', 'ACTIVE_CONTENT'])

function isContentError(error: unknown): boolean {
    if (error instanceof XlsxReadError) return !NOT_FROM_CONTENT.has(error.code)
    return error instanceof TemplateError && TEMPLATE_CONTENT.has(error.code)
}

/**
 * A damaged zip entry gives BAD_ZIP, also when its content is wrong. After an error in the content of an entry, reads the rest of the entry.
 * The CRC-32 and size checks of `chunks` then decide: their BAD_ZIP error replaces `error`. Any other end keeps `error`, also LIMIT.
 * Errors that do not come from the content, a LIMIT error, and a stop of the caller, never read the rest: a limit is there to stop the work.
 */
export async function preferDamage(chunks: AsyncGenerator<Buffer, void, undefined>, error: unknown): Promise<never> {
    if (isContentError(error)) {
        try {
            while ((await chunks.next()).done !== true) {
                continue
            }
        } catch (damage) {
            if (damage instanceof XlsxReadError && damage.code === 'BAD_ZIP') throw damage
        }
    }
    throw error
}
