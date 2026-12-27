import type { Writable } from 'stream'
import type { TemplateAreaInfo, TemplateMarkerInfo, TemplateWriter, TemplateWriterOptions } from './template-writer'

/** A template that was read and checked. One template can make many files. Call `close` when you finish. */
export abstract class XlsxTemplate {
    /** The areas that the template has when you give no values. It is empty when the areas depend on the values of `createWriter`. */
    abstract get areas(): TemplateAreaInfo[]

    /**
     * Every `{{key}}` cell of the template (16,384 at most), in sheet order. It does not depend on the values, so it is the list to use when
     * `areas` is empty because the areas depend on the values.
     */
    abstract get markers(): TemplateMarkerInfo[]

    /** The first area of `areas`. */
    abstract get area(): TemplateAreaInfo | undefined

    abstract createWriter(output: string | Writable, options?: TemplateWriterOptions): TemplateWriter

    /** Stops the writers that are open (they fail with `CLOSED`), and removes the temporary copy of a stream source. */
    abstract close(): Promise<void>
}
