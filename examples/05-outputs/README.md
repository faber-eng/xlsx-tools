# 05: Outputs

The writer sends the file to a file path or to a Node.js `Writable`. This example writes the same table to a file, to an HTTP response and to a buffer.

```sh
npx ts-node examples/05-outputs/index.ts
```

## File

```ts
const writer = createXlsxWriter('/data/exports/report.xlsx')
```

`abort()` removes the partial file.

## HTTP response

```ts
response.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
response.setHeader('Content-Disposition', 'attachment; filename="report.xlsx"')
const writer = createXlsxWriter(response)
```

- Do not set `Content-Length`. The size is not known before the end.
- Do all checks (permissions, filters, row count) before you write the first row. After the server sends the headers, it cannot send an error page. If an error occurs, `abort()` destroys the response and the download fails.
- Use this for exports that complete in less time than the timeout of your server or proxy. For large exports, write the file in a background job.

## Amazon S3

The library does not include an S3 client. Use `@aws-sdk/lib-storage` with a `PassThrough` stream:

```ts
import { PassThrough } from 'stream'
import { S3Client } from '@aws-sdk/client-s3'
import { Upload } from '@aws-sdk/lib-storage'
import { createXlsxWriter } from '@faber-eng/xlsx-tools'

const body = new PassThrough()
const upload = new Upload({
    client: new S3Client({}),
    params: { Bucket: 'exports', Key: 'report.xlsx', Body: body }
})
const uploaded = upload.done()

const writer = createXlsxWriter(body)
try {
    await writer.writeHeader(headerHtml)
    for await (const page of db.pages()) {
        await writer.writeChunk(toRowsHtml(page))
    }
    await writer.end()
    await uploaded
} catch (error) {
    await writer.abort(error as Error)
    await upload.abort()
    throw error
}
```

`upload.abort()` removes the parts that S3 received, so no partial object stays in the bucket.

## Buffer

```ts
const processor = createStreamProcessor()
processor.writeHeader(headerHtml)
processor.writeChunk(rowsHtml)
const buffer = await processor.finalize()
```

A buffer holds the full file in memory. A file with 1,000,000 rows is about 18 MB. Use a buffer only for small files. For large files, use a file path or a stream.

Previous: [04-large-export](../04-large-export/README.md). Next: [06-multiple-sheets](../06-multiple-sheets/README.md). Back to [all examples](../README.md)
