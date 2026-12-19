# 27: Web frameworks

This example sends an `.xlsx` file from an HTTP server. The server writes the rows to the response as the database gives them. The file never stays in memory.

```sh
npx ts-node examples/27-web-frameworks/index.ts
```

Output: `examples/output/27-orders.xlsx`

The program starts a server with `node:http` on a free port. It sends one request to `/orders.xlsx` and saves the answer. The program has no other dependency.

## What it shows

- **A stream as output.** `createXlsxWriter(response, options)` writes to any `Writable`. The HTTP response is a `Writable`.
- **Headers first.** Set `Content-Type` and `Content-Disposition` before the first row.
- **Pages.** The program collects 10 rows and calls `writeObjects`. It waits for the call to end before it reads the next rows.
- **A client that leaves.** The `close` event of the response tells that the client left. The program then calls `abort()` and stops the loop. It uses no `AbortSignal`.

## The shared function

All frameworks use the same function. It is `sendOrders(output)` in [`index.ts`](index.ts). It takes a `Writable`, writes the file and calls `abort()` when the client leaves. When the export fails, it calls `abort()` and throws the error again, so the caller must catch the error and log it. Each code block below does this. Copy it to your own file `orders.ts` and export it.

In the code blocks, `XLSX_TYPE` is the text `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`.

## Express

```ts
import express from 'express'
import { sendOrders } from './orders'

const app = express()

app.get('/orders.xlsx', (request, response) => {
    response.setHeader('Content-Type', XLSX_TYPE)
    response.setHeader('Content-Disposition', 'attachment; filename="orders.xlsx"')
    sendOrders(response).catch(error => console.error(error))
})

app.listen(3000)
```

## Fastify

`reply.hijack()` tells Fastify that your code writes the response. The raw response is a `Writable`.

```ts
import Fastify from 'fastify'
import { sendOrders } from './orders'

const app = Fastify()

app.get('/orders.xlsx', (request, reply) => {
    reply.hijack()
    reply.raw.setHeader('Content-Type', XLSX_TYPE)
    reply.raw.setHeader('Content-Disposition', 'attachment; filename="orders.xlsx"')
    sendOrders(reply.raw).catch(error => request.log.error(error))
})

await app.listen({ port: 3000 })
```

## Hono, Next.js and Bun

These frameworks use the Web `Response`. Make a `PassThrough`, give it to the writer, and give the Web stream of the `PassThrough` to the `Response`.

```ts
import { PassThrough, Readable } from 'node:stream'
import { sendOrders } from './orders'

function ordersResponse(): Response {
    const output = new PassThrough()
    sendOrders(output).catch(error => console.error(error))
    return new Response(Readable.toWeb(output) as ReadableStream, {
        headers: {
            'Content-Type': XLSX_TYPE,
            'Content-Disposition': 'attachment; filename="orders.xlsx"'
        }
    })
}
```

Hono:

```ts
import { serve } from '@hono/node-server'
import { Hono } from 'hono'

const app = new Hono()
app.get('/orders.xlsx', () => ordersResponse())
serve({ fetch: app.fetch, port: 3000 })
```

Next.js, in `app/orders.xlsx/route.ts`:

```ts
export const runtime = 'nodejs'
export const dynamic = 'force-dynamic'

export async function GET(): Promise<Response> {
    return ordersResponse()
}
```

Bun:

```ts
Bun.serve({
    port: 3000,
    routes: { '/orders.xlsx': () => ordersResponse() }
})
```

## Rules

- Use the Node.js runtime in Next.js. The Edge runtime has no `node:stream`.
- Do not use `res.send(buffer)` for a big file. It holds the whole file in memory.
- Put a reverse proxy in front of the server only when it does not buffer the response. A buffer makes the memory use grow again.
- To stop a slow export, see [26-stop-export-on-timeout](../26-stop-export-on-timeout/README.md).

## Check

The file `expected/27-orders.xlsx.json` has the cell values of the downloaded file. Run `npm run examples:verify` to compare them. The code blocks in this file are not run in CI.

Previous: [26-stop-export-on-timeout](../26-stop-export-on-timeout/README.md). Next: [28-fill-template](../28-fill-template/README.md)
