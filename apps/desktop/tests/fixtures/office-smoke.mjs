/** Office routes installed only in the private Desktop packaging profile. */
import { readFile } from 'node:fs/promises'
import { inspect } from 'node:util'

/**
 * Serve one operation per request so a failed conversion can be identified and retried independently.
 * @param ctx Host plugin context with the Office provider and web server.
 * @param inputs Base64 Office fixtures and their supported smoke operations.
 * @returns Nothing. The plugin context owns route disposal.
 */
export function registerOfficeProbes(ctx, inputs) {
  for (const { extension, bytes: encoded, operations } of inputs) {
    const bytes = Buffer.from(encoded, 'base64')
    for (const operation of operations) {
      const path = `/desktop-smoke-office/${extension}/${operation}`
      const source = { key: `desktop-smoke-${extension}-${operation}`, version: 'fixture', bytes: bytes.length,
        async read() { return { bytes, version: 'fixture' } } }
      ctx.effect(() => ctx.webServer.register({ kind: 'exact', path, async handler(_request, response) {
        const controller = new AbortController()
        response.once('close', () => { if (!response.writableFinished) controller.abort() })
        const { signal } = controller
        try {
          if (operation === 'pdf') {
            const result = await ctx.officeKit.convert({ extension, priority: 'foreground', source }, signal)
            response.end(Buffer.from(result.pdf))
          } else if (operation === 'images') {
            const result = await ctx.officeKit.renderImages({ extension, source,
              maxImages: 4, maxPixels: 16777216, maxDimension: 8192, maxBytes: 64 * 1024 * 1024 }, signal)
            response.end(JSON.stringify(result.images.map(image => Buffer.from(image.png.subarray(0, 8)).toString('hex'))))
          } else {
            const result = operation === 'recalculate'
              ? await ctx.officeKit.recalculate({ extension, format: 'xlsx', source,
                output: { owner: 'desktop-smoke', name: 'recalculated.xlsx' } }, signal)
              : await ctx.officeKit.convertTo({ extension, format: operation, source,
                output: { owner: 'desktop-smoke', name: 'converted.' + operation } }, signal)
            response.end((await readFile(result.path)).subarray(0, 4).toString('hex'))
          }
        } catch (error) {
          if (signal.aborted) return
          const timeout = error?.name === 'OfficeKitError' && error.code === 'timeout'
          response.statusCode = timeout ? 504 : 500
          if (timeout) response.setHeader('x-office-kit-error', 'timeout')
          response.end(inspect(error, { depth: 5 }))
        }
      } }))
    }
  }
}
