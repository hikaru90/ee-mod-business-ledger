import type { RequestHandler } from 'eigen-sdk/official/ui/types'
import { error } from '@sveltejs/kit'
import { EInvoiceError } from '../../../../../../server/einvoice/index'
import { liveInvoicesPort } from '../../../../../../server/live'
import { invoiceManager } from '../../../../../../ui/page-server'
import { InvoiceError } from '../../../../../../server/types'

/** An invoice's file (invoices.file), read directly: PDFs and pictures open in the browser, anything else downloads. */
const INLINE = /^(application\/pdf|image\/(png|jpeg))$/
const UUID = /^[0-9a-f-]{36}$/i

export const GET: RequestHandler = async ({ locals, params }) => {
  await invoiceManager(locals)
  if (!UUID.test(params.id)) error(404, 'Invoice not found')
  let file: { bytes: Uint8Array; mime: string; filename: string }
  try {
    file = await liveInvoicesPort.file(params.id)
  } catch (err) {
    if (err instanceof InvoiceError) error(err.code === 'not_found' ? 404 : 400, err.message)
    // A draft that cannot be printed yet: a field is empty or a character has no glyph.
    if (err instanceof EInvoiceError) error(400, err.message)
    throw err
  }
  const ascii = file.filename.replace(/[^\x20-\x7e]/g, '_').replace(/["\\]/g, '_')
  return new Response(new Uint8Array(file.bytes), {
    headers: {
      'Content-Type': file.mime,
      'Content-Length': String(file.bytes.byteLength),
      'Content-Disposition': `${INLINE.test(file.mime) ? 'inline' : 'attachment'}; filename="${ascii}"; filename*=UTF-8''${encodeURIComponent(file.filename)}`,
      'X-Content-Type-Options': 'nosniff',
      'Cache-Control': 'private, no-store',
    },
  })
}
