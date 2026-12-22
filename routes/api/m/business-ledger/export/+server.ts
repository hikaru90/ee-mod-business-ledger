import type { RequestHandler } from 'eigen-sdk/official/ui/types'
import { error, redirect } from '@sveltejs/kit'
import { liveInvoicesPort } from '../../../../../server/live'
import { invoiceManager } from '../../../../../ui/page-server'
import { InvoiceError } from '../../../../../server/types'

/** A year's invoices as a ZIP (invoices.export), read directly: a download has no size limit, a tool answer has. */
export const GET: RequestHandler = async ({ locals, url }) => {
  const user = await invoiceManager(locals)
  const year = url.searchParams.get('year') ?? ''
  if (!/^\d{4}$/.test(year)) error(400, 'year')
  try {
    const file = await liveInvoicesPort.export({ id: user.id, name: user.name }, Number(year))
    return new Response(new Uint8Array(file.bytes), {
      headers: { 'Content-Type': 'application/zip', 'Content-Disposition': `attachment; filename="${file.filename}"`, 'X-Content-Type-Options': 'nosniff', 'Cache-Control': 'private, no-store' },
    })
  } catch (err) {
    if (err instanceof InvoiceError && err.code === 'not_found') throw redirect(303, `/m/business-ledger/invoices?empty=${year}`)
    throw err
  }
}
