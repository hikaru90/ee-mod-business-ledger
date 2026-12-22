import type { Actions, ModuleRequestEvent, PageServerLoad } from 'eigen-sdk/official/ui/types'
import { error, redirect } from '@sveltejs/kit'
import { toolErrorCode, toolRefusal } from 'eigen-sdk/official'
import { fromCents, toCents, totalsOf } from '../../../../../invoices/money'
import { inDraftSchema, outDraftSchema, type InvoiceDetail, type InvoiceSettings } from '../../../../../invoices/types'
import { formText, invoiceManager, personRun, postedInvoice, refusal } from '../../../../../ui/page-server'
import { germanDay } from '../../../../../server/service'

export const load = (async ({ locals, params, parent }) => {
  await parent()
  const user = await invoiceManager(locals)
  try {
    const [invoice, settings] = await Promise.all([personRun<InvoiceDetail>(user, 'invoices.get', { id: params.id }), personRun<InvoiceSettings>(user, 'invoices.settings_get', {})])
    return { invoice, settings, today: germanDay(new Date()) }
  } catch (err) {
    const code = toolErrorCode(err)
    if (code === 'data_not_found' || code === 'invalid_input') error(404, 'Invoice not found')
    throw err
  }
}) satisfies PageServerLoad

/** One action: run it as the person; a refusal goes back to the page in its own words. */
const act =
  (action: string, run: (user: { id: string }, id: string, form: FormData) => Promise<string | void>) =>
  async ({ request, locals, params }: ModuleRequestEvent) => {
    const user = await invoiceManager(locals)
    let to: string | void
    try {
      to = await run(user, params.id!, await request.formData())
    } catch (err) {
      return refusal(action, err)
    }
    if (to) throw redirect(303, to)
    return { action }
  }

const shape = <T>(schema: { safeParse(v: unknown): { success: true; data: T } | { success: false } }, v: unknown): T => {
  const r = schema.safeParse(v)
  if (!r.success) throw toolRefusal('invalid_input', 'The posted invoice is incomplete.')
  return r.data
}

export const actions = {
  save: act('save', async (user, id, form) => {
    await personRun(user, 'invoices.draft_update', { id, invoice: postedInvoice(form) })
    const { suggestions } = await personRun<InvoiceDetail>(user, 'invoices.get', { id })
    if (!suggestions.treatment) await personRun(user, 'invoices.suggest', { id })
  }),
  finish: act('finish', async (user, id, form) => {
    const invoice = shape(outDraftSchema, postedInvoice(form))
    await personRun(user, 'invoices.draft_update', { id, invoice })
    // What the dialog showed is what is approved.
    await personRun(user, 'invoices.finalize', { id, customer: invoice.customer.name, gross: totalsOf(invoice.lines).gross, treatment: invoice.treatment })
  }),
  saveRecord: act('saveRecord', async (user, id, form) => {
    await personRun(user, 'invoices.record_update', { id, invoice: postedInvoice(form) })
  }),
  record: act('record', async (user, id, form) => {
    const invoice = shape(inDraftSchema, postedInvoice(form))
    await personRun(user, 'invoices.record_update', { id, invoice })
    const gross = fromCents(invoice.amounts.reduce((s, a) => s + toCents(a.gross), 0n))
    await personRun(user, 'invoices.record', { id, supplier: invoice.supplier?.name, gross, treatment: invoice.treatment, category: invoice.category })
  }),
  suggest: act('suggest', async (user, id) => {
    await personRun(user, 'invoices.suggest', { id })
  }),
  discard: act('discard', async (user, id, form) => {
    await personRun(user, 'invoices.discard', { id, reason: formText(form, 'reason') })
    return `/m/business-ledger/invoices?tab=${formText(form, 'tab') === 'out' ? 'out' : 'in'}`
  }),
  cancel: act('cancel', async (user, id, form) => {
    const { newId } = await personRun<{ newId: string }>(user, 'invoices.cancel', { id, reason: formText(form, 'reason') })
    return `/m/business-ledger/invoices/${newId}`
  }),
  pay: act('pay', async (user, id, form) => {
    const note = formText(form, 'note')
    await personRun(user, 'invoices.payment_add', { id, paidOn: formText(form, 'paidOn'), amount: formText(form, 'amount'), account: formText(form, 'account'), ...(note ? { note } : {}) })
  }),
  unpay: act('unpay', async (user, _id, form) => {
    await personRun(user, 'invoices.payment_reverse', { paymentId: formText(form, 'paymentId'), reason: formText(form, 'reason') })
  }),
  filed: act('filed', async (user, id, form) => {
    await personRun(user, 'invoices.set_filed', { ids: [id], filed: formText(form, 'filed') === 'yes' })
  }),
} satisfies Actions
