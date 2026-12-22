import type { Actions, PageServerLoad } from 'eigen-sdk/official/ui/types'
import type { InvoiceSettings, Seller } from '../../../../../invoices/types'
import { formText, invoiceManager, personRun, refusal } from '../../../../../ui/page-server'

export const load = (async ({ locals, parent }) => {
  await parent()
  return { settings: await personRun<InvoiceSettings>(await invoiceManager(locals), 'invoices.settings_get', {}) }
}) satisfies PageServerLoad

const OPTIONAL = ['vatId', 'taxNumber', 'email', 'contactName', 'phone', 'iban', 'bic', 'bankName', 'registerInfo'] as const

export const actions = {
  save: async ({ request, locals }) => {
    const user = await invoiceManager(locals)
    const f = await request.formData()
    const seller: Seller = { name: formText(f, 'name'), street: formText(f, 'street'), postcode: formText(f, 'postcode'), city: formText(f, 'city'), country: formText(f, 'country') || 'DE' }
    for (const k of OPTIONAL) if (formText(f, k)) seller[k] = formText(f, k)
    try {
      await personRun(user, 'invoices.settings_set', { seller, smallBusiness: formText(f, 'smallBusiness') === 'on', numberPrefix: formText(f, 'numberPrefix'), paymentDays: Number(formText(f, 'paymentDays')) })
      return { action: 'save' }
    } catch (err) {
      return refusal('save', err)
    }
  },
} satisfies Actions
