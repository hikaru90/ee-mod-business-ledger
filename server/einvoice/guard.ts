import { toCents, toScaled, totalsOf } from '../../invoices/money'
import type { FinalInvoice } from '../../invoices/types'
import { EInvoiceError } from './errors'
import { exemptionReason } from './vat'

/** VAT ids as the standards want them: no spaces. */
export const compactId = (id: string) => id.replace(/\s/g, '')

/**
 * The last guard before a document exists. The checks (checks.ts) tell a person what is missing;
 * this refuses to write a document that would break § 14 UStG or EN 16931 if they were skipped.
 */
export function assertIssuable(inv: FinalInvoice): void {
  const { seller, invoice: d } = inv
  const no = (code: ConstructorParameters<typeof EInvoiceError>[0], detail: string): never => {
    throw new EInvoiceError(code, detail)
  }
  if (!inv.number.trim()) no('number_missing', 'the invoice has no number')
  if (d.lines.length === 0) no('no_lines', `${inv.number} has no lines`)
  if (JSON.stringify(pickTotals(inv.totals)) !== JSON.stringify(pickTotals(totalsOf(d.lines))))
    no('totals_mismatch', `the totals of ${inv.number} are not the sum of its lines`)
  if (d.serviceFrom > d.serviceTo) no('service_period_reversed', `${d.serviceFrom} is after ${d.serviceTo}`)

  if (!seller.name || !seller.street || !seller.postcode || !seller.city) no('seller_address_missing', 'the full name and address of the company (§ 14 Abs. 4 Nr. 1 UStG)')
  if (!seller.vatId && !seller.taxNumber) no('seller_tax_id_missing', 'tax number or VAT id of the company (§ 14 Abs. 4 Nr. 2 UStG)')

  if (d.treatment === 'standard') {
    // Category S needs a rate above zero (BR-S-05).
    if (d.lines.some((l) => toScaled(l.vatRate, 2) === 0n)) no('vat_rate_missing', 'a line of a standard invoice has no VAT rate')
  } else if (d.lines.some((l) => toScaled(l.vatRate, 2) !== 0n)) no('vat_not_allowed', `${d.treatment} invoices carry no VAT`)
  exemptionReason(d)

  // BR-AE-02, BR-IC-02, BR-G-02. For reverse charge a customer outside the EU has no VAT id: its tax
  // number (e.g. a Swiss UID, a US EIN) identifies it instead.
  if (['reverse_charge', 'intra_eu_supply', 'export'].includes(d.treatment) && !seller.vatId) no('seller_vat_id_missing', `${d.treatment} needs the company's VAT id`)
  if (d.treatment === 'intra_eu_supply' && !d.customer.vatId) no('customer_vat_id_missing', "an intra-EU supply needs the customer's VAT id")
  if (d.treatment === 'reverse_charge' && !d.customer.vatId && !d.customer.taxNumber) no('customer_id_missing', "reverse charge needs the customer's VAT id or tax number")

  if (inv.kind === 'cancellation') {
    if (!inv.cancels) no('cancelled_invoice_missing', `${inv.number} does not say which invoice it cancels`)
    // Only invoices above zero can be finished, so taking one back is always below zero.
    if (toCents(inv.totals.gross) >= 0n) no('cancellation_not_negative', `${inv.number} must carry the cancelled amounts with a minus`)
  }
}

const pickTotals = (t: FinalInvoice['totals']) => [t.net, t.tax, t.gross, t.byRate.map((r) => [r.rate, r.net, r.tax, r.gross])]
