import type { LawId } from './law'
import type { Finding, InDraft, InvoiceSettings, OutDraft, Party, Seller, Suggestions } from './types'
import { LAW_VALUES } from './law'
import { toCents, toScaled, totalsOf, vatOf } from './money'

/**
 * The checks on an invoice before a person finishes or records it: plain code over the fields, never
 * a model and never a guess about meaning. `block` = the law (or the arithmetic) does not allow it as
 * it stands; `warn` = allowed, but a person should look; `info` = good to know. Each names its law
 * sheets, so the page can show the rule itself. Client-safe: the editor runs the same checks live.
 */
const finding = (level: Finding['level'], code: string, law: LawId[], params?: Record<string, string>): Finding => ({ code, level, law, ...(params ? { params } : {}) })

/** EU member states (ISO codes); Greece's VAT ids start with EL. */
export const EU = ['AT', 'BE', 'BG', 'CY', 'CZ', 'DE', 'DK', 'EE', 'ES', 'FI', 'FR', 'GR', 'HR', 'HU', 'IE', 'IT', 'LT', 'LU', 'LV', 'MT', 'NL', 'PL', 'PT', 'RO', 'SE', 'SI', 'SK'] as const
const inEu = (c: string) => (EU as readonly string[]).includes(c)

const VAT_ID = /^[A-Z]{2}[0-9A-Z+*]{2,12}$/
/** The form of a VAT id only (German ones: DE + 9 digits); whether it exists is the BZSt's answer. */
export function vatIdFormOk(id: string): boolean {
  const s = id.replace(/\s/g, '')
  return s.startsWith('DE') ? /^DE\d{9}$/.test(s) : VAT_ID.test(s)
}

const hasAddress = (p: Party | Seller) => Boolean(p.name && p.street && p.postcode && p.city)
const RATES: readonly string[] = LAW_VALUES.vatRates.values
const SMALL = toCents(LAW_VALUES.smallAmountGross.value)

export function checkOut(d: OutDraft, settings: InvoiceSettings, today: string): Finding[] {
  const out: Finding[] = []
  const block = (code: string, law: LawId[], params?: Record<string, string>) => out.push(finding('block', code, law, params))
  const warn = (code: string, law: LawId[], params?: Record<string, string>) => out.push(finding('warn', code, law, params))
  const seller = settings.seller
  const totals = totalsOf(d.lines)
  const gross = toCents(totals.gross)
  const special = d.treatment === 'reverse_charge' || d.treatment === 'intra_eu_supply'

  if (!seller || !hasAddress(seller)) block('seller_address_missing', ['invoice_contents'])
  if (seller && !seller.taxNumber && !seller.vatId) block('seller_tax_id_missing', ['invoice_contents'])
  if (seller?.vatId && !vatIdFormOk(seller.vatId)) block('seller_vat_id_malformed', ['invoice_contents'])
  if (seller && !seller.iban) warn('seller_iban_missing', [])
  if (!hasAddress(d.customer)) {
    // Up to EUR 250 the customer's name and address may be left out, except for reverse charge and EU supplies.
    if (gross <= SMALL && !special) out.push(finding('info', 'customer_address_optional', ['small_amount']))
    else block('customer_address_missing', ['invoice_contents'])
  }
  if (d.lines.length === 0) block('no_lines', ['invoice_contents'])
  else if (gross <= 0n) block('total_not_positive', [])
  if (d.serviceFrom > d.serviceTo) block('service_period_reversed', ['invoice_contents'])
  if (d.issueDate > today) warn('issue_date_future', [])
  if (d.dueDate && d.dueDate < d.issueDate) block('due_before_issue', [])

  if (d.treatment === 'standard') {
    if (settings.smallBusiness) block('small_business_charges_vat', ['small_business', 'wrong_vat'])
    for (const r of totals.byRate) {
      if (toScaled(r.rate, 2) === 0n) block('standard_without_vat', ['vat_rate', 'invoice_contents'])
      else if (!RATES.includes(r.rate)) block('vat_rate_unknown', ['vat_rate', 'vat_rate_reduced'], { rate: r.rate })
      if (r.rate === '7.00') out.push(finding('info', 'reduced_rate_used', ['vat_rate_reduced']))
    }
    if (d.customer.country !== 'DE') warn('foreign_customer_with_vat', ['wrong_vat', 'reverse_charge'])
  } else if (toCents(totals.tax) !== 0n) {
    block('vat_not_allowed', [d.treatment === 'small_business' ? 'small_business' : 'invoice_contents', 'wrong_vat'])
  }
  if (d.treatment === 'small_business' && !settings.smallBusiness) block('not_a_small_business', ['small_business'])
  if (settings.smallBusiness && d.treatment !== 'small_business' && d.treatment !== 'standard') warn('small_business_other_treatment', ['small_business'])
  if (special) {
    if (!seller?.vatId) block('seller_vat_id_missing', [d.treatment === 'intra_eu_supply' ? 'intra_eu_supply' : 'reverse_charge_invoice'])
    if (d.customer.country === 'DE') {
      if (d.treatment === 'intra_eu_supply') block('customer_not_in_other_eu_state', ['intra_eu_supply'])
      else {
        warn('domestic_reverse_charge', ['reverse_charge', 'reverse_charge_invoice'])
        // The e-invoice format asks for one of the two (EN 16931 BR-AE-02), at home and outside the EU.
        if (!d.customer.vatId && !d.customer.taxNumber) block('customer_id_missing', ['reverse_charge_invoice'])
      }
    } else if (inEu(d.customer.country)) {
      if (!d.customer.vatId) block('customer_vat_id_missing', [d.treatment === 'intra_eu_supply' ? 'intra_eu_supply' : 'reverse_charge_invoice'])
    } else if (d.treatment === 'intra_eu_supply') block('customer_not_in_other_eu_state', ['intra_eu_supply'])
    else if (!d.customer.vatId && !d.customer.taxNumber) block('customer_id_missing', ['reverse_charge_invoice'])
  }
  if (d.customer.vatId && !vatIdFormOk(d.customer.vatId)) block('customer_vat_id_malformed', [])
  if (d.treatment === 'export') {
    if (inEu(d.customer.country)) block('export_inside_eu', [])
    // EN 16931 BR-G-02.
    if (!seller?.vatId) block('seller_vat_id_missing', [])
  }
  if (d.treatment === 'exempt' && !d.exemptionNote) block('exemption_note_missing', ['invoice_contents'])
  return out
}

/** Net + tax = gross and tax = net × rate per rate (one cent tolerance per amount: suppliers round per line). */
export function checkAmounts(amounts: InDraft['amounts']): Finding[] {
  const out: Finding[] = []
  for (const a of amounts) {
    const net = toCents(a.net)
    const tax = toCents(a.tax)
    if (net + tax !== toCents(a.gross)) out.push(finding('block', 'amounts_do_not_add_up', [], { rate: a.rate }))
    const off = tax - vatOf(net, a.rate)
    if (off > 5n || off < -5n) out.push(finding('warn', 'vat_does_not_match_rate', ['invoice_contents'], { rate: a.rate }))
  }
  return out
}

export type InContext = {
  today: string
  /** Another recorded invoice of the same supplier with the same number. */
  duplicateOf: string | null
  /** The file is an e-invoice we could read. */
  eInvoice: boolean
  /** What the e-invoice reader found wrong with the file. */
  readProblems: string[]
}

export function checkIn(d: InDraft, ctx: InContext): Finding[] {
  const out: Finding[] = []
  const block = (code: string, law: LawId[], params?: Record<string, string>) => out.push(finding('block', code, law, params))
  const warn = (code: string, law: LawId[], params?: Record<string, string>) => out.push(finding('warn', code, law, params))
  const gross = d.amounts.reduce((s, a) => s + toCents(a.gross), 0n)
  const tax = d.amounts.reduce((s, a) => s + toCents(a.tax), 0n)
  const small = gross <= SMALL && gross > 0n

  if (!d.supplier?.name) block('supplier_missing', ['invoice_contents'])
  else if (!hasAddress(d.supplier)) warn('supplier_address_missing', [small ? 'small_amount' : 'invoice_contents'])
  if (!d.issueDate) block('issue_date_missing', ['invoice_contents'])
  else if (d.issueDate > ctx.today) warn('issue_date_future', [])
  if (d.amounts.length === 0) block('amounts_missing', ['invoice_contents'])
  if (!d.treatment) block('treatment_missing', [])
  if (!d.category) block('category_missing', [])
  if (!d.number) out.push(small ? finding('info', 'number_optional', ['small_amount']) : finding('warn', 'number_missing', ['invoice_contents']))
  if (d.supplier && !d.supplier.vatId && !d.supplier.taxNumber && !small) warn('supplier_tax_id_missing', ['invoice_contents'])
  out.push(...checkAmounts(d.amounts))
  if (d.currency !== 'EUR') warn('foreign_currency', [], { currency: d.currency })

  if (d.treatment === 'domestic_vat') {
    if (d.amounts.length > 0 && tax === 0n) warn('domestic_without_vat', ['invoice_contents'])
    for (const a of d.amounts) if (toCents(a.tax) !== 0n && !RATES.includes(a.rate)) warn('vat_rate_unknown', ['vat_rate', 'vat_rate_reduced'], { rate: a.rate })
  } else if (d.treatment && tax !== 0n) {
    warn('vat_shown_but_not_owed', d.treatment === 'reverse_charge' ? ['reverse_charge', 'wrong_vat'] : d.treatment === 'small_business' ? ['small_business', 'unauthorised_vat'] : ['wrong_vat'])
  }
  if (d.treatment === 'reverse_charge') out.push(finding('info', 'you_owe_the_vat', ['reverse_charge']))
  if (d.treatment === 'eu_acquisition' && d.supplier && (d.supplier.country === 'DE' || !inEu(d.supplier.country))) warn('supplier_not_in_other_eu_state', [])
  if (ctx.duplicateOf) warn('possible_duplicate', [], { number: ctx.duplicateOf })
  for (const p of ctx.readProblems) warn('e_invoice_problem', ['e_invoice'], { problem: p })
  if (!ctx.eInvoice && !small && d.supplier?.country === 'DE' && d.treatment === 'domestic_vat') out.push(finding('info', 'no_e_invoice', ['e_invoice', 'e_invoice_transition']))
  return out
}

export const blocks = (findings: readonly Finding[]) => findings.some((f) => f.level === 'block')

/** Below this Clef was not sure enough for a different pick by the person to be worth a remark. */
const SURE = 0.8

/** Where a person's pick and a confident proposal differ: worth a second look, never a block. */
export function differs(picked: Record<string, string | null>, suggestions: Suggestions): Finding[] {
  return Object.entries(picked).flatMap(([field, value]) => {
    const s = suggestions[field]
    return value && s && s.choice !== value && (s.confidence ?? 0) >= SURE ? [{ code: `${field}_differs`, level: 'warn' as const, law: [], params: { suggested: s.choice } }] : []
  })
}
