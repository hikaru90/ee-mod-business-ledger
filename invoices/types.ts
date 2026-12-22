import { z } from 'zod'

/**
 * Invoices sent and received (plan S1): the shapes the tools, the pages, the e-invoice code and the
 * database share. Client-safe.
 *
 * Who decides: Clef proposes from closed sets, code calculates and checks, a person decides. A
 * proposal lives in `suggestions` and never becomes the invoice's value without a person's call.
 */
const day = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'a date as YYYY-MM-DD')
const money = z.string().regex(/^-?\d{1,12}\.\d{2}$/, 'an amount as a string with two decimals')
const decimal = z.string().regex(/^-?\d{1,12}(\.\d{1,4})?$/, 'a decimal number')
const rate = z.string().regex(/^\d{1,2}\.\d{2}$/, 'a VAT rate as a string with two decimals, e.g. 19.00')

export const partySchema = z
  .object({
    name: z.string().trim().min(1).max(300),
    street: z.string().trim().max(300).default(''),
    postcode: z.string().trim().max(20).default(''),
    city: z.string().trim().max(200).default(''),
    /** ISO 3166-1 alpha-2. */
    country: z.string().regex(/^[A-Z]{2}$/).default('DE'),
    vatId: z.string().trim().max(20).optional(),
    taxNumber: z.string().trim().max(30).optional(),
    email: z.string().trim().max(320).optional(),
    /** Buyer reference / Leitweg-ID (BT-10). */
    reference: z.string().trim().max(100).optional(),
  })
  .strict()
export type Party = z.infer<typeof partySchema>

/** The company as it stands on its invoices; frozen into each invoice when it is finished. */
export const sellerSchema = partySchema
  .omit({ reference: true })
  .extend({
    contactName: z.string().trim().max(200).optional(),
    phone: z.string().trim().max(50).optional(),
    iban: z.string().trim().max(34).optional(),
    bic: z.string().trim().max(11).optional(),
    bankName: z.string().trim().max(200).optional(),
    /** Register court and number, managing directors: the footer the law asks of a GmbH/UG. */
    registerInfo: z.string().trim().max(500).optional(),
  })
  .strict()
export type Seller = z.infer<typeof sellerSchema>

/** UN/ECE Rec 20 units offered in the editor. */
export const UNITS = ['HUR', 'DAY', 'MON', 'C62', 'LS', 'KMT', 'KGM'] as const

export const lineSchema = z
  .object({
    description: z.string().trim().min(1).max(2000),
    quantity: decimal,
    unit: z.enum(UNITS).default('C62'),
    /** Net price per unit. */
    unitPrice: decimal,
    vatRate: rate,
  })
  .strict()
export type InvoiceLine = z.infer<typeof lineSchema>

/**
 * How VAT applies to an invoice we send: closed set, one per invoice.
 * standard = German VAT; small_business = § 19 UStG; reverse_charge = the customer owes it
 * (§ 13b UStG or a customer elsewhere in the EU); intra_eu_supply = tax-free goods to an EU business;
 * export = goods outside the EU; exempt = another exemption, named in exemptionNote.
 */
export const OUT_TREATMENTS = ['standard', 'small_business', 'reverse_charge', 'intra_eu_supply', 'export', 'exempt'] as const
export type OutTreatment = (typeof OUT_TREATMENTS)[number]

/** How VAT applies to an invoice we received: closed set. */
export const IN_TREATMENTS = ['domestic_vat', 'small_business', 'reverse_charge', 'eu_acquisition', 'exempt', 'no_vat'] as const
export type InTreatment = (typeof IN_TREATMENTS)[number]

/** What a cost was for (chosen by a person on every incoming invoice; accounts follow from it later). */
export const CATEGORIES = [
  'goods', 'external_services', 'software', 'telecom', 'office', 'equipment', 'rent', 'travel', 'entertainment', 'vehicle',
  'advertising', 'insurance', 'bank_fees', 'advice', 'training', 'shipping', 'taxes_dues', 'other',
] as const
export type Category = (typeof CATEGORIES)[number]

export const DIRECTIONS = ['out', 'in'] as const
export type Direction = (typeof DIRECTIONS)[number]
export const INVOICE_KINDS = ['invoice', 'cancellation'] as const
/** draft: may change or be discarded. final: content never changes again. cancelled: final, and a cancellation exists. */
export const INVOICE_STATUSES = ['draft', 'final', 'cancelled'] as const
export type InvoiceStatus = (typeof INVOICE_STATUSES)[number]
/** Follows from the payments, never stored: open | partly_paid | paid | overpaid. */
export const PAYMENT_STATES = ['open', 'partly_paid', 'paid', 'overpaid'] as const
export type PaymentState = (typeof PAYMENT_STATES)[number]
export const PAYMENT_ACCOUNTS = ['bank', 'card', 'cash', 'paypal', 'private', 'offset'] as const
export type PaymentAccount = (typeof PAYMENT_ACCOUNTS)[number]

/** What a person may edit on a draft we send. */
export const outDraftSchema = z
  .object({
    customer: partySchema,
    contactId: z.string().max(200).nullable().default(null),
    issueDate: day,
    serviceFrom: day,
    serviceTo: day,
    dueDate: day.nullable().default(null),
    treatment: z.enum(OUT_TREATMENTS),
    exemptionNote: z.string().trim().max(500).optional(),
    lines: z.array(lineSchema).max(200),
    intro: z.string().trim().max(2000).optional(),
    note: z.string().trim().max(2000).optional(),
    /** Language of the PDF. */
    language: z.enum(['de', 'en']).default('de'),
  })
  .strict()
export type OutDraft = z.infer<typeof outDraftSchema>

/** What a person records about an invoice received. Amounts are the document's, not computed. */
export const inDraftSchema = z
  .object({
    supplier: partySchema.nullable(),
    contactId: z.string().max(200).nullable().default(null),
    number: z.string().trim().max(200).nullable(),
    issueDate: day.nullable(),
    serviceFrom: day.nullable().default(null),
    serviceTo: day.nullable().default(null),
    dueDate: day.nullable().default(null),
    currency: z.string().regex(/^[A-Z]{3}$/).default('EUR'),
    amounts: z.array(z.object({ rate, net: money, tax: money, gross: money }).strict()).max(10),
    treatment: z.enum(IN_TREATMENTS).nullable(),
    category: z.enum(CATEGORIES).nullable(),
    note: z.string().trim().max(2000).optional(),
  })
  .strict()
export type InDraft = z.infer<typeof inDraftSchema>

/** One of Clef's proposals: what it would pick, how sure, and what else was close. Never a decision. */
export type Suggestion = {
  choice: string
  confidence: number | null
  alternatives: { choice: string; probability: number }[]
  decisionId: string
}
/** Keys: treatment, category, and for a PDF without e-invoice data the fields read from its text. */
export type Suggestions = Record<string, Suggestion>

/**
 * A finding of the checks (checks.ts, plain code): `block` stops finishing or recording, `warn`
 * needs a look, `info` tells. `code` is worded by the page; `law` names law sheets (law.ts).
 */
export type Finding = { code: string; level: 'block' | 'warn' | 'info'; law: string[]; params?: Record<string, string> }

export type Payment = {
  id: string
  paidOn: string
  amount: string
  account: PaymentAccount
  note: string | null
  /** Set on the entry that takes an earlier one back. */
  reversesId: string | null
  reversed: boolean
  createdAt: string
  createdBy: { id: string; name: string }
}

export type InvoiceListItem = {
  id: string
  direction: Direction
  kind: (typeof INVOICE_KINDS)[number]
  status: InvoiceStatus
  number: string | null
  counterparty: string | null
  filename: string | null
  issueDate: string | null
  dueDate: string | null
  currency: string
  net: string
  tax: string
  gross: string
  paid: string
  open: string
  paymentState: PaymentState
  overdue: boolean
  filedAt: string | null
  category: Category | null
  archiveDocumentId: string | null
  createdAt: string
}

export type InvoiceDetail = InvoiceListItem & {
  out: OutDraft | null
  in: InDraft | null
  /** Out: the company as printed (live for a draft, frozen once final). */
  seller: Seller | null
  byRate: { rate: string; net: string; tax: string; gross: string }[]
  payments: Payment[]
  suggestions: Suggestions
  findings: Finding[]
  /** In: where the fields came from. e_invoice = the file's own structured data. */
  readFrom: 'e_invoice' | 'pdf_text' | 'person' | null
  cancelsId: string | null
  cancelledById: string | null
  finalizedAt: string | null
  finalizedBy: { id: string; name: string } | null
  history: { at: string; actor: { id: string; name: string }; kind: string; payload: unknown }[]
}

export const invoiceSettingsSchema = z
  .object({
    seller: sellerSchema.nullable(),
    /** § 19 UStG: the company charges no VAT. */
    smallBusiness: z.boolean(),
    /** Text before the running number, e.g. "RE-" gives RE-2026-0001. */
    numberPrefix: z.string().regex(/^[A-Z0-9-]{0,10}$/),
    paymentDays: z.number().int().min(0).max(365),
  })
  .strict()
export type InvoiceSettings = z.infer<typeof invoiceSettingsSchema>

/** A finished invoice as the e-invoice code gets it. */
export type FinalInvoice = {
  number: string
  kind: (typeof INVOICE_KINDS)[number]
  /** For a cancellation: the invoice it cancels. */
  cancels: { number: string; issueDate: string } | null
  seller: Seller
  invoice: OutDraft
  totals: import('./money').Totals
}
