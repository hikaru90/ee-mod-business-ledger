import { CATEGORIES, IN_TREATMENTS, OUT_TREATMENTS, type Category, type InTreatment, type OutTreatment } from '../invoices/types'
import type { DecisionKindSpecFull, DecisionKindSpecOffered } from 'eigen-sdk/official'

/**
 * What Clef proposes on invoices. All of these are proposals shown to a person, who picks or
 * confirms (§ 2 StBerG: we never decide a company's tax matters for it): no answer here is written
 * into an invoice as its treatment or category. No kind asks a person through Needs you either:
 * the invoice page itself is where the person decides, with the alternatives next to it.
 */

/** What Clef reads about a received invoice: its fields and, for a PDF, its text. */
export type InInvoiceState = { supplier: string; supplierCountry: string; vatShown: string; text: string; ownVatFree: boolean }

const inState = (i: InInvoiceState) =>
  [`Supplier: ${i.supplier || 'unknown'}`, `Supplier country: ${i.supplierCountry || 'unknown'}`, `VAT shown on the invoice: ${i.vatShown}`, '', 'The invoice:', i.text].join('\n')

export const invoiceCategory: DecisionKindSpecFull<InInvoiceState, Category> = {
  id: 'invoices.category',
  module: 'invoices',
  title: 'What a received invoice was for',
  instructions: 'This is an invoice a company received. What did the company buy? Judge by the goods or services on the invoice, not by the supplier’s name alone.',
  choices: CATEGORIES,
  criteria: {
    goods: 'Goods or raw materials the company resells or builds into what it sells.',
    external_services: 'Work by freelancers, subcontractors or agencies that goes into what the company delivers to its customers.',
    software: 'Software licences, SaaS and app subscriptions, hosting, cloud servers, domains, AI services.',
    telecom: 'Phone, mobile and internet access.',
    office: 'Office supplies, small items for daily office use, printed matter, books and magazines for work.',
    equipment: 'Durable equipment used for longer than a year: computers, monitors, phones, furniture, machines, cameras.',
    rent: 'Rent and running costs of rooms: office, coworking, storage, electricity, heating, cleaning.',
    travel: 'Business trips: train, flight, taxi, hotel, public transport, parking on a trip.',
    entertainment: 'Restaurant meals and hospitality with business partners or staff, gifts to business partners.',
    vehicle: 'A company vehicle: fuel, charging, repair, leasing, vehicle tax or insurance.',
    advertising: 'Advertising, online ads, sponsoring, trade fairs, promotional material, the company’s own marketing.',
    insurance: 'Business insurance and contributions to professional associations or chambers.',
    bank_fees: 'Account fees, payment provider fees, card fees, interest.',
    advice: 'Lawyers, notaries, tax advisers, auditors, bookkeeping services.',
    training: 'Courses, conferences attended to learn, coaching, professional books bought as training.',
    shipping: 'Postage, parcels, couriers, freight.',
    taxes_dues: 'Public fees, official charges, broadcasting fee, taxes that are a cost of the business.',
    other: 'None of the others fits, or the invoice does not say what was bought.',
  },
  status: 'enforced',
  lowConfidence: 0,
  state: inState,
  logInput: (i) => ({ supplierCountry: i.supplierCountry, vatShown: i.vatShown }),
}

export const invoiceInTreatment: DecisionKindSpecFull<InInvoiceState, InTreatment> = {
  id: 'invoices.in_treatment',
  module: 'invoices',
  title: 'How VAT applies to a received invoice',
  instructions: 'This is an invoice a company in Germany received. How does German VAT apply to it? Judge by what the invoice shows and says, and by where the supplier is.',
  choices: IN_TREATMENTS,
  criteria: {
    domestic_vat: 'The invoice shows German VAT (19 % or 7 %) charged by the supplier.',
    small_business: 'No VAT is shown because the supplier is a German small business (Kleinunternehmer, § 19 UStG); the invoice says so.',
    reverse_charge: 'No VAT is shown because the customer owes it: the invoice says reverse charge / Steuerschuldnerschaft des Leistungsempfängers, or a business abroad supplied a service without charging VAT.',
    eu_acquisition: 'Physical goods delivered from another EU country without VAT, as a tax-free intra-Community supply.',
    exempt: 'No VAT because this kind of supply is exempt, for example insurance, bank interest, medical care, certain training or the letting of rooms.',
    no_vat: 'No VAT question at all: a public fee or tax, a fine, a membership due, or VAT of another country was charged.',
  },
  status: 'enforced',
  lowConfidence: 0,
  state: inState,
  logInput: (i) => ({ supplierCountry: i.supplierCountry, vatShown: i.vatShown }),
}

export type OutInvoiceState = { customerCountry: string; customerHasVatId: boolean; lines: string[] }

/** Asked only for a company that charges VAT; a small business's treatment follows from its setting (code). */
export const invoiceOutTreatment: DecisionKindSpecFull<OutInvoiceState, OutTreatment> = {
  id: 'invoices.out_treatment',
  module: 'invoices',
  title: 'How VAT applies to an invoice we send',
  instructions: 'A company in Germany that charges VAT writes this invoice. How does German VAT apply? Judge by the customer’s country, whether the customer has a VAT id, and whether goods or services are sold.',
  choices: OUT_TREATMENTS,
  criteria: {
    standard: 'German VAT is charged: the customer is in Germany, or is a private person elsewhere in the EU.',
    small_business: 'The seller is a small business that charges no VAT (§ 19 UStG).',
    reverse_charge: 'A service to a business outside Germany, which owes the VAT itself; or construction, building cleaning or a similar supply to a business that itself does such work.',
    intra_eu_supply: 'Physical goods shipped to a business with a VAT id in another EU country.',
    export: 'Physical goods shipped to a customer outside the EU.',
    exempt: 'This kind of supply is exempt from VAT, for example medical care, insurance, certain teaching or the letting of rooms.',
  },
  status: 'enforced',
  lowConfidence: 0,
  state: (i) => [`Customer country: ${i.customerCountry}`, `Customer has a VAT id: ${i.customerHasVatId ? 'yes' : 'no'}`, 'Sold:', ...i.lines.map((l) => `- ${l}`)].join('\n'),
  logInput: (i) => ({ customerCountry: i.customerCountry, customerHasVatId: i.customerHasVatId, lines: i.lines.length }),
}

/** The fields read from a PDF's text: code lists what could be one (by its form), Clef picks which it is. */
export const PDF_FIELDS = ['supplier', 'number', 'issue_date', 'due_date', 'gross', 'tax'] as const
export type PdfField = (typeof PDF_FIELDS)[number]
export type FieldChoiceInput = { field: PdfField; question: string; text: string; candidates: Record<string, string> }

export const invoiceField: DecisionKindSpecOffered<FieldChoiceInput> = {
  id: 'invoices.document_field',
  module: 'invoices',
  title: 'Which text on a received invoice is a field',
  instructions: 'The text of an invoice a company received. Each choice is a piece of that text with the line it stands in. Pick the one that answers the question at the top; pick none when no choice does.',
  choices: [],
  criteria: {},
  offer: (i) => ({ ...i.candidates, none: 'None of the listed pieces answers the question.' }),
  status: 'enforced',
  lowConfidence: 0,
  state: (i) => `Question: ${i.question}\n\nThe invoice:\n${i.text}`,
  logInput: (i) => ({ field: i.field, candidates: Object.keys(i.candidates).length }),
}

export const INVOICE_DECISION_KINDS = [invoiceCategory, invoiceInTreatment, invoiceOutTreatment, invoiceField] as const
