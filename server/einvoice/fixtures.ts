/** Invoices for the specs of this folder. */
import { totalsOf } from '../../invoices/money'
import type { FinalInvoice, InvoiceLine, OutDraft, Seller } from '../../invoices/types'

export const SELLER: Seller = {
  name: 'Müller & Söhne Digital GmbH', street: 'Lindenstraße 12', postcode: '10969', city: 'Berlin', country: 'DE',
  vatId: 'DE123456789', taxNumber: '37/123/45678', email: 'rechnung@example.com', phone: '+49 30 1234567', contactName: 'Jana Müller',
  iban: 'DE89 3704 0044 0532 0130 00', bic: 'COBADEFFXXX', bankName: 'Commerzbank',
  registerInfo: 'Amtsgericht Charlottenburg, HRB 123456 B · Geschäftsführung: Jana Müller',
}

export const line = (l: Partial<InvoiceLine> = {}): InvoiceLine => ({ description: 'Beratung', quantity: '1', unit: 'HUR', unitPrice: '100.00', vatRate: '19.00', ...l })

export function invoice(d: Partial<OutDraft> = {}, over: Partial<FinalInvoice> = {}): FinalInvoice {
  const draft: OutDraft = {
    customer: { name: 'Beispiel AG', street: 'Hauptstraße 5', postcode: '80331', city: 'München', country: 'DE', reference: 'PO-4711' },
    contactId: null, issueDate: '2026-12-22', serviceFrom: '2026-12-01', serviceTo: '2026-12-19', dueDate: '2027-01-05',
    treatment: 'standard', lines: [line()], language: 'de', ...d,
  }
  return { number: 'RE-2026-0042', kind: 'invoice', cancels: null, seller: SELLER, invoice: draft, totals: totalsOf(draft.lines), ...over }
}

const free = (l: Partial<InvoiceLine> = {}) => [line({ vatRate: '0.00', ...l })]
const FRENCH = { name: 'Dupont SARL', street: '3 rue de la Paix', postcode: '75002', city: 'Paris', country: 'FR', vatId: 'FR40303265045' }

/** One invoice per case the law treats differently. */
export const CASES: Record<string, FinalInvoice> = {
  standard: invoice({
    intro: 'Sehr geehrte Damen und Herren,\nvielen Dank für Ihren Auftrag. Wir berechnen Ihnen wie vereinbart:',
    note: 'Vielen Dank für die gute Zusammenarbeit.',
    lines: [
      line({ description: 'Konzept und Beratung\nWorkshops am 3. und 4. Dezember, Dokumentation der Ergebnisse', quantity: '12.5', unitPrice: '120.00' }),
      line({ description: 'Umsetzung Website', quantity: '6', unit: 'DAY', unitPrice: '880.00' }),
      line({ description: 'Fachbuch „Einfach gestalten“', quantity: '3', unit: 'C62', unitPrice: '28.9907', vatRate: '7.00' }),
      line({ description: 'Rabatt', quantity: '1', unit: 'LS', unitPrice: '-150.00' }),
    ],
  }),
  smallBusiness: invoice({ treatment: 'small_business', lines: free(), dueDate: null, serviceFrom: '2026-12-19' }, { seller: { ...SELLER, vatId: undefined, registerInfo: undefined } }),
  reverseCharge: invoice({ treatment: 'reverse_charge', lines: free(), customer: FRENCH, language: 'en' }),
  reverseChargeOutsideEu: invoice({ treatment: 'reverse_charge', lines: free(), language: 'en', customer: { name: 'Alpen AG', street: 'Bahnhofstrasse 1', postcode: '8001', city: 'Zürich', country: 'CH', taxNumber: 'CHE-123.456.788' } }),
  intraEuSupply: invoice({ treatment: 'intra_eu_supply', lines: free({ unit: 'KGM', quantity: '10' }), customer: FRENCH }),
  export: invoice({ treatment: 'export', lines: free({ unit: 'C62' }), customer: { name: 'Acme Inc.', street: '1 Main Street', postcode: '10001', city: 'New York', country: 'US' }, language: 'en' }),
  exempt: invoice({ treatment: 'exempt', lines: free(), exemptionNote: 'Steuerfrei nach § 4 Nr. 21 UStG.' }),
  cancellation: invoice({ lines: [line({ quantity: '-12.5', unitPrice: '120.00' }), line({ quantity: '-3', unit: 'C62', unitPrice: '28.9907', vatRate: '7.00' })], dueDate: null }, { number: 'RE-2026-0043', kind: 'cancellation', cancels: { number: 'RE-2026-0042', issueDate: '2026-12-22' } }),
  long: invoice({
    lines: Array.from({ length: 70 }, (_, i) => line({ description: `Position ${i + 1}: Wartung und Betreuung${i % 7 === 3 ? '\nmit ausführlicher Beschreibung der Leistung, die sich über mehrere Zeilen der Tabelle erstreckt' : ''}`, quantity: '1.25', unitPrice: '1234.5678' })),
  }),
}
