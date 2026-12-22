import type { OutDraft, OutTreatment } from '../../invoices/types'
import { EInvoiceError } from './errors'

/** UNTDID 5305 category per treatment, and the VATEX code where the EU list has one. */
export const VAT_CATEGORY = {
  standard: { category: 'S', code: null },
  // § 19 UStG has no VATEX code of its own; EN 16931 BR-E-10 accepts the reason as text.
  small_business: { category: 'E', code: null },
  reverse_charge: { category: 'AE', code: 'VATEX-EU-AE' },
  intra_eu_supply: { category: 'K', code: 'VATEX-EU-IC' },
  export: { category: 'G', code: 'VATEX-EU-G' },
  exempt: { category: 'E', code: null },
} as const satisfies Record<OutTreatment, { category: string; code: string | null }>

/** The statutory wording; it stands in the XML and on the page, in both languages of the PDF. */
const NOTE_DE = {
  small_business: 'Gemäß § 19 UStG steuerfrei (Kleinunternehmer).', // § 34a Satz 1 Nr. 5 UStDV
  reverse_charge: 'Steuerschuldnerschaft des Leistungsempfängers', // § 14a Abs. 5 UStG: exactly these words
  intra_eu_supply: 'Steuerfreie innergemeinschaftliche Lieferung (§ 4 Nr. 1 Buchst. b, § 6a UStG).',
  export: 'Steuerfreie Ausfuhrlieferung (§ 4 Nr. 1 Buchst. a, § 6 UStG).',
} as const

/** Added below the German wording on an English invoice. */
const NOTE_EN = {
  small_business: 'VAT exempt under the German small business scheme (section 19 UStG).',
  reverse_charge: 'Reverse charge: the recipient of the service is liable for the VAT.',
  intra_eu_supply: 'VAT-exempt intra-Community supply.',
  export: 'VAT-exempt export delivery.',
} as const

/** Why no VAT is charged; null for a standard invoice. */
export function exemptionReason(d: Pick<OutDraft, 'treatment' | 'exemptionNote'>): string | null {
  if (d.treatment === 'standard') return null
  if (d.treatment !== 'exempt') return NOTE_DE[d.treatment]
  if (!d.exemptionNote) throw new EInvoiceError('exemption_note_missing', 'an exempt invoice names its exemption')
  return d.exemptionNote
}

/** The lines printed under the totals. */
export function printedVatNotes(d: Pick<OutDraft, 'treatment' | 'exemptionNote' | 'language'>): string[] {
  const reason = exemptionReason(d)
  if (reason === null) return []
  if (d.language === 'en' && d.treatment !== 'standard' && d.treatment !== 'exempt') return [reason, NOTE_EN[d.treatment]]
  return [reason]
}
