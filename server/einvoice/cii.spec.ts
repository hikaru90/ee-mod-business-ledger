import { describe, expect, it } from 'vitest'
import { totalsOf } from '../../invoices/money'
import { buildCii } from './cii'
import { EInvoiceError } from './errors'
import { CASES, invoice, line, SELLER } from './fixtures'
import { parseXml } from './xml'

/** Texts of every element with this local name, in document order. */
const all = (xml: string, name: string) => [...parseXml(xml).getElementsByTagNameNS('*', name)].map((e) => e.textContent)
const header = (xml: string) => xml.slice(xml.indexOf('<ram:ApplicableHeaderTradeSettlement>'))
const codeOf = (f: () => unknown) => {
  try { f() } catch (e) { return e instanceof EInvoiceError ? e.code : e }
  return 'no error'
}

describe('buildCii', () => {
  it('names the EN 16931 profile and type 380', () => {
    const xml = buildCii(CASES.standard!)
    expect(all(xml, 'GuidelineSpecifiedDocumentContextParameter')[0]?.trim()).toBe('urn:cen.eu:en16931:2017')
    expect(xml).toContain('<ram:TypeCode>380</ram:TypeCode>')
    expect(xml).toContain('<udt:DateTimeString format="102">20261222</udt:DateTimeString>')
  })

  it('states totals per rate to the cent, from the same arithmetic as the page', () => {
    // 1500.00 + 5280.00 − 150.00 at 19 %, 3 × 28.9907 = 86.97 at 7 %
    const xml = header(buildCii(CASES.standard!))
    expect(all(`<x xmlns:ram="r" xmlns:udt="u" xmlns:rsm="s">${xml.split('</rsm:SupplyChain')[0]}</x>`, 'BasisAmount')).toEqual(['6630.00', '86.97'])
    expect(xml).toContain('<ram:CalculatedAmount>1259.70</ram:CalculatedAmount>')
    expect(xml).toContain('<ram:CalculatedAmount>6.09</ram:CalculatedAmount>')
    expect(xml).toContain('<ram:LineTotalAmount>6716.97</ram:LineTotalAmount>')
    expect(xml).toContain('<ram:TaxTotalAmount currencyID="EUR">1265.79</ram:TaxTotalAmount>')
    expect(xml).toContain('<ram:DuePayableAmount>7982.76</ram:DuePayableAmount>')
  })

  it('computes VAT once per rate, not per line', () => {
    // 3 × 0.03 at 19 %: per line 0.01 each = 0.03; on the sum 0.09 → 0.02
    const xml = buildCii(invoice({ lines: Array.from({ length: 3 }, () => line({ unitPrice: '0.03' })) }))
    expect(xml).toContain('<ram:TaxTotalAmount currencyID="EUR">0.02</ram:TaxTotalAmount>')
  })

  it('moves the minus of a discount from the price to the quantity (BR-27)', () => {
    const xml = buildCii(CASES.standard!)
    expect(all(xml, 'ChargeAmount')).toEqual(['120.00', '880.00', '28.9907', '150.00'])
    expect(all(xml, 'BilledQuantity').at(-1)).toBe('-1')
    expect(xml).toContain('<ram:LineTotalAmount>-150.00</ram:LineTotalAmount>')
  })

  it.each([
    ['standard', 'S', null, null],
    ['smallBusiness', 'E', 'Gemäß § 19 UStG steuerfrei (Kleinunternehmer).', null],
    ['reverseCharge', 'AE', 'Steuerschuldnerschaft des Leistungsempfängers', 'VATEX-EU-AE'],
    ['intraEuSupply', 'K', 'Steuerfreie innergemeinschaftliche Lieferung (§ 4 Nr. 1 Buchst. b, § 6a UStG).', 'VATEX-EU-IC'],
    ['export', 'G', 'Steuerfreie Ausfuhrlieferung (§ 4 Nr. 1 Buchst. a, § 6 UStG).', 'VATEX-EU-G'],
    ['exempt', 'E', 'Steuerfrei nach § 4 Nr. 21 UStG.', null],
  ])('%s is category %s', (name, category, reason, code) => {
    const xml = buildCii(CASES[name]!)
    expect(new Set(all(xml, 'CategoryCode'))).toEqual(new Set([category]))
    expect(all(xml, 'ExemptionReason')).toEqual(reason ? [reason] : [])
    expect(all(xml, 'ExemptionReasonCode')).toEqual(code ? [code] : [])
  })

  it('carries tax number, VAT id, account, due date, period and buyer reference', () => {
    const xml = buildCii(CASES.standard!)
    expect(xml).toContain('<ram:ID schemeID="FC">37/123/45678</ram:ID>')
    expect(xml).toContain('<ram:ID schemeID="VA">DE123456789</ram:ID>')
    expect(xml).toContain('<ram:IBANID>DE89370400440532013000</ram:IBANID>')
    expect(xml).toContain('<ram:BICID>COBADEFFXXX</ram:BICID>')
    expect(xml).toContain('<ram:BuyerReference>PO-4711</ram:BuyerReference>')
    expect(all(xml, 'DueDateDateTime')[0]?.trim()).toBe('20270105')
    expect(all(xml, 'BillingSpecifiedPeriod')[0]?.replace(/\s+/g, ' ').trim()).toBe('20261201 20261219')
    expect(all(xml, 'ActualDeliverySupplyChainEvent')[0]?.trim()).toBe('20261219')
    expect(xml).toContain('Müller &amp; Söhne')
  })

  it('states a single day of supply as the delivery date, and terms when no due date is set', () => {
    const xml = buildCii(CASES.smallBusiness!)
    expect(all(xml, 'ActualDeliverySupplyChainEvent')[0]?.trim()).toBe('20261219')
    expect(xml).not.toContain('BillingSpecifiedPeriod')
    expect(all(xml, 'SpecifiedTradePaymentTerms')[0]?.trim()).toBe('Sofort zahlbar ohne Abzug.')
  })

  it('writes a cancellation as 384 with minus amounts and the cancelled invoice', () => {
    const xml = buildCii(CASES.cancellation!)
    expect(xml).toContain('<ram:TypeCode>384</ram:TypeCode>')
    expect(all(xml, 'InvoiceReferencedDocument')[0]?.replace(/\s+/g, ' ').trim()).toBe('RE-2026-0042 20261222')
    expect(all(xml, 'GrandTotalAmount')[0]).toMatch(/^-/)
    expect(xml).not.toContain('SpecifiedTradePaymentTerms')
    expect(xml).not.toContain('IBANID')
  })

  it('refuses what may not go out', () => {
    const positive = [line({ vatRate: '0.00' })]
    expect(codeOf(() => buildCii(invoice({}, { totals: { ...totalsOf([line()]), gross: '119.01' } })))).toBe('totals_mismatch')
    expect(codeOf(() => buildCii(invoice({ lines: [] })))).toBe('no_lines')
    expect(codeOf(() => buildCii(invoice({}, { seller: { ...SELLER, street: '' } })))).toBe('seller_address_missing')
    expect(codeOf(() => buildCii(invoice({}, { seller: { ...SELLER, vatId: undefined, taxNumber: undefined } })))).toBe('seller_tax_id_missing')
    expect(codeOf(() => buildCii(invoice({ treatment: 'small_business' })))).toBe('vat_not_allowed')
    expect(codeOf(() => buildCii(invoice({ lines: positive })))).toBe('vat_rate_missing')
    expect(codeOf(() => buildCii(invoice({ treatment: 'exempt', lines: positive })))).toBe('exemption_note_missing')
    expect(codeOf(() => buildCii(invoice({ treatment: 'reverse_charge', lines: positive })))).toBe('customer_id_missing')
    expect(codeOf(() => buildCii(invoice({ treatment: 'intra_eu_supply', lines: positive })))).toBe('customer_vat_id_missing')
    expect(codeOf(() => buildCii(invoice({ treatment: 'export', lines: positive }, { seller: { ...SELLER, vatId: undefined } })))).toBe('seller_vat_id_missing')
    expect(codeOf(() => buildCii(invoice({ serviceFrom: '2026-12-20' })))).toBe('service_period_reversed')
    expect(codeOf(() => buildCii(invoice({}, { kind: 'cancellation' })))).toBe('cancelled_invoice_missing')
    expect(codeOf(() => buildCii(invoice({}, { kind: 'cancellation', cancels: { number: 'RE-1', issueDate: '2026-01-01' } })))).toBe('cancellation_not_negative')
    expect(codeOf(() => buildCii(invoice({ note: 'a\u0000b' })))).toBe('illegal_character')
  })
})
