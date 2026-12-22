import type { InDraft, InvoiceSettings, OutDraft } from './types'
import { describe, expect, it } from 'vitest'
import { blocks, checkIn, checkOut, vatIdFormOk } from './checks'
import { fromCents, totalsOf } from './money'

const TODAY = '2026-12-22'
const address = { street: 'Weg 1', postcode: '10115', city: 'Berlin', country: 'DE' }
const settings: InvoiceSettings = { seller: { name: 'Muster GmbH', ...address, vatId: 'DE123456789', iban: 'DE02120300000000202051' }, smallBusiness: false, numberPrefix: 'RE-', paymentDays: 14 }
const out = (over: Partial<OutDraft> = {}): OutDraft => ({
  customer: { name: 'Kunde AG', ...address }, contactId: null, issueDate: TODAY, serviceFrom: TODAY, serviceTo: TODAY, dueDate: null, treatment: 'standard', language: 'de',
  lines: [{ description: 'Beratung', quantity: '10', unit: 'HUR', unitPrice: '100.00', vatRate: '19.00' }], ...over,
})
const codes = (f: { code: string }[]) => f.map((x) => x.code)
const zero = [{ description: 'Beratung', quantity: '10', unit: 'HUR' as const, unitPrice: '100.00', vatRate: '0.00' }]

describe('totals', () => {
  it('computes VAT once per rate, rounded half away from zero', () => {
    const t = totalsOf([
      { quantity: '3', unitPrice: '0.335', vatRate: '19.00' }, // 1.005 → 1.01
      { quantity: '1', unitPrice: '99.99', vatRate: '7' },
      { quantity: '1.5', unitPrice: '10.00', vatRate: '19.0' },
    ])
    expect(t.byRate).toEqual([
      { rate: '19.00', net: '16.01', tax: '3.04', gross: '19.05' },
      { rate: '7.00', net: '99.99', tax: '7.00', gross: '106.99' },
    ])
    expect(t.gross).toBe('126.04')
  })
  it('keeps the sign and refuses what is no decimal', () => {
    expect(fromCents(-5n)).toBe('-0.05')
    expect(() => totalsOf([{ quantity: '1e3', unitPrice: '1', vatRate: '19' }])).toThrow(/not a decimal/)
  })
})

describe('an invoice we send', () => {
  it('passes when it carries everything the law asks', () => expect(checkOut(out(), settings, TODAY)).toEqual([]))
  it('blocks a small business that shows VAT, and names the rule', () => {
    const f = checkOut(out(), { ...settings, smallBusiness: true }, TODAY)
    expect(f).toContainEqual(expect.objectContaining({ code: 'small_business_charges_vat', level: 'block', law: ['small_business', 'wrong_vat'] }))
  })
  it('blocks VAT on a treatment without VAT, and VAT-free lines on a normal one', () => {
    expect(codes(checkOut(out({ treatment: 'reverse_charge' }), settings, TODAY))).toContain('vat_not_allowed')
    expect(codes(checkOut(out({ lines: zero }), settings, TODAY))).toContain('standard_without_vat')
  })
  it('asks for both VAT ids on an EU supply', () => {
    const f = checkOut(out({ treatment: 'intra_eu_supply', lines: zero, customer: { name: 'SARL', ...address, country: 'FR' } }), { ...settings, seller: { ...settings.seller!, vatId: undefined, taxNumber: '1' } }, TODAY)
    expect(codes(f)).toEqual(expect.arrayContaining(['seller_vat_id_missing', 'customer_vat_id_missing']))
  })
  it('lets the customer’s address go up to 250 euros gross, not above', () => {
    const customer = { name: 'Bar', street: '', postcode: '', city: '', country: 'DE' }
    const line = (unitPrice: string) => [{ description: 'x', quantity: '1', unit: 'C62' as const, unitPrice, vatRate: '19.00' }]
    expect(blocks(checkOut(out({ customer, lines: line('210.08') }), settings, TODAY))).toBe(false)
    expect(codes(checkOut(out({ customer, lines: line('210.09') }), settings, TODAY))).toContain('customer_address_missing')
  })
  it('checks the form of VAT ids', () => {
    expect([vatIdFormOk('DE123456789'), vatIdFormOk('DE12345678'), vatIdFormOk('ATU12345678'), vatIdFormOk('hello')]).toEqual([true, false, true, false])
  })
})

describe('an invoice we received', () => {
  const rec = (over: Partial<InDraft> = {}): InDraft => ({
    supplier: { name: 'Host GmbH', ...address, vatId: 'DE111111111' }, contactId: null, number: 'H-1', issueDate: TODAY, serviceFrom: null, serviceTo: null, dueDate: null, currency: 'EUR',
    amounts: [{ rate: '19.00', net: '1000.00', tax: '190.00', gross: '1190.00' }], treatment: 'domestic_vat', category: 'software', ...over,
  })
  const ctx = { today: TODAY, duplicateOf: null, eInvoice: true, readProblems: [] }
  it('passes when complete', () => expect(checkIn(rec(), ctx)).toEqual([]))
  it('cannot be recorded before a person chose what it was for and how VAT applies', () => {
    expect(codes(checkIn(rec({ treatment: null, category: null }), ctx).filter((f) => f.level === 'block'))).toEqual(['treatment_missing', 'category_missing'])
  })
  it('blocks amounts that do not add up and flags VAT that does not fit its rate', () => {
    expect(codes(checkIn(rec({ amounts: [{ rate: '19.00', net: '1000.00', tax: '190.00', gross: '1200.00' }] }), ctx))).toContain('amounts_do_not_add_up')
    expect(codes(checkIn(rec({ amounts: [{ rate: '19.00', net: '1000.00', tax: '70.00', gross: '1070.00' }] }), ctx))).toContain('vat_does_not_match_rate')
  })
  it('says when we owe the VAT and when VAT is shown that nobody owes', () => {
    expect(codes(checkIn(rec({ treatment: 'reverse_charge' }), ctx))).toEqual(expect.arrayContaining(['you_owe_the_vat', 'vat_shown_but_not_owed']))
  })
  it('points at a possible duplicate', () => expect(codes(checkIn(rec(), { ...ctx, duplicateOf: 'H-1' }))).toContain('possible_duplicate'))
})
