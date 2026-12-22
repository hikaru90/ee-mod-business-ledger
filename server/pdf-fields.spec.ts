import { describe, expect, it } from 'vitest'
import { amountCandidates, amountsFrom, dateCandidates, numberCandidates, parseAmount } from './pdf-fields'

const TEXT = `Hetzner Online GmbH
Rechnungsnummer: R0012345678   Kundennummer K1234567
Rechnungsdatum: 03.12.2026
Zahlbar bis 17. Dezember 2026
Server CX22  1  1.000,00 €
USt. 19 %  190,00 €
Gesamtbetrag 1.190,00 €`

describe('what a PDF’s text could mean, by form alone', () => {
  it('reads German and English amounts', () => {
    expect(['1.190,00', '1,190.00', '1190.00', '12,50'].map(parseAmount)).toEqual(['1190.00', '1190.00', '1190.00', '12.50'])
    expect(amountCandidates(TEXT).map((c) => c.value)).toEqual(['1000.00', '190.00', '1190.00'])
  })
  it('keeps the line each candidate stands in', () => expect(amountCandidates(TEXT)[2]!.line).toBe('Gesamtbetrag 1.190,00 €'))
  it('reads dates in digits and words, never an impossible one', () => {
    expect(dateCandidates(TEXT).map((c) => c.value)).toEqual(['2026-12-03', '2026-12-17'])
    expect(dateCandidates('December 5, 2026 and 31.02.2026').map((c) => c.value)).toEqual(['2026-12-05'])
  })
  it('lists numbers without amounts and dates', () => {
    const v = numberCandidates(TEXT).map((c) => c.value)
    expect(v).toEqual(expect.arrayContaining(['R0012345678', 'K1234567']))
    expect(v).not.toContain('1190.00')
  })
})

describe('amounts from total and VAT', () => {
  it('finds the one rate that fits', () => {
    expect(amountsFrom('1190.00', '190.00')).toEqual([{ rate: '19.00', net: '1000.00', tax: '190.00', gross: '1190.00' }])
    expect(amountsFrom('107.00', '7.00')[0]?.rate).toBe('7.00')
  })
  it('gives nothing when no single rate explains it', () => {
    expect(amountsFrom('1190.00', '120.00')).toEqual([])
    expect(amountsFrom('1190.00', null)).toEqual([])
  })
})
