import { describe, expect, it } from 'vitest'
import { typedDecimal } from './input'

describe('typed numbers', () => {
  it.each([
    ['1.234,50', 'de', '1234.50'], ['1,234.50', 'de', '1234.50'], ['1234.5', 'de', '1234.50'], ['1234,5', 'en', '1234.50'], ['1.234', 'de', '1234.00'], ['1.234', 'en', null],
    ['1,234', 'en', '1234.00'], ['1.234.567', 'de', '1234567.00'], ['1.234.567,8', 'de', '1234567.80'], ['−5,00 €', 'de', '-5.00'], ['0', 'de', '0.00'], ['-0', 'de', '0.00'], ['007', 'de', '7.00'],
    ['', 'de', null], ['abc', 'de', null], ['12,34,5', 'de', null], ['1,2.3,4', 'de', null], ['12.34,5', 'de', null], ['1,999', 'de', null],
  ])('%s in %s', (raw, locale, want) => expect(typedDecimal(raw, locale, 2)).toBe(want))
  it('keeps up to four decimals where asked, without padding', () => {
    expect(typedDecimal('28,9907', 'de', 4, 2)).toBe('28.9907')
    expect(typedDecimal('10', 'de', 4, 0)).toBe('10')
    expect(typedDecimal('2,5', 'de', 4, 0)).toBe('2.5')
  })
})
