import { describe, expect, it } from 'vitest'
import { checkTotals } from './totals'

const amounts = (...a: [string, string, string, string][]) => ({ amounts: a.map(([rate, net, tax, gross]) => ({ rate, net, tax, gross })) })

describe('checkTotals', () => {
  it('accepts amounts that add up', () => {
    expect(checkTotals(amounts(['19.00', '100.00', '19.00', '119.00'], ['7.00', '-20.00', '-1.40', '-21.40']))).toEqual([])
  })
  it('finds a gross that is not net + tax', () => {
    expect(checkTotals(amounts(['19.00', '100.00', '19.00', '119.01']))).toEqual(['gross_mismatch'])
  })
  it('allows one cent of VAT per line, no more', () => {
    expect(checkTotals(amounts(['19.00', '100.00', '19.01', '119.01']))).toEqual([])
    expect(checkTotals(amounts(['19.00', '100.00', '19.02', '119.02']))).toEqual(['vat_mismatch'])
    expect(checkTotals(amounts(['19.00', '100.00', '19.02', '119.02']), 2)).toEqual([])
  })
})
