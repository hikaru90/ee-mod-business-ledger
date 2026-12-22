import { toCents, vatOf } from '../../invoices/money'
import type { InDraft } from '../../invoices/types'

export type TotalsProblem = 'gross_mismatch' | 'vat_mismatch'

/**
 * Whether a received invoice's amounts add up: net + tax = gross exactly, and tax = net × rate within
 * one cent per invoice line, because a supplier may round on each line. Without a line count the
 * tolerance is one cent per rate.
 */
export function checkTotals(record: Pick<InDraft, 'amounts'>, lineCount = 1): TotalsProblem[] {
  const tolerance = BigInt(Math.max(1, lineCount))
  const found = new Set<TotalsProblem>()
  for (const a of record.amounts) {
    const [net, tax] = [toCents(a.net), toCents(a.tax)]
    if (net + tax !== toCents(a.gross)) found.add('gross_mismatch')
    const off = tax - vatOf(net, a.rate)
    if (off > tolerance || off < -tolerance) found.add('vat_mismatch')
  }
  return [...found]
}
