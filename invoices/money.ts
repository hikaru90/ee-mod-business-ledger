/**
 * Invoice arithmetic in whole cents (BigInt inside, never floats). Amounts cross every boundary as
 * decimal strings ("1190.00"). Client-safe: the editor's live totals and the server use this file.
 *
 * VAT is computed once per rate on that rate's net sum (EN 16931 BR-CO-17), not per line, so the
 * PDF, the XML and the list can never differ by a rounding cent.
 */
const DEC = /^(-?)(\d{1,12})(?:\.(\d{1,4}))?$/

/** A decimal string as an integer with `scale` decimals; throws on anything else. */
export function toScaled(value: string, scale: number): bigint {
  const m = DEC.exec(value)
  if (!m) throw new Error(`"${value}" is not a decimal number`)
  const frac = m[3] ?? ''
  if (frac.length > scale && /[1-9]/.test(frac.slice(scale))) throw new Error(`"${value}" has more than ${scale} decimals`)
  const n = BigInt(m[2] + frac.slice(0, scale).padEnd(scale, '0'))
  return m[1] ? -n : n
}

export const toCents = (amount: string): bigint => toScaled(amount, 2)

export function fromCents(cents: bigint): string {
  const s = (cents < 0n ? -cents : cents).toString().padStart(3, '0')
  return `${cents < 0n ? '-' : ''}${s.slice(0, -2)}.${s.slice(-2)}`
}

/** Division rounded half away from zero (kaufmännisch). */
export function divRound(n: bigint, d: bigint): bigint {
  if (d <= 0n) throw new Error('divRound needs a positive divisor')
  const abs = n < 0n ? -n : n
  const q = (abs * 2n + d) / (d * 2n)
  return n < 0n ? -q : q
}

export type LineAmount = { quantity: string; unitPrice: string; vatRate: string }
export type RateTotal = { rate: string; net: string; tax: string; gross: string }
export type Totals = { net: string; tax: string; gross: string; byRate: RateTotal[] }

/** quantity (≤ 4 decimals) × net unit price (≤ 4 decimals), rounded to the cent. */
export const lineNet = (l: Pick<LineAmount, 'quantity' | 'unitPrice'>): bigint =>
  divRound(toScaled(l.quantity, 4) * toScaled(l.unitPrice, 4), 1_000_000n)

export const vatOf = (net: bigint, rate: string): bigint => divRound(net * toScaled(rate, 2), 10_000n)

export function totalsOf(lines: readonly LineAmount[]): Totals {
  const nets = new Map<string, bigint>()
  for (const l of lines) {
    const rate = fromCents(toScaled(l.vatRate, 2))
    nets.set(rate, (nets.get(rate) ?? 0n) + lineNet(l))
  }
  let net = 0n
  let tax = 0n
  const byRate = [...nets]
    .sort(([a], [b]) => Number(b) - Number(a))
    .map(([rate, n]) => {
      const t = vatOf(n, rate)
      net += n
      tax += t
      return { rate, net: fromCents(n), tax: fromCents(t), gross: fromCents(n + t) }
    })
  return { net: fromCents(net), tax: fromCents(tax), gross: fromCents(net + tax), byRate }
}
