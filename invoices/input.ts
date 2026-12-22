/**
 * What a person types as a number, as the decimal string the invoices use: "1.234,50", "1,234.50",
 * "1234.5" → "1234.50". A lone separator before exactly three digits means what it means in the
 * reader's language ("1.234" is 1234 in German). null = not a number we can be sure about.
 */
export function typedDecimal(raw: string, locale: string, decimals: number, pad = decimals): string | null {
  const s = raw.replace(/[\s\u00A0€%']/g, '').replace(/^\u2212/, '-')
  if (!/^-?\d[\d.,]*$/.test(s)) return null
  const sign = s.startsWith('-') ? '-' : ''
  const body = sign ? s.slice(1) : s
  const group = locale.startsWith('de') ? '.' : ','
  const last = Math.max(body.lastIndexOf('.'), body.lastIndexOf(','))
  let whole = body
  let frac = ''
  if (last >= 0) {
    const sep = body[last]!
    const both = body.includes('.') && body.includes(',')
    const several = body.split(sep).length > 2
    const grouped = !both && sep === group && body.length - last === 4
    if (several || grouped) {
      if (both) return null
      whole = body
    } else {
      whole = body.slice(0, last)
      frac = body.slice(last + 1)
    }
  }
  const groups = whole.split(/[.,]/)
  // Thousands stand in threes: "12,34,5" is a typo, not a number.
  if (groups.length > 1 && (!groups.slice(1).every((g) => g.length === 3) || groups[0]!.length > 3 || !groups[0])) return null
  const digits = groups.join('').replace(/^0+(?=\d)/, '')
  if (!digits || digits.length > 12) return null
  const cut = frac.replace(/0+$/, '')
  if (cut.length > decimals) return null
  const shown = cut.padEnd(pad, '0')
  const zero = !/[1-9]/.test(digits + cut)
  return `${sign && !zero ? '-' : ''}${digits}${shown ? `.${shown}` : ''}`
}

/** A stored decimal as a person writes it in their language, without thousands. */
export const shownDecimal = (value: string, locale: string) => (locale.startsWith('de') ? value.replace('.', ',') : value)
