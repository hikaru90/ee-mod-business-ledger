import type { PdfField } from './decision-kinds'
import { LAW_VALUES } from '../invoices/law'
import { divRound, fromCents, toCents, vatOf } from '../invoices/money'
import type { InDraft } from '../invoices/types'

/**
 * What in a PDF's text could be an amount, a date or an invoice number, by its form alone. Which one
 * is the total or the issue date is a question of meaning: Clef answers it (decision-kinds.ts
 * invoiceField) from exactly these candidates, so nothing that is not printed on the invoice can be
 * proposed.
 */
export type Candidate = { value: string; line: string }

const MAX = 40
const AMOUNT = /(?<![\d.,])(\d{1,3}(?:[. ]\d{3})+,\d{2}|\d{1,3}(?:,\d{3})+\.\d{2}|\d{1,9}[.,]\d{2})(?![\d]|[.,]\d)/g
const DATE_DE = /(?<!\d)(\d{1,2})\.(\d{1,2})\.(\d{4}|\d{2})(?!\d)/g
const DATE_ISO = /(?<!\d)(\d{4})-(\d{2})-(\d{2})(?!\d)/g
const MONTHS = ['januar', 'februar', 'märz', 'april', 'mai', 'juni', 'juli', 'august', 'september', 'oktober', 'november', 'dezember']
const MONTHS_EN = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december']
const DATE_WORD = /(?<!\d)(\d{1,2})\.?\s+(\p{L}+)\.?,?\s+(\d{4})/gu
const DATE_WORD_EN = /(\p{L}+)\.?\s+(\d{1,2}),?\s+(\d{4})/gu
const TOKEN = /[A-Za-z0-9][A-Za-z0-9/_.-]{2,39}/g

/** "1.190,00", "1,190.00", "1190.00" → "1190.00". */
export function parseAmount(raw: string): string {
  const s = raw.replace(/ /g, '')
  const decimal = s.at(-3)
  return `${s.slice(0, -3).replace(/[.,]/g, '')}${decimal ? '.' : ''}${s.slice(-2)}`
}

function isoDay(y: number, m: number, d: number): string | null {
  const t = new Date(Date.UTC(y, m - 1, d))
  return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? t.toISOString().slice(0, 10) : null
}

function monthOf(word: string): number {
  const w = word.toLowerCase()
  if (w.length < 3) return 0
  const at = (names: string[]) => names.findIndex((n) => n === w || (w.length <= 4 && n.startsWith(w)))
  return Math.max(at(MONTHS), at(MONTHS_EN)) + 1
}

function collect(text: string, find: (line: string) => string[]): Candidate[] {
  const seen = new Map<string, Candidate>()
  for (const raw of text.split('\n')) {
    const whole = raw.replace(/\s+/g, ' ').trim()
    if (!whole) continue
    // Invoice rows are short; a paragraph longer than this is prose, cut so one candidate stays readable.
    const line = whole.slice(0, 240)
    for (const value of find(line)) {
      const had = seen.get(value)
      // The same total often stands in several lines: keep every line, they say what it is.
      if (had) had.line = `${had.line} | ${line.slice(0, 120)}`.slice(0, 360)
      else if (seen.size < MAX) seen.set(value, { value, line })
    }
  }
  return [...seen.values()]
}

export const amountCandidates = (text: string) => collect(text, (l) => [...l.matchAll(AMOUNT)].map((m) => parseAmount(m[1]!)))

export const dateCandidates = (text: string) =>
  collect(text, (l) => {
    const days: (string | null)[] = []
    for (const m of l.matchAll(DATE_DE)) days.push(isoDay(m[3]!.length === 2 ? 2000 + Number(m[3]) : Number(m[3]), Number(m[2]), Number(m[1])))
    for (const m of l.matchAll(DATE_ISO)) days.push(isoDay(Number(m[1]), Number(m[2]), Number(m[3])))
    for (const m of l.matchAll(DATE_WORD)) if (monthOf(m[2]!)) days.push(isoDay(Number(m[3]), monthOf(m[2]!), Number(m[1])))
    for (const m of l.matchAll(DATE_WORD_EN)) if (monthOf(m[1]!)) days.push(isoDay(Number(m[3]), monthOf(m[1]!), Number(m[2])))
    return days.filter((d): d is string => d !== null)
  })

/** Tokens with a digit that are neither an amount nor a date: invoice, customer and order numbers. */
export const numberCandidates = (text: string) =>
  collect(text, (l) => {
    const rest = l.replace(AMOUNT, ' ').replace(DATE_DE, ' ').replace(DATE_ISO, ' ')
    return [...rest.matchAll(TOKEN)].map((m) => m[0].replace(/[.\-_/]+$/, '')).filter((t) => /\d/.test(t) && t.length >= 3)
  })

/** Short lines with letters from the first part of the document: letterheads carry the supplier. */
export const nameCandidates = (text: string) =>
  // Three spaces are a gap on the page (pdf-lines.ts): two columns are two names.
  collect(text.split(/\n| {3}/).slice(0, 60).join('\n'), (l) => (/\p{L}{2}/u.test(l) && l.length <= 90 ? [l] : []))

/** VAT ids printed on the document, by their form; ours left out. */
export function vatIdsIn(text: string, own: string | undefined): string[] {
  const mine = own?.replace(/\s/g, '')
  const found = [...text.matchAll(/\b(DE ?\d{3} ?\d{3} ?\d{3}|ATU ?\d{8}|(?:BE|BG|CY|CZ|DK|EE|EL|ES|FI|FR|HR|HU|IE|IT|LT|LU|LV|MT|NL|PL|PT|RO|SE|SI|SK|EU) ?[0-9A-Z]{8,12})\b/g)].map((m) => m[0].replace(/ /g, ''))
  return [...new Set(found)].filter((v) => /\d{5}/.test(v.replace(/[A-Z]/g, '')) && v !== mine)
}

export const FIELD_QUESTIONS: Record<PdfField, string> = {
  supplier: 'Which piece names the company or person who issued this invoice and gets the money?',
  number: 'Which piece is the invoice number (Rechnungsnummer), not a customer, order, tax or phone number?',
  issue_date: 'Which date is the date the invoice was issued (Rechnungsdatum)?',
  due_date: 'By which date must the invoice be paid?',
  gross: 'Which amount is the invoice’s total including VAT, the amount to pay?',
  tax: 'Which amount is the total VAT (Umsatzsteuer, MwSt.) on this invoice?',
}

export const CANDIDATES: Record<PdfField, (text: string) => Candidate[]> = {
  supplier: nameCandidates,
  number: numberCandidates,
  issue_date: dateCandidates,
  due_date: dateCandidates,
  gross: amountCandidates,
  tax: amountCandidates,
}

/**
 * The amounts per rate from the total and the VAT, only when exactly one German rate explains them
 * to the cent. Several rates, or a pair that does not fit, gives nothing: the person types it.
 */
export function amountsFrom(gross: string | null, tax: string | null): InDraft['amounts'] {
  if (!gross) return []
  const g = toCents(gross)
  if (tax === null) return []
  const t = toCents(tax)
  if (t === 0n) return [{ rate: '0.00', net: gross, tax: '0.00', gross }]
  for (const rate of LAW_VALUES.vatRates.values) {
    const net = g - t
    const byGross = g - divRound(g * 10_000n, 10_000n + BigInt(rate.replace('.', '')))
    const near = (a: bigint, b: bigint) => (a > b ? a - b : b - a) <= 2n
    if (net > 0n && (near(vatOf(net, rate), t) || near(byGross, t))) return [{ rate, net: fromCents(net), tax: fromCents(t), gross: fromCents(g) }]
  }
  return []
}
