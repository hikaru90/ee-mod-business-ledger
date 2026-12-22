import type { OutDraft, UNITS } from '../../invoices/types'

type Lang = OutDraft['language']

/**
 * The words on a printed invoice. The invoice has its own language (the customer's), independent of
 * the reader's interface language, so these are not interface messages.
 */
const de = {
  invoice: 'Rechnung', cancellation: 'Stornorechnung',
  number: 'Rechnungsnummer', issued: 'Rechnungsdatum', service: 'Leistungsdatum', period: 'Leistungszeitraum', due: 'Fällig am',
  reference: 'Ihre Referenz', customerVatId: 'Ihre USt-IdNr.', customerTaxNumber: 'Ihre Steuernummer', cancels: 'Storno zu Rechnung', cancelsIssued: 'Rechnung vom',
  position: 'Pos.', description: 'Beschreibung', quantity: 'Menge', unitPrice: 'Einzelpreis', vat: 'USt.', amount: 'Netto (EUR)',
  net: 'Nettobetrag', gross: 'Gesamtbetrag', payment: 'Zahlung', holder: 'Kontoinhaber', bank: 'Bank', paymentReference: 'Verwendungszweck',
  vatId: 'USt-IdNr.', taxNumber: 'Steuernummer',
}
const en: typeof de = {
  invoice: 'Invoice', cancellation: 'Cancellation invoice',
  number: 'Invoice number', issued: 'Invoice date', service: 'Date of supply', period: 'Service period', due: 'Due date',
  reference: 'Your reference', customerVatId: 'Your VAT ID', customerTaxNumber: 'Your tax number', cancels: 'Cancels invoice', cancelsIssued: 'Invoice dated',
  position: 'No.', description: 'Description', quantity: 'Quantity', unitPrice: 'Unit price', vat: 'VAT', amount: 'Net (EUR)',
  net: 'Net amount', gross: 'Total', payment: 'Payment', holder: 'Account holder', bank: 'Bank', paymentReference: 'Payment reference',
  vatId: 'VAT ID', taxNumber: 'Tax number',
}
export const WORDS: Record<Lang, typeof de> = { de, en }

/** [for exactly one, otherwise] */
const UNIT_WORDS: Record<Lang, Record<(typeof UNITS)[number], [string, string]>> = {
  de: { HUR: ['Std.', 'Std.'], DAY: ['Tag', 'Tage'], MON: ['Monat', 'Monate'], C62: ['Stk.', 'Stk.'], LS: ['pauschal', 'pauschal'], KMT: ['km', 'km'], KGM: ['kg', 'kg'] },
  en: { HUR: ['hour', 'hours'], DAY: ['day', 'days'], MON: ['month', 'months'], C62: ['pc', 'pcs'], LS: ['flat rate', 'flat rate'], KMT: ['km', 'km'], KGM: ['kg', 'kg'] },
}

/** "-1234.50" → "−1.234,50" (de) or "−1,234.50" (en), with a true minus sign; keeps every decimal, drops none, never a float. */
export function printNumber(value: string, lang: Lang): string {
  const [, sign, whole, frac] = /^(-?)(\d+)(?:\.(\d+))?$/.exec(value)!
  const [group, point] = lang === 'de' ? ['.', ','] : [',', '.']
  return `${sign ? '−' : ''}${whole!.replace(/^0+(?=\d)/, '').replace(/\B(?=(\d{3})+$)/g, group)}${frac ? point + frac : ''}`
}

/** Without trailing zeros after the point: "2.5000" → "2,5". For quantities and rates. */
export const printShort = (value: string, lang: Lang) => printNumber(value.includes('.') ? value.replace(/\.?0+$/, '') : value, lang)

/** A unit price: at least two decimals, up to four when it has them. */
export function printPrice(value: string, lang: Lang): string {
  const [whole, frac = ''] = value.split('.')
  return printNumber(`${whole}.${frac.replace(/0+$/, '').padEnd(2, '0')}`, lang)
}

export const printMoney = (value: string, lang: Lang) => `${printNumber(value, lang)}\u00A0€`
export const printRate = (rate: string, lang: Lang) => `${printShort(rate, lang)}${lang === 'de' ? '\u00A0' : ''}%`
export function printQuantity(quantity: string, unit: (typeof UNITS)[number], lang: Lang): string {
  const n = printShort(quantity, lang)
  return `${n}\u00A0${UNIT_WORDS[lang][unit][n === '1' || n === '−1' ? 0 : 1]}`
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
export function printDay(day: string, lang: Lang): string {
  const [y, m, d] = day.split('-') as [string, string, string]
  return lang === 'de' ? `${d}.${m}.${y}` : `${Number(d)} ${MONTHS[Number(m) - 1]} ${y}`
}

export const vatLine = (rate: string, net: string, lang: Lang) =>
  lang === 'de' ? `zzgl. ${printRate(rate, lang)} USt. auf ${printMoney(net, lang)}` : `plus ${printRate(rate, lang)} VAT on ${printMoney(net, lang)}`

/** Payment terms when no due date is set (§ 271 BGB: due at once). */
export const paymentTermsText = (lang: Lang) => (lang === 'de' ? 'Sofort zahlbar ohne Abzug.' : 'Payable immediately without deduction.')

export function paymentText(gross: string, dueDate: string | null, account: boolean, lang: Lang): string {
  const sum = printMoney(gross, lang)
  if (!dueDate) return paymentTermsText(lang)
  const day = printDay(dueDate, lang)
  if (lang === 'de') return account ? `Bitte überweisen Sie ${sum} bis zum ${day} auf dieses Konto:` : `Bitte zahlen Sie ${sum} bis zum ${day}.`
  return account ? `Please transfer ${sum} by ${day} to this account:` : `Please pay ${sum} by ${day}.`
}

export const cancellationText = (number: string, day: string, lang: Lang) =>
  lang === 'de' ? `Hiermit stornieren wir die Rechnung ${number} vom ${printDay(day, lang)} vollständig.` : `This document cancels invoice ${number} of ${printDay(day, lang)} in full.`

export const pageText = (page: number, pages: number, lang: Lang) => (lang === 'de' ? `Seite ${page} von ${pages}` : `Page ${page} of ${pages}`)
