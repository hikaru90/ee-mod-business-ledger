import { uiLocale } from 'eigen-sdk/official/ui'
import { m } from '../ui/words'

/**
 * The archive's words for people (Business ledger › Archive): retention classes, document types,
 * hold reasons and dates in the reader's language. Pure lookups by the closed sets the service
 * defines (src/lib/server/archive/types.ts), nothing decided from text.
 */

const CLASS: Record<string, () => string> = {
  voucher: () => m.archive_class_voucher(),
  business_letter: () => m.archive_class_business_letter(),
  books: () => m.archive_class_books(),
  tax_other: () => m.archive_class_tax_other(),
}
const CLASS_HINT: Record<string, () => string> = {
  voucher: () => m.archive_class_voucher_hint(),
  business_letter: () => m.archive_class_business_letter_hint(),
  books: () => m.archive_class_books_hint(),
  tax_other: () => m.archive_class_tax_other_hint(),
}

const DOC_TYPE: Record<string, () => string> = {
  invoice_in: () => m.archive_doctype_invoice_in(),
  invoice_out: () => m.archive_doctype_invoice_out(),
  credit_note: () => m.archive_doctype_credit_note(),
  receipt: () => m.archive_doctype_receipt(),
  bank_statement: () => m.archive_doctype_bank_statement(),
  contract: () => m.archive_doctype_contract(),
  offer: () => m.archive_doctype_offer(),
  order: () => m.archive_doctype_order(),
  order_confirmation: () => m.archive_doctype_order_confirmation(),
  complaint: () => m.archive_doctype_complaint(),
  letter_in: () => m.archive_doctype_letter_in(),
  letter_out: () => m.archive_doctype_letter_out(),
  payroll: () => m.archive_doctype_payroll(),
  assessment_notice: () => m.archive_doctype_assessment_notice(),
  tax_return: () => m.archive_doctype_tax_return(),
  annual_statement: () => m.archive_doctype_annual_statement(),
  procedure_doc: () => m.archive_doctype_procedure_doc(),
  other: () => m.archive_doctype_other(),
}

const HOLD_REASON: Record<string, () => string> = {
  audit: () => m.archive_hold_reason_audit(),
  appeal: () => m.archive_hold_reason_appeal(),
  litigation: () => m.archive_hold_reason_litigation(),
  reservation: () => m.archive_hold_reason_reservation(),
  other: () => m.archive_hold_reason_other(),
}

const EVENT_KIND: Record<string, () => string> = {
  archived: () => m.archive_event_archived(),
  metadata_versioned: () => m.archive_event_metadata_versioned(),
  voided: () => m.archive_event_voided(),
  linked: () => m.archive_event_linked(),
  rendition_added: () => m.archive_event_rendition_added(),
}

const known = (table: Record<string, () => string>, key: string) => (table[key] ? table[key]() : key)

export const classLabel = (c: string) => known(CLASS, c)
export const classHint = (c: string) => known(CLASS_HINT, c)
export const docTypeLabel = (t: string) => known(DOC_TYPE, t)
export const holdReasonLabel = (r: string) => known(HOLD_REASON, r)
export const eventKindLabel = (k: string) => known(EVENT_KIND, k)

/** A YYYY-MM-DD date (no time zone) in the reader's language. */
export function formatDay(day: string | null): string {
  if (!day) return '—'
  const [y, mo, d] = day.slice(0, 10).split('-').map(Number)
  return new Date(Date.UTC(y, mo - 1, d)).toLocaleDateString(uiLocale(), { timeZone: 'UTC', dateStyle: 'medium' })
}

/** An instant (ISO) in the reader's language and time zone. */
export function formatMoment(at: string): string {
  return new Date(at).toLocaleString(uiLocale(), { dateStyle: 'medium', timeStyle: 'short' })
}

export function formatSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toLocaleString(uiLocale(), { maximumFractionDigits: 1 })} KB`
  return `${(bytes / 1024 / 1024).toLocaleString(uiLocale(), { maximumFractionDigits: 1 })} MB`
}
