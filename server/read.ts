import type { DecisionKindSpecFull } from 'eigen-sdk/official'
import type { InDraft, OutDraft, Suggestion, Suggestions } from '../invoices/types'
import { invoiceCategory, invoiceField, invoiceInTreatment, invoiceOutTreatment, PDF_FIELDS, type InInvoiceState, type OutInvoiceState, type PdfField } from './decision-kinds'
import { amountsFrom, CANDIDATES, FIELD_QUESTIONS, vatIdsIn } from './pdf-fields'
import { EMPTY_IN, type ReadResult } from './service'

/** Any of the module's kinds; each question carries the input its kind reads. */
export type AnyDecisionKind = DecisionKindSpecFull<unknown, string> & { offer?: (input: unknown) => Readonly<Record<string, string>> }

/**
 * Reading a received invoice. An e-invoice says its own fields. For any other PDF, code lists what
 * its text could mean by form and Clef picks which piece is which; a pick that does not fit the
 * others (total, VAT and rate) is dropped, never bent. A photo or a scan has no text: a person types.
 */
export type ClefAnswer = { choice: string; confidence: number | null; distribution: Record<string, number> | null; decisionId: string }
/** One question to Clef. Throws when Clef is not reachable. */
export type Ask = (kind: AnyDecisionKind, input: unknown) => Promise<ClefAnswer>
export type EInvoiceReadLike = { record: InDraft; problems: string[]; text: string }
export type ReadDeps = {
  /** null = no e-invoice inside; broken = it carries one that cannot be read (the code why). */
  readEInvoice(bytes: Uint8Array, mime: string): Promise<EInvoiceReadLike | { broken: string } | null>
  /** The text row by row; broken = locked or no valid PDF. */
  pdfLines(bytes: Uint8Array): Promise<string | { broken: string }>
  ask: Ask
}

const TEXT_MAX = 12_000

export function toSuggestion(a: ClefAnswer): Suggestion {
  const alternatives = Object.entries(a.distribution ?? {})
    .filter(([c, p]) => c !== a.choice && p >= 0.02)
    .sort(([, x], [, y]) => y - x)
    .slice(0, 3)
    .map(([choice, probability]) => ({ choice, probability }))
  return { choice: a.choice, confidence: a.confidence, alternatives, decisionId: a.decisionId }
}

/** Runs the questions side by side; one that fails leaves its answer out and is reported, never hidden. */
async function askAll<K extends string>(questions: Record<K, () => Promise<ClefAnswer>>): Promise<{ answers: Partial<Record<K, ClefAnswer>>; errors: unknown[] }> {
  const keys = Object.keys(questions) as K[]
  const got = await Promise.allSettled(keys.map((k) => questions[k]()))
  const answers: Partial<Record<K, ClefAnswer>> = {}
  const errors: unknown[] = []
  got.forEach((g, n) => (g.status === 'fulfilled' ? (answers[keys[n]!] = g.value) : errors.push(g.reason)))
  return { answers, errors }
}

export type FileRead = ReadResult & { text: string; suggestions: Suggestions; errors: unknown[] }

export async function readFile(deps: ReadDeps, bytes: Uint8Array, mime: string, own: { vatId?: string; vatFree: boolean }): Promise<FileRead> {
  const e = mime === 'application/pdf' || mime === 'application/xml' ? await deps.readEInvoice(bytes, mime) : null
  // Broken structured data: said on the page (e_invoice_problem). A PDF is still readable like any other.
  const problems = e && 'broken' in e ? [e.broken] : []
  if (e && !('broken' in e)) return { draft: e.record, readFrom: 'e_invoice', problems: e.problems, text: e.text.slice(0, TEXT_MAX), suggestions: {}, errors: [] }
  if (mime !== 'application/pdf') return { draft: EMPTY_IN, readFrom: null, problems, text: '', suggestions: {}, errors: [] }

  const lines = await deps.pdfLines(bytes)
  if (typeof lines !== 'string') return { draft: EMPTY_IN, readFrom: null, problems: [...new Set([...problems, lines.broken])], text: '', suggestions: {}, errors: [] }
  const text = lines.slice(0, TEXT_MAX)
  if (!text.trim()) return { draft: EMPTY_IN, readFrom: null, problems, text: '', suggestions: {}, errors: [] }

  const values: Partial<Record<PdfField, Record<string, string>>> = {}
  const questions: Partial<Record<PdfField, () => Promise<ClefAnswer>>> = {}
  for (const field of PDF_FIELDS) {
    const found = CANDIDATES[field](text)
    if (found.length === 0) continue
    // Keys, not the values themselves: a choice is a short name, the criterion carries the piece and its line.
    values[field] = Object.fromEntries(found.map((c, n) => [`c${n + 1}`, c.value]))
    const candidates = Object.fromEntries(found.map((c, n) => [`c${n + 1}`, c.value === c.line ? c.value : `${c.value} (in: ${c.line})`]))
    questions[field] = () => deps.ask(invoiceField as unknown as AnyDecisionKind, { field, question: FIELD_QUESTIONS[field], text, candidates })
  }
  const { answers, errors } = await askAll(questions as Record<PdfField, () => Promise<ClefAnswer>>)
  const pick = (field: PdfField): string | null => {
    const a = answers[field]
    return a && a.choice !== 'none' ? (values[field]?.[a.choice] ?? null) : null
  }
  const vatIds = vatIdsIn(text, own.vatId)
  const vatId = vatIds.length === 1 ? vatIds[0] : undefined
  const prefix = vatId?.slice(0, 2)
  const name = pick('supplier')
  const issueDate = pick('issue_date')
  const dueDate = pick('due_date')
  const draft: InDraft = {
    ...EMPTY_IN,
    supplier: name ? { name: name.slice(0, 300), street: '', postcode: '', city: '', country: prefix && prefix !== 'EU' ? (prefix === 'EL' ? 'GR' : prefix) : 'DE', ...(vatId ? { vatId } : {}) } : null,
    number: pick('number'),
    issueDate,
    // The same date for both is one date asked twice, not a due date.
    dueDate: dueDate && issueDate && dueDate > issueDate ? dueDate : null,
    amounts: amountsFrom(pick('gross'), pick('tax')),
  }
  const suggestions: Suggestions = {}
  for (const f of PDF_FIELDS) {
    const a = answers[f]
    const v = values[f]
    if (!a || !v) continue
    const s = toSuggestion(a)
    const word = (c: string) => v[c] ?? c
    suggestions[`field_${f}`] = { ...s, choice: word(s.choice), alternatives: s.alternatives.map((x) => ({ ...x, choice: word(x.choice) })) }
  }
  return { draft, readFrom: 'pdf_text', problems, text, suggestions, errors }
}

/** What it was for and how VAT applies: proposals for the person, never filled in. */
export async function proposeIn(ask: Ask, draft: InDraft, text: string, ownVatFree: boolean): Promise<{ suggestions: Suggestions; errors: unknown[] }> {
  if (!text.trim() && !draft.supplier) return { suggestions: {}, errors: [] }
  const vatShown = draft.amounts.length === 0 ? 'not read' : draft.amounts.map((a) => `${a.tax} at ${a.rate} %`).join(', ')
  const state: InInvoiceState = { supplier: draft.supplier?.name ?? '', supplierCountry: draft.supplier?.country ?? '', vatShown, text, ownVatFree }
  const { answers, errors } = await askAll({
    category: () => ask(invoiceCategory as unknown as AnyDecisionKind, state),
    treatment: () => ask(invoiceInTreatment as unknown as AnyDecisionKind, state),
  })
  return { suggestions: Object.fromEntries(Object.entries(answers).map(([k, a]) => [k, toSuggestion(a!)])), errors }
}

/** How VAT applies to an invoice we send. A small business charges none (§ 19 UStG): that follows from its setting, no question. */
export async function proposeOut(ask: Ask, draft: OutDraft, smallBusiness: boolean): Promise<{ suggestions: Suggestions; errors: unknown[] }> {
  if (smallBusiness || draft.lines.length === 0) return { suggestions: {}, errors: [] }
  const state: OutInvoiceState = {
    customerCountry: draft.customer.country,
    customerHasVatId: Boolean(draft.customer.vatId),
    lines: draft.lines.map((l) => `${l.description.slice(0, 300)} (${l.quantity} ${l.unit})`),
  }
  const { answers, errors } = await askAll({ treatment: () => ask(invoiceOutTreatment as unknown as AnyDecisionKind, state) })
  return { suggestions: answers.treatment ? { treatment: toSuggestion(answers.treatment) } : {}, errors }
}
