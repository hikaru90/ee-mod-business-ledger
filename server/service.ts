import { createHash } from 'node:crypto'
import { sql, type SQL } from 'drizzle-orm'
import type { ArchiveDocumentMetadata, BooksActor, ModuleBooks } from 'eigen-sdk/official'
import { blocks, checkIn, checkOut, differs } from '../invoices/checks'
import { fromCents, toCents, totalsOf } from '../invoices/money'
import {
  inDraftSchema,
  invoiceSettingsSchema,
  outDraftSchema,
  type Direction,
  type FinalInvoice,
  type Finding,
  type InDraft,
  type InvoiceDetail,
  type InvoiceListItem,
  type InvoiceSettings,
  type InvoiceStatus,
  type OutDraft,
  type Payment,
  type PaymentAccount,
  type PaymentState,
  type Seller,
  type Suggestions,
} from '../invoices/types'
import { addAmend, addEntry, addPut, addVoid, lockOutbox, pendingFile, settleNow } from './outbox'
import { rows, type Db } from './db'
import { InvoiceError } from './types'

/**
 * Invoices sent and received, in the module's own tables. Every write runs in one transaction with the
 * entry it makes in the tamper-proof ledger and what it asks of the archive (outbox.ts), which are
 * handed to the core right after; the database refuses to change a final invoice or a payment
 * (migrations/0001).
 *
 * An invoice we send is a draft until a person finishes it: then it gets the year's next number and
 * its PDF with the XML inside, and nothing about it changes again. An invoice we receive is archived
 * the moment it arrives; a person then checks its fields, picks what it was for and how VAT applies,
 * and records it. Clef's proposals sit next to the fields, never in them.
 */

export type EInvoiceCode = {
  buildXml(inv: FinalInvoice): string
  buildPdf(inv: FinalInvoice, xml: string): Promise<Uint8Array>
}
export type InvoiceDeps = { db: Db; books: ModuleBooks; eInvoice: EInvoiceCode; now?: () => Date }

const plain = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T
const j = (v: unknown) => sql`${JSON.stringify(v)}::jsonb`
const iso = (d: Date | string) => new Date(d).toISOString()
/** One change: its rows, its entry and its archive tasks together; then they are handed to the core. */
async function change<T>(deps: InvoiceDeps, fn: (tx: Db) => Promise<T>): Promise<T> {
  const done = await deps.db.transaction(fn)
  await settleNow(deps)
  return done
}

/** The calendar day in Germany: the company's tax day, whatever the server's clock zone. */
export const germanDay = (at: Date): string => new Intl.DateTimeFormat('sv-SE', { timeZone: 'Europe/Berlin' }).format(at)
const todayOf = (deps: Pick<InvoiceDeps, 'now'>) => germanDay(deps.now?.() ?? new Date())

const event = (tx: Db, actor: BooksActor, kind: string, subjectId: string | null, payload: unknown) => addEntry(tx, actor, kind, subjectId, payload)

// ── Settings ─────────────────────────────────────────────────────────────────

export async function invoiceSettings(db: Db): Promise<InvoiceSettings> {
  const [s] = rows<{ seller: Seller | null; small_business: boolean; number_prefix: string; payment_days: number }>(
    await db.execute(sql`SELECT seller, small_business, number_prefix, payment_days FROM invoice_settings WHERE id = 1`),
  )
  // No row yet = never set up: the column defaults are the settings.
  return s
    ? { seller: s.seller, smallBusiness: s.small_business, numberPrefix: s.number_prefix, paymentDays: Number(s.payment_days) }
    : { seller: null, smallBusiness: false, numberPrefix: 'RE-', paymentDays: 14 }
}

export async function setInvoiceSettings(deps: InvoiceDeps, actor: BooksActor, input: InvoiceSettings): Promise<InvoiceSettings> {
  const next = plain(invoiceSettingsSchema.parse(input))
  return change(deps, async (tx) => {
    await tx.execute(sql`INSERT INTO invoice_settings (id) VALUES (1) ON CONFLICT DO NOTHING`)
    await tx.execute(sql`SELECT id FROM invoice_settings WHERE id = 1 FOR UPDATE`)
    const before = await invoiceSettings(tx)
    await tx.execute(sql`
      UPDATE invoice_settings SET seller = ${next.seller ? j(next.seller) : sql`NULL`}, small_business = ${next.smallBusiness},
             number_prefix = ${next.numberPrefix}, payment_days = ${next.paymentDays}, updated_at = now() WHERE id = 1`)
    await event(tx, actor, 'settings_changed', null, { before, after: next })
    return next
  })
}

// ── Rows ─────────────────────────────────────────────────────────────────────

type Row = {
  id: string
  direction: Direction
  kind: 'invoice' | 'cancellation'
  status: InvoiceStatus
  number: string | null
  counterparty: string | null
  issue_date: string | null
  due_date: string | null
  currency: string
  net_cents: string | number
  tax_cents: string | number
  gross_cents: string | number
  content: OutDraft | InDraft
  seller: Seller | null
  suggestions: Suggestions
  suggestions_failed: boolean
  read_from: InvoiceDetail['readFrom']
  read_problems: string[]
  filename: string | null
  archive_document_id: string | null
  cancels_id: string | null
  cancelled_by_id: string | null
  cancel_reason: string | null
  finalized_at: Date | string | null
  finalized_by: BooksActor | null
  filed_at: Date | string | null
  created_at: Date | string
  created_by: BooksActor
  paid_cents: string | number
  open_cents: string | number
}

/**
 * What is still to be paid, in SQL so the list can filter by it. A cancelled invoice owes nothing;
 * a cancellation owes back what was paid on the invoice it cancels, less what was already refunded.
 */
const OPEN = sql`CASE WHEN i.status = 'cancelled' OR i.status = 'draft' THEN 0
  WHEN i.kind = 'cancellation' THEN -COALESCE(op.paid, 0) - COALESCE(p.paid, 0)
  ELSE i.gross_cents - COALESCE(p.paid, 0) END`
const SELECT = sql`SELECT i.id, i.direction, i.kind, i.status, i.number, i.counterparty, i.issue_date::text AS issue_date, i.due_date::text AS due_date,
    i.currency, i.net_cents, i.tax_cents, i.gross_cents, i.content, i.seller, i.suggestions, i.suggestions_failed, i.read_from, i.read_problems,
    i.filename, i.archive_document_id, i.cancels_id, i.cancelled_by_id, i.cancel_reason, i.finalized_at, i.finalized_by, i.filed_at,
    i.created_at, i.created_by, COALESCE(p.paid, 0) AS paid_cents, (${OPEN}) AS open_cents
  FROM invoices i
  LEFT JOIN LATERAL (SELECT sum(amount_cents) AS paid FROM invoice_payments WHERE invoice_id = i.id) p ON true
  LEFT JOIN LATERAL (SELECT sum(amount_cents) AS paid FROM invoice_payments WHERE invoice_id = i.cancels_id) op ON true`

/** The state follows from the numbers: nothing open = paid; the open amount on the other side = paid too much. */
export function paymentState(gross: bigint, paid: bigint, open: bigint): PaymentState {
  if (open === 0n) return 'paid'
  if (gross !== 0n && open < 0n !== gross < 0n) return 'overpaid'
  return paid === 0n ? 'open' : 'partly_paid'
}

function toItem(r: Row, today: string): InvoiceListItem {
  const gross = BigInt(r.gross_cents)
  const paid = BigInt(r.paid_cents)
  const open = BigInt(r.open_cents)
  return {
    id: r.id,
    direction: r.direction,
    kind: r.kind,
    status: r.status,
    number: r.number,
    counterparty: r.counterparty,
    filename: r.filename,
    issueDate: r.issue_date,
    dueDate: r.due_date,
    currency: r.currency,
    net: fromCents(BigInt(r.net_cents)),
    tax: fromCents(BigInt(r.tax_cents)),
    gross: fromCents(gross),
    paid: fromCents(paid),
    open: fromCents(open),
    paymentState: r.status === 'draft' ? 'open' : paymentState(gross, paid, open),
    overdue: r.status === 'final' && open > 0n && r.due_date !== null && r.due_date < today,
    filedAt: r.filed_at ? iso(r.filed_at) : null,
    category: r.direction === 'in' ? (r.content as InDraft).category : null,
    archiveDocumentId: r.archive_document_id,
    createdAt: iso(r.created_at),
  }
}

async function load(db: Db, id: string): Promise<Row> {
  const [r] = rows<Row>(await db.execute(sql`${SELECT} WHERE i.id = ${id}`))
  if (!r) throw new InvoiceError('not_found', `invoice ${id} not found`)
  return r
}

/** Locks the invoice, then reads it: two people acting on one invoice take turns. */
async function lock(tx: Db, id: string): Promise<Row> {
  await tx.execute(sql`SELECT id FROM invoices WHERE id = ${id} FOR UPDATE`)
  return load(tx, id)
}

const amountsOf = (d: InDraft) => d.amounts.reduce((s, a) => ({ net: s.net + toCents(a.net), tax: s.tax + toCents(a.tax), gross: s.gross + toCents(a.gross) }), { net: 0n, tax: 0n, gross: 0n })

/** The columns that follow from a draft's content: one place, so list and content never differ. */
function columnsOf(direction: Direction, content: OutDraft | InDraft): SQL {
  if (direction === 'out') {
    const d = content as OutDraft
    const t = totalsOf(d.lines)
    return sql`counterparty = ${d.customer.name}, issue_date = ${d.issueDate}::date, due_date = ${d.dueDate}::date, currency = 'EUR',
      net_cents = ${toCents(t.net).toString()}::bigint, tax_cents = ${toCents(t.tax).toString()}::bigint, gross_cents = ${toCents(t.gross).toString()}::bigint`
  }
  const d = content as InDraft
  const t = amountsOf(d)
  return sql`number = ${d.number || null}, counterparty = ${d.supplier?.name ?? null}, issue_date = ${d.issueDate}::date, due_date = ${d.dueDate}::date, currency = ${d.currency},
    net_cents = ${t.net.toString()}::bigint, tax_cents = ${t.tax.toString()}::bigint, gross_cents = ${t.gross.toString()}::bigint`
}

// ── Reads ────────────────────────────────────────────────────────────────────

export type ListInput = {
  direction?: Direction
  status?: InvoiceStatus
  year?: number
  open?: boolean
  filed?: boolean
  q?: string
  limit: number
  offset?: number
}
export type InvoiceSummary = { toReview: number; drafts: number; openIn: string; openOut: string; overdueIn: number; overdueOut: number }

export async function listInvoices(deps: InvoiceDeps, input: ListInput): Promise<{ items: InvoiceListItem[]; nextOffset: number | null }> {
  const today = todayOf(deps)
  const where: SQL[] = [sql`true`]
  if (input.direction) where.push(sql`i.direction = ${input.direction}`)
  if (input.status) where.push(sql`i.status = ${input.status}`)
  if (input.year !== undefined) where.push(sql`extract(year FROM i.issue_date) = ${input.year}`)
  if (input.open !== undefined) where.push(input.open ? sql`(${OPEN}) <> 0` : sql`i.status <> 'draft' AND (${OPEN}) = 0`)
  if (input.filed !== undefined) where.push(input.filed ? sql`i.filed_at IS NOT NULL` : sql`i.filed_at IS NULL AND i.status <> 'draft'`)
  if (input.q?.trim()) {
    const like = `%${input.q.trim().replace(/[\\%_]/g, (c) => `\\${c}`)}%`
    where.push(sql`(i.number ILIKE ${like} OR i.counterparty ILIKE ${like} OR i.filename ILIKE ${like})`)
  }
  const offset = input.offset ?? 0
  const got = rows<Row>(
    await deps.db.execute(sql`${SELECT} WHERE ${sql.join(where, sql` AND `)}
      ORDER BY (i.status = 'draft') DESC, i.issue_date DESC NULLS FIRST, i.created_at DESC, i.id LIMIT ${input.limit + 1} OFFSET ${offset}`),
  )
  return { items: got.slice(0, input.limit).map((r) => toItem(r, today)), nextOffset: got.length > input.limit ? offset + input.limit : null }
}

export async function invoiceSummary(deps: InvoiceDeps): Promise<InvoiceSummary> {
  const today = todayOf(deps)
  const [s] = rows<{ to_review: string; drafts: string; open_in: string; open_out: string; overdue_in: string; overdue_out: string }>(
    await deps.db.execute(sql`
      SELECT count(*) FILTER (WHERE status = 'draft' AND direction = 'in') AS to_review,
             count(*) FILTER (WHERE status = 'draft' AND direction = 'out') AS drafts,
             COALESCE(sum(open_cents) FILTER (WHERE direction = 'in' AND currency = 'EUR'), 0) AS open_in,
             COALESCE(sum(open_cents) FILTER (WHERE direction = 'out' AND currency = 'EUR'), 0) AS open_out,
             count(*) FILTER (WHERE direction = 'in' AND status = 'final' AND open_cents > 0 AND due_date < ${today}) AS overdue_in,
             count(*) FILTER (WHERE direction = 'out' AND status = 'final' AND open_cents > 0 AND due_date < ${today}) AS overdue_out
      FROM (${SELECT}) x`),
  )
  if (!s) throw new Error('the invoice summary returned no row')
  return {
    toReview: Number(s.to_review),
    drafts: Number(s.drafts),
    openIn: fromCents(BigInt(s.open_in)),
    openOut: fromCents(BigInt(s.open_out)),
    overdueIn: Number(s.overdue_in),
    overdueOut: Number(s.overdue_out),
  }
}

/** Another recorded invoice of the same supplier with the same number (same VAT id or same name). */
async function duplicateOf(db: Db, id: string, d: InDraft): Promise<string | null> {
  if (!d.number || !d.supplier) return null
  const [r] = rows<{ number: string }>(
    await db.execute(sql`SELECT number FROM invoices WHERE direction = 'in' AND status = 'final' AND id <> ${id} AND lower(number) = lower(${d.number})
      AND (lower(counterparty) = lower(${d.supplier.name}) OR (${d.supplier.vatId ?? null}::text IS NOT NULL AND content -> 'supplier' ->> 'vatId' = ${d.supplier.vatId ?? null})) LIMIT 1`),
  )
  return r?.number ?? null
}

async function findingsOf(deps: InvoiceDeps, db: Db, r: Row, settings: InvoiceSettings): Promise<Finding[]> {
  if (r.status !== 'draft') return []
  const today = todayOf(deps)
  const found =
    r.direction === 'out'
      ? checkOut(r.content as OutDraft, settings, today)
      : checkIn(r.content as InDraft, {
          today,
          duplicateOf: await duplicateOf(db, r.id, r.content as InDraft),
          eInvoice: r.read_from === 'e_invoice',
          readProblems: r.read_problems,
        })
  if (r.suggestions_failed) found.push({ code: 'suggestions_unavailable', level: 'info', law: [] })
  const picked: Record<string, string | null> = r.direction === 'out' ? { treatment: (r.content as OutDraft).treatment } : { treatment: (r.content as InDraft).treatment, category: (r.content as InDraft).category }
  found.push(...differs(picked, r.suggestions))
  return found
}

function paymentsOf(got: { id: string; paid_on: string; amount_cents: string | number; account: PaymentAccount; note: string | null; reverses_id: string | null; created_at: Date | string; created_by: BooksActor }[]): Payment[] {
  const reversed = new Set(got.map((p) => p.reverses_id).filter(Boolean))
  return got.map((p) => ({
    id: p.id,
    paidOn: p.paid_on,
    amount: fromCents(BigInt(p.amount_cents)),
    account: p.account,
    note: p.note,
    reversesId: p.reverses_id,
    reversed: reversed.has(p.id),
    createdAt: iso(p.created_at),
    createdBy: { id: p.created_by.id, name: p.created_by.name },
  }))
}

export async function getInvoice(deps: InvoiceDeps, id: string, db: Db = deps.db): Promise<InvoiceDetail> {
  const r = await load(db, id)
  const settings = await invoiceSettings(db)
  const payments = rows<Parameters<typeof paymentsOf>[0][number]>(
    await db.execute(sql`SELECT id, paid_on::text AS paid_on, amount_cents, account, note, reverses_id, created_at, created_by FROM invoice_payments WHERE invoice_id = ${id} ORDER BY created_at, id`),
  )
  const events = rows<{ at: Date | string; actor: BooksActor; kind: string; payload: unknown }>(
    await db.execute(sql`SELECT at, actor, kind, payload FROM ledger_entries WHERE subject_id = ${id} ORDER BY n`),
  )
  const out = r.direction === 'out' ? (r.content as OutDraft) : null
  const inn = r.direction === 'in' ? (r.content as InDraft) : null
  return {
    ...toItem(r, todayOf(deps)),
    out,
    in: inn,
    seller: r.direction === 'out' ? (r.status === 'draft' ? settings.seller : r.seller) : null,
    byRate: out ? totalsOf(out.lines).byRate : inn!.amounts,
    payments: paymentsOf(payments),
    suggestions: r.suggestions,
    findings: await findingsOf(deps, db, r, settings),
    readFrom: r.read_from,
    cancelsId: r.cancels_id,
    cancelledById: r.cancelled_by_id,
    finalizedAt: r.finalized_at ? iso(r.finalized_at) : null,
    finalizedBy: r.finalized_by ? { id: r.finalized_by.id, name: r.finalized_by.name } : null,
    history: events.map((e) => ({ at: iso(e.at), actor: { id: e.actor.id, name: e.actor.name }, kind: e.kind, payload: e.payload })),
  }
}

/** The invoice's file: from the archive once there is one; a draft we send is rendered as it stands. */
export async function invoiceFile(deps: InvoiceDeps, id: string): Promise<{ bytes: Uint8Array; mime: string; filename: string }> {
  const r = await load(deps.db, id)
  if (r.archive_document_id) {
    const file = await deps.books.read(r.archive_document_id)
    if (!file) throw new Error(`invoice ${id}: its document ${r.archive_document_id} is not in the archive`)
    return file
  }
  if (r.status !== 'draft') {
    const file = await pendingFile(deps.db, id)
    if (file) return file
    // Archived between the two reads: its document is there now.
    const now = await documentIdOf(deps.db, id)
    const archived = now && (await deps.books.read(now))
    if (!archived) throw new Error(`invoice ${id} is final, but its file is neither in the archive nor waiting for it`)
    return archived
  }
  const settings = await invoiceSettings(deps.db)
  if (!settings.seller) throw new InvoiceError('invalid', 'the company’s own details are missing: fill them in under Business ledger › Settings first')
  const d = r.content as OutDraft
  if (d.lines.length === 0) throw new InvoiceError('invalid', 'the invoice has no lines yet')
  // The preview says what it is: no number, so it can never pass for an invoice (§ 14c UStG).
  const inv: FinalInvoice = { number: d.language === 'de' ? 'ENTWURF' : 'DRAFT', kind: 'invoice', cancels: null, seller: settings.seller, invoice: d, totals: totalsOf(d.lines) }
  return { bytes: await deps.eInvoice.buildPdf(inv, deps.eInvoice.buildXml(inv)), mime: 'application/pdf', filename: `${inv.number}.pdf` }
}

// ── Drafts ───────────────────────────────────────────────────────────────────

export async function createOutDraft(deps: InvoiceDeps, actor: BooksActor, input: OutDraft): Promise<{ id: string }> {
  const content = plain(outDraftSchema.parse(input))
  return change(deps, async (tx) => {
    const [r] = rows<{ id: string }>(await tx.execute(sql`INSERT INTO invoices (direction, content, created_by) VALUES ('out', ${j(content)}, ${j(actor)}) RETURNING id`))
    if (!r) throw new Error('invoices insert returned no row')
    await tx.execute(sql`UPDATE invoices SET ${columnsOf('out', content)} WHERE id = ${r.id}`)
    await event(tx, actor, 'drafted', r.id, { direction: 'out', content })
    return r
  })
}

function assertDraft(r: Row, direction: Direction): void {
  if (r.direction !== direction) throw new InvoiceError('invalid', direction === 'out' ? 'this is an invoice you received' : 'this is an invoice you send')
  if (r.status !== 'draft') throw new InvoiceError('not_draft', 'this invoice is final: it never changes again. Cancel it and start a new one.')
}

export async function updateDraft(deps: InvoiceDeps, actor: BooksActor, id: string, direction: Direction, input: OutDraft | InDraft): Promise<void> {
  const content = plain(direction === 'out' ? outDraftSchema.parse(input) : inDraftSchema.parse(input))
  await change(deps, async (tx) => {
    const r = await lock(tx, id)
    assertDraft(r, direction)
    await tx.execute(sql`UPDATE invoices SET content = ${j(content)}, ${columnsOf(direction, content)}, updated_at = now() WHERE id = ${id}`)
    await event(tx, actor, 'draft_changed', id, { content })
  })
}

/** A draft goes; its file, if it has one, stays in the archive marked void. The ledger keeps what it was. */
export async function discardDraft(deps: InvoiceDeps, actor: BooksActor, id: string, reason: string): Promise<void> {
  if (!reason.trim()) throw new InvoiceError('invalid', 'a reason is required')
  await change(deps, async (tx) => {
    const r = await lock(tx, id)
    if (r.status !== 'draft') throw new InvoiceError('not_draft', 'only a draft can be discarded; a final invoice is cancelled')
    await event(tx, actor, 'discarded', id, { direction: r.direction, reason: reason.trim(), content: r.content, archiveDocumentId: r.archive_document_id })
    await tx.execute(sql`DELETE FROM invoices WHERE id = ${id}`)
    if (r.archive_document_id) await addVoid(tx, actor, r.archive_document_id, reason.trim())
  })
}

// ── Finishing an invoice we send ─────────────────────────────────────────────

/** The year's next number. The counter row stays locked until the caller's transaction ends, so a failure leaves no gap. */
async function nextNumber(tx: Db, prefix: string, year: string): Promise<string> {
  await tx.execute(sql`INSERT INTO invoice_counters (year, last) VALUES (${Number(year)}, 0) ON CONFLICT DO NOTHING`)
  const [c] = rows<{ last: number }>(await tx.execute(sql`UPDATE invoice_counters SET last = last + 1 WHERE year = ${Number(year)} RETURNING last`))
  if (!c) throw new Error(`invoice counter for ${year} missing after insert`)
  return `${prefix}${year}-${String(c.last).padStart(4, '0')}`
}

function outMetadata(inv: FinalInvoice): ArchiveDocumentMetadata {
  const { customer } = inv.invoice
  return {
    docType: inv.kind === 'cancellation' ? 'credit_note' : 'invoice_out',
    direction: 'out',
    counterparty: { name: customer.name, ...(customer.vatId ? { vatId: customer.vatId } : {}), ...(inv.invoice.contactId ? { contactId: inv.invoice.contactId } : {}) },
    documentDate: inv.invoice.issueDate,
    number: inv.number,
    currency: 'EUR',
    amounts: inv.totals.byRate,
    ...(inv.invoice.dueDate ? { dueDate: inv.invoice.dueDate } : {}),
  }
}

/** Builds the file, queues it for the archive and freezes: the row is a draft before and final after, inside the caller's transaction. */
async function issue(deps: InvoiceDeps, tx: Db, actor: BooksActor, id: string, inv: FinalInvoice): Promise<{ fileSha256: string }> {
  const bytes = await deps.eInvoice.buildPdf(inv, deps.eInvoice.buildXml(inv))
  const filename = `${inv.number}.pdf`
  await addPut(tx, actor, id, bytes, { filename, mime: 'application/pdf', metadata: outMetadata(inv), receivedAt: (deps.now?.() ?? new Date()).toISOString() })
  await tx.execute(sql`
    UPDATE invoices SET status = 'final', number = ${inv.number}, seller = ${j(inv.seller)}, filename = ${filename},
           finalized_at = now(), finalized_by = ${j(actor)}, updated_at = now() WHERE id = ${id}`)
  // The ledger entry pins the very bytes: whatever the archive holds later can be checked against it.
  return { fileSha256: createHash('sha256').update(bytes).digest('hex') }
}

/** Where a finished invoice's file is now; null while the archive has not taken it yet. */
const documentIdOf = async (db: Db, id: string) => (await load(db, id)).archive_document_id

/** What the person said yes to must be what the invoice says now: an approval names the values, not only an id. */
function assertAsApproved(approved: Record<string, string | null>, now: Record<string, string | null>): void {
  const changed = Object.keys(approved).filter((k) => approved[k] !== now[k])
  if (changed.length) throw new InvoiceError('changed', `the invoice changed since it was approved (${changed.join(', ')}): look at it again`, { changed })
}

export type ApprovedOut = { customer: string; gross: string; treatment: OutDraft['treatment'] }
export type ApprovedIn = { supplier: string; gross: string; treatment: NonNullable<InDraft['treatment']>; category: NonNullable<InDraft['category']> }

export async function finalizeInvoice(deps: InvoiceDeps, actor: BooksActor, id: string, approved: ApprovedOut): Promise<{ number: string; archiveDocumentId: string | null }> {
  const number = await change(deps, async (tx) => {
    const r = await lock(tx, id)
    assertDraft(r, 'out')
    const settings = await invoiceSettings(tx)
    const findings = await findingsOf(deps, tx, r, settings)
    if (blocks(findings)) throw new InvoiceError('blocked', 'the invoice cannot be finished yet', { findings: findings.filter((f) => f.level === 'block') })
    const content = r.content as OutDraft
    assertAsApproved(approved, { customer: content.customer.name, gross: fromCents(BigInt(r.gross_cents)), treatment: content.treatment })
    const number = await nextNumber(tx, settings.numberPrefix, content.issueDate.slice(0, 4))
    const inv: FinalInvoice = { number, kind: 'invoice', cancels: null, seller: settings.seller!, invoice: content, totals: totalsOf(content.lines) }
    const { fileSha256 } = await issue(deps, tx, actor, id, inv)
    await event(tx, actor, 'finalized', id, { number, content, seller: settings.seller, totals: inv.totals, fileSha256, remarks: findings.map((f) => f.code) })
    return number
  })
  return { number, archiveDocumentId: await documentIdOf(deps.db, id) }
}

const negate = (n: string) => (n.startsWith('-') ? n.slice(1) : /[1-9]/.test(n) ? `-${n}` : n)

/**
 * Out: writes the cancellation (its own number, every amount negative, naming the original) and marks
 * the original. In: marks the record cancelled and opens a new one on the same file to do it right.
 */
export async function cancelInvoice(deps: InvoiceDeps, actor: BooksActor, id: string, reason: string): Promise<{ newId: string; number: string | null }> {
  const why = reason.trim()
  if (!why) throw new InvoiceError('invalid', 'a reason is required')
  return change(deps, async (tx) => {
    const r = await lock(tx, id)
    if (r.status === 'draft') throw new InvoiceError('invalid', 'a draft is discarded, not cancelled')
    if (r.status === 'cancelled') throw new InvoiceError('already', 'this invoice is already cancelled')
    if (r.kind === 'cancellation') throw new InvoiceError('invalid', 'a cancellation cannot be cancelled: write a new invoice')

    if (r.direction === 'in') {
      if (BigInt(r.paid_cents) !== 0n) throw new InvoiceError('has_payments', 'take the payments back first, then correct the invoice')
      await tx.execute(sql`UPDATE invoices SET status = 'cancelled', cancel_reason = ${why}, updated_at = now() WHERE id = ${id}`)
      const [n] = rows<{ id: string }>(
        await tx.execute(sql`INSERT INTO invoices (direction, content, suggestions, read_from, read_problems, filename, archive_document_id, created_by)
          SELECT 'in', content, suggestions, read_from, read_problems, filename, archive_document_id, ${j(actor)} FROM invoices WHERE id = ${id} RETURNING id`),
      )
      if (!n) throw new Error('invoices insert returned no row')
      await tx.execute(sql`UPDATE invoices SET ${columnsOf('in', r.content)} WHERE id = ${n.id}`)
      await event(tx, actor, 'cancelled', id, { reason: why, replacedBy: n.id })
      await event(tx, actor, 'drafted', n.id, { direction: 'in', replaces: id, content: r.content })
      return { newId: n.id, number: null }
    }

    const original = r.content as OutDraft
    const settings = await invoiceSettings(tx)
    const today = todayOf(deps)
    const content: OutDraft = { ...original, issueDate: today, dueDate: null, intro: undefined, note: why, lines: original.lines.map((l) => ({ ...l, quantity: negate(l.quantity) })) }
    const number = await nextNumber(tx, settings.numberPrefix, today.slice(0, 4))
    const [n] = rows<{ id: string }>(
      await tx.execute(sql`INSERT INTO invoices (direction, kind, content, cancels_id, created_by) VALUES ('out', 'cancellation', ${j(plain(content))}, ${id}, ${j(actor)}) RETURNING id`),
    )
    if (!n) throw new Error('invoices insert returned no row')
    await tx.execute(sql`UPDATE invoices SET ${columnsOf('out', content)} WHERE id = ${n.id}`)
    const inv: FinalInvoice = { number, kind: 'cancellation', cancels: { number: r.number!, issueDate: original.issueDate }, seller: r.seller!, invoice: content, totals: totalsOf(content.lines) }
    const { fileSha256 } = await issue(deps, tx, actor, n.id, inv)
    await tx.execute(sql`UPDATE invoices SET status = 'cancelled', cancelled_by_id = ${n.id}, cancel_reason = ${why}, updated_at = now() WHERE id = ${id}`)
    await event(tx, actor, 'cancelled', id, { reason: why, cancelledBy: n.id, cancellationNumber: number })
    await event(tx, actor, 'finalized', n.id, { number, cancels: r.number, content, seller: r.seller, totals: inv.totals, fileSha256 })
    return { newId: n.id, number }
  })
}

// ── Receiving an invoice ─────────────────────────────────────────────────────

/** What a file is, by its first bytes; null = nothing we take as an invoice. */
export function fileKind(bytes: Uint8Array): { mime: string; ext: string } | null {
  const head = Buffer.from(bytes.subarray(0, 1024))
  if (head.includes('%PDF-')) return { mime: 'application/pdf', ext: 'pdf' }
  if (head.subarray(0, 8).equals(Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]))) return { mime: 'image/png', ext: 'png' }
  if (head[0] === 0xff && head[1] === 0xd8 && head[2] === 0xff) return { mime: 'image/jpeg', ext: 'jpg' }
  if (/^\uFEFF?\s*</.test(head.toString('utf8'))) return { mime: 'application/xml', ext: 'xml' }
  return null
}

export const EMPTY_IN: InDraft = { supplier: null, contactId: null, number: null, issueDate: null, serviceFrom: null, serviceTo: null, dueDate: null, currency: 'EUR', amounts: [], treatment: null, category: null }

/**
 * Archives the file as it came (its receipt is the start of its retention) and opens its record.
 * The same file again gives the record there is.
 */
export async function receiveInvoice(deps: InvoiceDeps, actor: BooksActor, input: { bytes: Uint8Array; filename: string }): Promise<{ id: string; existing: boolean; mime: string }> {
  const kind = fileKind(input.bytes)
  if (!kind) throw new InvoiceError('invalid', 'an invoice is a PDF, an XML e-invoice, or a photo (PNG or JPEG)')
  return change(deps, async (tx) => {
    // Two uploads of the same file take turns, and nothing voids the document in between.
    await lockOutbox(tx)
    // Archived first: a file that arrived is kept even when opening its record fails.
    const doc = await deps.books.put(actor, {
      bytes: input.bytes,
      filename: input.filename,
      mime: kind.mime,
      ref: 'invoice_received',
      retentionClass: 'voucher',
      metadata: { docType: 'invoice_in', direction: 'in' },
      receivedAt: (deps.now?.() ?? new Date()).toISOString(),
    })
    // Discarded a moment ago and here again: its document stays.
    await tx.execute(sql`DELETE FROM archive_tasks WHERE kind = 'void' AND document_id = ${doc.documentId}`)
    const [have] = rows<{ id: string }>(await tx.execute(sql`SELECT id FROM invoices WHERE archive_document_id = ${doc.documentId} AND status <> 'cancelled'`))
    if (have) return { id: have.id, existing: true, mime: kind.mime }
    const [r] = rows<{ id: string }>(
      await tx.execute(sql`INSERT INTO invoices (direction, content, filename, archive_document_id, created_by)
        VALUES ('in', ${j(EMPTY_IN)}, ${input.filename}, ${doc.documentId}, ${j(actor)}) RETURNING id`),
    )
    if (!r) throw new Error('invoices insert returned no row')
    await event(tx, actor, 'received', r.id, { filename: input.filename, archiveDocumentId: doc.documentId, archiveNumber: doc.number })
    return { id: r.id, existing: false, mime: kind.mime }
  })
}

/** What reading the file gave (read.ts). Fields fill the draft only while nobody has changed it. */
export type ReadResult = { draft: InDraft; readFrom: 'e_invoice' | 'pdf_text' | null; problems: string[] }

export async function applyRead(deps: InvoiceDeps, actor: BooksActor, id: string, read: ReadResult): Promise<void> {
  // A person picks these two; a reader never does.
  const content = plain(inDraftSchema.parse({ ...read.draft, treatment: null, category: null }))
  await change(deps, async (tx) => {
    const r = await lock(tx, id)
    assertDraft(r, 'in')
    if (r.read_from !== null) return
    await tx.execute(sql`UPDATE invoices SET content = ${j(content)}, ${columnsOf('in', content)}, read_from = ${read.readFrom}, read_problems = ${j(read.problems)}, updated_at = now() WHERE id = ${id}`)
    await event(tx, actor, 'read', id, { from: read.readFrom, problems: read.problems, content })
  })
}

export async function saveSuggestions(deps: InvoiceDeps, actor: BooksActor, id: string, suggestions: Suggestions, failed: boolean): Promise<void> {
  await change(deps, async (tx) => {
    const r = await lock(tx, id)
    if (r.status !== 'draft') return
    const next = { ...r.suggestions, ...suggestions }
    await tx.execute(sql`UPDATE invoices SET suggestions = ${j(next)}, suggestions_failed = ${failed}, updated_at = now() WHERE id = ${id}`)
    await event(tx, actor, 'suggested', id, { suggestions, failed })
  })
}

export async function recordInvoice(deps: InvoiceDeps, actor: BooksActor, id: string, approved: ApprovedIn): Promise<void> {
  await change(deps, async (tx) => {
    const r = await lock(tx, id)
    assertDraft(r, 'in')
    const findings = await findingsOf(deps, tx, r, await invoiceSettings(tx))
    if (blocks(findings)) throw new InvoiceError('blocked', 'the invoice cannot be recorded yet', { findings: findings.filter((f) => f.level === 'block') })
    const d = r.content as InDraft
    assertAsApproved(approved, { supplier: d.supplier!.name, gross: fromCents(BigInt(r.gross_cents)), treatment: d.treatment, category: d.category })
    if (!r.archive_document_id) throw new Error(`received invoice ${id} has no archived file`)
    await tx.execute(sql`UPDATE invoices SET status = 'final', finalized_at = now(), finalized_by = ${j(actor)}, updated_at = now() WHERE id = ${id}`)
    await addAmend(
      tx,
      actor,
      r.archive_document_id,
      {
        docType: 'invoice_in',
        direction: 'in',
        counterparty: { name: d.supplier!.name, ...(d.supplier!.vatId ? { vatId: d.supplier!.vatId } : {}), ...(d.contactId ? { contactId: d.contactId } : {}) },
        documentDate: d.issueDate!,
        ...(d.number ? { number: d.number } : {}),
        currency: d.currency,
        amounts: d.amounts,
        ...(d.dueDate ? { dueDate: d.dueDate } : {}),
      },
      'invoice recorded',
    )
    await event(tx, actor, 'recorded', id, { content: d, archiveDocumentId: r.archive_document_id, remarks: findings.map((f) => f.code) })
  })
}

// ── Paid and filed ───────────────────────────────────────────────────────────

export async function addPayment(
  deps: InvoiceDeps,
  actor: BooksActor,
  id: string,
  input: { paidOn: string; amount: string; account: PaymentAccount; note?: string },
): Promise<{ paymentId: string; open: string; paymentState: PaymentState }> {
  const cents = toCents(input.amount)
  if (cents === 0n) throw new InvoiceError('invalid', 'a payment of 0 is no payment')
  if (input.paidOn > todayOf(deps)) throw new InvoiceError('invalid', 'a payment is entered once it was made: the date is in the future')
  return change(deps, async (tx) => {
    const r = await lock(tx, id)
    if (r.status === 'draft') throw new InvoiceError('invalid', r.direction === 'out' ? 'finish the invoice first' : 'record the invoice first')
    if (r.status === 'cancelled') throw new InvoiceError('already', 'this invoice is cancelled')
    if (r.kind === 'cancellation' && cents > 0n) throw new InvoiceError('invalid', 'money back to the customer is a negative amount')
    const [p] = rows<{ id: string }>(
      await tx.execute(sql`INSERT INTO invoice_payments (invoice_id, paid_on, amount_cents, account, note, created_by)
        VALUES (${id}, ${input.paidOn}::date, ${cents.toString()}::bigint, ${input.account}, ${input.note?.trim() || null}, ${j(actor)}) RETURNING id`),
    )
    if (!p) throw new Error('invoice_payments insert returned no row')
    await event(tx, actor, 'paid', id, { paymentId: p.id, paidOn: input.paidOn, amount: fromCents(cents), account: input.account, note: input.note?.trim() || null })
    const after = toItem(await load(tx, id), todayOf(deps))
    return { paymentId: p.id, open: after.open, paymentState: after.paymentState }
  })
}

export async function reversePayment(deps: InvoiceDeps, actor: BooksActor, paymentId: string, reason: string): Promise<{ invoiceId: string }> {
  if (!reason.trim()) throw new InvoiceError('invalid', 'a reason is required')
  return change(deps, async (tx) => {
    const [p] = rows<{ invoice_id: string; paid_on: string; amount_cents: string; account: string; reverses_id: string | null }>(
      await tx.execute(sql`SELECT invoice_id, paid_on::text AS paid_on, amount_cents, account, reverses_id FROM invoice_payments WHERE id = ${paymentId}`),
    )
    if (!p) throw new InvoiceError('not_found', `payment ${paymentId} not found`)
    if (p.reverses_id) throw new InvoiceError('invalid', 'this entry already takes a payment back; enter the payment again instead')
    await lock(tx, p.invoice_id)
    const [done] = rows<{ id: string }>(await tx.execute(sql`SELECT id FROM invoice_payments WHERE reverses_id = ${paymentId}`))
    if (done) throw new InvoiceError('already', 'this payment was already taken back')
    await tx.execute(sql`INSERT INTO invoice_payments (invoice_id, paid_on, amount_cents, account, note, reverses_id, created_by)
      VALUES (${p.invoice_id}, ${p.paid_on}::date, ${(-BigInt(p.amount_cents)).toString()}::bigint, ${p.account}, ${reason.trim()}, ${paymentId}, ${j(actor)})`)
    await event(tx, actor, 'payment_reversed', p.invoice_id, { paymentId, reason: reason.trim() })
    return { invoiceId: p.invoice_id }
  })
}

export async function setFiled(deps: InvoiceDeps, actor: BooksActor, ids: string[], filed: boolean): Promise<{ changed: number }> {
  return change(deps, async (tx) => {
    let changed = 0
    // One order for everyone, so two people marking overlapping sets cannot deadlock.
    for (const id of [...new Set(ids)].sort()) {
      const r = await lock(tx, id)
      if (r.status === 'draft') throw new InvoiceError('invalid', 'a draft cannot be marked as filed')
      if ((r.filed_at !== null) === filed) continue
      await tx.execute(sql`UPDATE invoices SET filed_at = ${filed ? sql`now()` : sql`NULL`}, filed_by = ${filed ? j(actor) : sql`NULL`}, updated_at = now() WHERE id = ${id}`)
      await event(tx, actor, filed ? 'filed' : 'unfiled', id, {})
      changed++
    }
    return { changed }
  })
}
