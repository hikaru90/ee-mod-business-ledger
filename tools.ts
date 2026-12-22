import { toolRefusal, type AnyToolErrorCode, type BooksActor, type ToolContext, type ToolDescriptor } from 'eigen-sdk/official'
import { z } from 'zod'
import { LAW } from './invoices/law'
import {
  CATEGORIES,
  DIRECTIONS,
  IN_TREATMENTS,
  inDraftSchema,
  INVOICE_KINDS,
  INVOICE_STATUSES,
  invoiceSettingsSchema,
  OUT_TREATMENTS,
  outDraftSchema,
  PAYMENT_ACCOUNTS,
  PAYMENT_STATES,
  sellerSchema,
  type Direction,
  type InDraft,
  type InvoiceDetail,
  type InvoiceListItem,
  type InvoiceSettings,
  type InvoiceStatus,
  type OutDraft,
  type PaymentAccount,
  type PaymentState,
} from './invoices/types'
// Pure modules (no database): registering the tools touches no server service.
import { EInvoiceError } from './server/einvoice/errors'
import { InvoiceError, type InvoiceErrorCode } from './server/types'

/**
 * Invoices sent and received as registry tools: the Invoices pages, the `ee` CLI and the agent use
 * exactly these. Owner and admins only.
 *
 * What binds the company in its books always waits for a person, in every approval mode
 * (approvalAlways): finishing an invoice, recording one, cancelling one, payments, marking as filed. The
 * agent may prepare all of it. Clef's proposals are proposals: no tool turns one into a value.
 * Taking in new invoices is part of the Professional plan; reading, exporting, payments and
 * cancelling never stop with the plan.
 */
export const INVOICE_TOOL_NAMES = [
  'invoices.list',
  'invoices.get',
  'invoices.file',
  'invoices.law',
  'invoices.settings_get',
  'invoices.settings_set',
  'invoices.draft_create',
  'invoices.draft_update',
  'invoices.discard',
  'invoices.finalize',
  'invoices.cancel',
  'invoices.receive',
  'invoices.suggest',
  'invoices.record_update',
  'invoices.record',
  'invoices.payment_add',
  'invoices.payment_reverse',
  'invoices.set_filed',
  'invoices.export',
] as const

/** Files go through the tools as base64 up to this size; the page downloads larger ones. */
export const INVOICE_FILE_INLINE_MAX = 25 * 1024 * 1024

export type InvoiceSummaryView = { toReview: number; drafts: number; openIn: string; openOut: string; overdueIn: number; overdueOut: number }
export type ApprovedOutView = { customer: string; gross: string; treatment: (typeof OUT_TREATMENTS)[number] }
export type ApprovedInView = { supplier: string; gross: string; treatment: (typeof IN_TREATMENTS)[number]; category: (typeof CATEGORIES)[number] }
export type InvoicesPort = {
  member(userId: string): Promise<{ name: string; admin: boolean } | null>
  /** Throws the plan's refusal unless the plan includes the business ledger. */
  assertLedger(): Promise<void>
  list(input: { direction?: Direction; status?: InvoiceStatus; year?: number; open?: boolean; filed?: boolean; q?: string; limit: number; offset?: number }): Promise<{ items: InvoiceListItem[]; nextOffset: number | null }>
  summary(): Promise<InvoiceSummaryView>
  get(id: string): Promise<InvoiceDetail>
  file(id: string): Promise<{ bytes: Uint8Array; mime: string; filename: string }>
  settings(): Promise<InvoiceSettings>
  setSettings(actor: BooksActor, input: InvoiceSettings): Promise<InvoiceSettings>
  createDraft(actor: BooksActor, input: OutDraft): Promise<{ id: string }>
  updateDraft(actor: BooksActor, id: string, direction: Direction, input: OutDraft | InDraft): Promise<void>
  discard(actor: BooksActor, id: string, reason: string): Promise<void>
  finalize(actor: BooksActor, id: string, approved: ApprovedOutView): Promise<{ number: string; archiveDocumentId: string | null }>
  cancel(actor: BooksActor, id: string, reason: string): Promise<{ newId: string; number: string | null }>
  receive(actor: BooksActor, input: { bytes: Uint8Array; filename: string }): Promise<{ id: string; existing: boolean }>
  suggest(actor: BooksActor, id: string): Promise<void>
  record(actor: BooksActor, id: string, approved: ApprovedInView): Promise<void>
  addPayment(actor: BooksActor, id: string, input: { paidOn: string; amount: string; account: PaymentAccount; note?: string }): Promise<{ paymentId: string; open: string; paymentState: PaymentState }>
  reversePayment(actor: BooksActor, paymentId: string, reason: string): Promise<{ invoiceId: string }>
  setFiled(actor: BooksActor, ids: string[], filed: boolean): Promise<{ changed: number }>
  export(actor: BooksActor, year: number): Promise<{ bytes: Uint8Array; filename: string; invoices: number; openDrafts: number }>
}

// ── Schemas ──────────────────────────────────────────────────────────────────

const uuid = z.string().uuid()
const day = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'a date as YYYY-MM-DD')
const reason = z.string().trim().min(1).max(500)
const person = z.object({ id: z.string(), name: z.string() })
const rateRow = z.object({ rate: z.string(), net: z.string(), tax: z.string(), gross: z.string() })
const finding = z.object({
  code: z.string(),
  level: z.enum(['block', 'warn', 'info']),
  law: z.array(z.string()).describe('Law sheets (invoices.law).'),
  params: z.record(z.string(), z.string()).optional(),
})
const suggestion = z.object({ choice: z.string(), confidence: z.number().nullable(), alternatives: z.array(z.object({ choice: z.string(), probability: z.number() })), decisionId: z.string() })
const item = z.object({
  id: z.string(),
  direction: z.enum(DIRECTIONS),
  kind: z.enum(INVOICE_KINDS),
  status: z.enum(INVOICE_STATUSES),
  number: z.string().nullable(),
  filename: z.string().nullable(),
  counterparty: z.string().nullable(),
  issueDate: z.string().nullable(),
  dueDate: z.string().nullable(),
  currency: z.string(),
  net: z.string(),
  tax: z.string(),
  gross: z.string(),
  paid: z.string(),
  open: z.string(),
  paymentState: z.enum(PAYMENT_STATES),
  overdue: z.boolean(),
  filedAt: z.string().nullable(),
  category: z.enum(CATEGORIES).nullable(),
  archiveDocumentId: z.string().nullable(),
  createdAt: z.string(),
})
const detail = item.extend({
  out: outDraftSchema.nullable(),
  in: inDraftSchema.nullable(),
  seller: sellerSchema.nullable(),
  byRate: z.array(rateRow),
  payments: z.array(
    z.object({ id: z.string(), paidOn: z.string(), amount: z.string(), account: z.enum(PAYMENT_ACCOUNTS), note: z.string().nullable(), reversesId: z.string().nullable(), reversed: z.boolean(), createdAt: z.string(), createdBy: person }),
  ),
  suggestions: z.record(z.string(), suggestion).describe('Clef’s proposals with confidence and alternatives; never the invoice’s values.'),
  findings: z.array(finding).describe('What the checks found on a draft: block stops finishing or recording it.'),
  readFrom: z.enum(['e_invoice', 'pdf_text', 'person']).nullable(),
  cancelsId: z.string().nullable(),
  cancelledById: z.string().nullable(),
  finalizedAt: z.string().nullable(),
  finalizedBy: person.nullable(),
  history: z.array(z.object({ at: z.string(), actor: person, kind: z.string(), payload: z.unknown() })),
})
const fileOut = z.object({ filename: z.string(), mime: z.string(), size: z.number(), base64: z.string() })

const empty = z.object({}).strict()
const idInput = z.object({ id: uuid }).strict()
const listInput = z
  .object({
    direction: z.enum(DIRECTIONS).optional().describe('out = invoices you send, in = invoices you received.'),
    status: z.enum(INVOICE_STATUSES).optional().describe('draft = still to finish (out) or to check and record (in).'),
    year: z.number().int().min(1990).max(2200).optional().describe('Year of the invoice date.'),
    open: z.boolean().optional().describe('true: something is still to be paid; false: nothing.'),
    filed: z.boolean().optional(),
    q: z.string().max(200).optional().describe('Text in the number, the customer or supplier, or the file name.'),
    limit: z.number().int().min(1).max(200).default(100),
    offset: z.number().int().min(0).default(0).describe('nextOffset of the previous page.'),
  })
  .strict()
const draftUpdateInput = z.object({ id: uuid, invoice: outDraftSchema }).strict()
const recordUpdateInput = z.object({ id: uuid, invoice: inDraftSchema }).strict()
// The approval shows these values, so whoever says yes sees what they say yes to; the service refuses when they no longer match.
const finalizeInput = z
  .object({ id: uuid, customer: z.string().describe('The customer’s name, as on the draft.'), gross: z.string().describe('The total, as invoices.get gives it.'), treatment: z.enum(OUT_TREATMENTS) })
  .strict()
const recordInput = z
  .object({ id: uuid, supplier: z.string().describe('The supplier’s name, as on the draft.'), gross: z.string().describe('The total, as invoices.get gives it.'), treatment: z.enum(IN_TREATMENTS), category: z.enum(CATEGORIES) })
  .strict()
const reasonInput = z.object({ id: uuid, reason }).strict()
const receiveInput = z.object({ filename: z.string().trim().min(1).max(255), base64: z.string().min(1).describe('The file’s bytes, base64.') }).strict()
const paymentInput = z
  .object({
    id: uuid,
    paidOn: day.describe('The day the money moved.'),
    amount: z.string().regex(/^-?\d{1,12}\.\d{2}$/).describe('E.g. "1190.00"; in the invoice’s currency. Money going the other way (a refund) is negative.'),
    account: z.enum(PAYMENT_ACCOUNTS),
    note: z.string().trim().max(500).optional(),
  })
  .strict()
const reverseInput = z.object({ paymentId: uuid, reason }).strict()
const filedInput = z.object({ ids: z.array(uuid).min(1).max(500), filed: z.boolean() }).strict()
const exportInput = z.object({ year: z.number().int().min(1990).max(2200) }).strict()

// ── Who is calling, and what is refused ──────────────────────────────────────

const REFUSAL: Record<InvoiceErrorCode, AnyToolErrorCode> = {
  not_found: 'data_not_found',
  invalid: 'invalid_input',
  not_draft: 'data_conflict',
  already: 'data_conflict',
  blocked: 'data_conflict',
  has_payments: 'data_conflict',
  changed: 'data_conflict',
}

async function run<T>(fn: () => Promise<T>): Promise<T> {
  try {
    return await fn()
  } catch (err) {
    if (err instanceof InvoiceError) throw toolRefusal(REFUSAL[err.code], err.message, { invoice: err.code, ...err.details })
    if (err instanceof EInvoiceError) throw toolRefusal('invalid_input', err.message, { invoice: 'e_invoice', eInvoice: err.code })
    throw err
  }
}

async function admin(port: InvoicesPort, ctx: ToolContext): Promise<BooksActor> {
  if (ctx.principal.kind !== 'human') throw toolRefusal('no_person', 'Invoices are handled as a person (their own capability); this call runs as no person.')
  const m = await port.member(ctx.principal.id)
  if (!m?.admin) throw toolRefusal('permission_denied', 'Only the owner or an admin sees and handles the company’s invoices.')
  return { id: ctx.principal.id, name: m.name }
}

const inline = (f: { bytes: Uint8Array; mime: string; filename: string }) => {
  if (f.bytes.byteLength > INVOICE_FILE_INLINE_MAX) throw toolRefusal('invalid_input', 'This file is larger than 25 MB; download it on the invoice’s page.', { invoice: 'too_large' })
  return { filename: f.filename, mime: f.mime, size: f.bytes.byteLength, base64: Buffer.from(f.bytes).toString('base64') }
}

const READ = { roles: ['admin', 'agent'] }
const WRITE = { roles: ['admin'] }
const numberOf = (output: unknown, fallback: string) => (output as { number?: string | null } | undefined)?.number ?? fallback

export function createInvoiceTools(deps: { port: InvoicesPort }): ToolDescriptor[] {
  const { port } = deps
  return [
    // ── Reads ──
    {
      name: 'invoices.list',
      module: 'business-ledger',
      summary:
        'List the company’s invoices, sent (out) and received (in), drafts first, then newest: number, customer or supplier, dates, amounts, what is paid and open, overdue, filed. `summary` counts what waits: received invoices to check, drafts, open and overdue. Filters: direction, status, year, open, filed, q. Owner or admin.',
      auditClass: 'read',
      inputSchema: listInput,
      outputSchema: z.object({
        items: z.array(item),
        nextOffset: z.number().nullable(),
        summary: z.object({ toReview: z.number(), drafts: z.number(), openIn: z.string(), openOut: z.string(), overdueIn: z.number(), overdueOut: z.number() }),
      }),
      permission: READ,
      handler: async (ctx, input) => {
        const i = listInput.parse(input)
        await admin(port, ctx)
        const [page, summary] = await Promise.all([run(() => port.list(i)), port.summary()])
        return { ...page, summary }
      },
    },
    {
      name: 'invoices.get',
      module: 'business-ledger',
      summary:
        'One invoice in full: its fields, totals per VAT rate, payments, history, and on a draft what the checks found (findings, each with its law sheets) and what Clef proposes (suggestions with confidence and alternatives; a person decides). Owner or admin.',
      auditClass: 'read',
      inputSchema: idInput,
      outputSchema: detail,
      permission: READ,
      handler: async (ctx, input) => {
        const i = idInput.parse(input)
        await admin(port, ctx)
        return await run(() => port.get(i.id))
      },
    },
    {
      name: 'invoices.file',
      module: 'business-ledger',
      summary: 'The invoice’s file as base64: the archived original (received) or the PDF with its e-invoice data inside (sent). A draft gives a preview marked as a draft. Up to 25 MB. Owner or admin.',
      auditClass: 'read',
      inputSchema: idInput,
      outputSchema: fileOut,
      permission: READ,
      handler: async (ctx, input) => {
        const i = idInput.parse(input)
        await admin(port, ctx)
        return inline(await run(() => port.file(i.id)))
      },
    },
    {
      name: 'invoices.law',
      module: 'business-ledger',
      summary: 'The law sheets the checks and proposals rely on: statute, its own wording, the official source and the day it was last read there. Information for the person who decides, not advice. Owner or admin.',
      auditClass: 'read',
      inputSchema: empty,
      outputSchema: z.object({ sheets: z.array(z.object({ id: z.string(), ref: z.string(), url: z.string(), readOn: z.string(), quote: z.string() })) }),
      permission: READ,
      handler: async (ctx) => {
        await admin(port, ctx)
        return { sheets: Object.entries(LAW).map(([id, sheet]) => ({ id, ...sheet })) }
      },
    },
    {
      name: 'invoices.settings_get',
      module: 'business-ledger',
      summary: 'The company as printed on its invoices (address, tax number, VAT id, bank), whether it is a small business (§ 19 UStG, charges no VAT), the number prefix and the days to pay. Owner or admin.',
      auditClass: 'read',
      inputSchema: empty,
      outputSchema: invoiceSettingsSchema,
      permission: READ,
      handler: async (ctx) => {
        await admin(port, ctx)
        return await run(() => port.settings())
      },
    },

    // ── Settings and drafts ──
    {
      name: 'invoices.settings_set',
      module: 'business-ledger',
      summary: 'Set the company’s details for its invoices (all of them at once). Applies to drafts and new invoices; finished ones keep what they were printed with. Owner or admin.',
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: () => 'Changed the company’s invoice details',
      inputSchema: invoiceSettingsSchema,
      outputSchema: invoiceSettingsSchema,
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = invoiceSettingsSchema.parse(input)
        const actor = await admin(port, ctx)
        return await run(() => port.setSettings(actor, i))
      },
    },
    {
      name: 'invoices.draft_create',
      module: 'business-ledger',
      summary: `Start an invoice to a customer as a draft: customer, dates, lines (net unit price, VAT rate as "19.00"), and how VAT applies (treatment: ${OUT_TREATMENTS.join(', ')}). Nothing is sent and no number is given yet. Part of the Professional plan. Owner or admin.`,
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: (input) => `Started an invoice to ${(input as OutDraft).customer.name}`,
      inputSchema: outDraftSchema,
      outputSchema: z.object({ id: z.string() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = outDraftSchema.parse(input)
        const actor = await admin(port, ctx)
        await port.assertLedger()
        return await run(() => port.createDraft(actor, i))
      },
    },
    {
      name: 'invoices.draft_update',
      module: 'business-ledger',
      summary: 'Replace a draft invoice’s content (the whole invoice). Refused once it is finished: cancel it and start a new one. Owner or admin.',
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: (input) => `Changed the draft invoice to ${(input as { invoice: OutDraft }).invoice.customer.name}`,
      inputSchema: draftUpdateInput,
      outputSchema: z.object({ id: z.string() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = draftUpdateInput.parse(input)
        const actor = await admin(port, ctx)
        await run(() => port.updateDraft(actor, i.id, 'out', i.invoice))
        return { id: i.id }
      },
    },
    {
      name: 'invoices.discard',
      module: 'business-ledger',
      summary: 'Discard a draft, or a received file that is no invoice, with a reason. The archived file stays in the archive, marked void. A finished or recorded invoice is cancelled instead. Owner or admin.',
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: () => 'Discarded a draft invoice',
      inputSchema: reasonInput,
      outputSchema: z.object({ discarded: z.literal(true) }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = reasonInput.parse(input)
        const actor = await admin(port, ctx)
        await run(() => port.discard(actor, i.id, i.reason))
        return { discarded: true as const }
      },
    },
    {
      name: 'invoices.finalize',
      module: 'business-ledger',
      summary:
        'Finish a draft invoice: it gets the year’s next number, its PDF with the e-invoice data inside goes to the archive, and it never changes again. Name customer, total and treatment: they are what gets approved, and it is refused when the draft no longer matches, or while a check blocks it (data_conflict, details.findings). Sends nothing. Always waits for the owner’s or an admin’s yes.',
      auditClass: 'mutate',
      approvalAlways: true,
      approvalRisk: 'destructive',
      activity: (input, output) => `Finished invoice ${numberOf(output, (input as { id: string }).id)}`,
      inputSchema: finalizeInput,
      outputSchema: z.object({ number: z.string(), archiveDocumentId: z.string().nullable().describe('Its document in the archive; null when the archive takes it a moment later.') }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const { id, ...approved } = finalizeInput.parse(input)
        const actor = await admin(port, ctx)
        await port.assertLedger()
        return await run(() => port.finalize(actor, id, approved))
      },
    },
    {
      name: 'invoices.cancel',
      module: 'business-ledger',
      summary:
        'Cancel a finished or recorded invoice with a reason. Sent: writes a cancellation invoice with its own number and every amount negative (newId, number). Received: the record is marked cancelled and a new draft on the same file opens to do it right (newId); payments are taken back first. Always waits for the owner’s or an admin’s yes.',
      auditClass: 'mutate',
      approvalAlways: true,
      approvalRisk: 'destructive',
      activity: (_input, output) => `Cancelled an invoice ${numberOf(output, '')}`.trim(),
      inputSchema: reasonInput,
      outputSchema: z.object({ newId: z.string(), number: z.string().nullable() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = reasonInput.parse(input)
        const actor = await admin(port, ctx)
        return await run(() => port.cancel(actor, i.id, i.reason))
      },
    },

    // ── Received invoices ──
    {
      name: 'invoices.receive',
      module: 'business-ledger',
      summary:
        'Take in an invoice you received (PDF, XML e-invoice, PNG or JPEG): the file is archived as it came, its fields are read, and Clef proposes what it was for and how VAT applies. It waits as a draft until a person checks and records it. The same file again returns the invoice there is (existing true). Part of the Professional plan. Owner or admin.',
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: (input) => `Took in the invoice ${(input as { filename: string }).filename}`,
      inputSchema: receiveInput,
      outputSchema: z.object({ id: z.string(), existing: z.boolean() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = receiveInput.parse(input)
        const actor = await admin(port, ctx)
        await port.assertLedger()
        const bytes = Buffer.from(i.base64, 'base64')
        if (bytes.byteLength === 0) throw toolRefusal('invalid_input', 'The file is empty (or not base64).')
        return await run(() => port.receive(actor, { bytes, filename: i.filename }))
      },
    },
    {
      name: 'invoices.suggest',
      module: 'business-ledger',
      summary: 'Ask Clef again for its proposals on a draft (sent: how VAT applies; received: also what it was for, and the fields if none were read yet). They appear in invoices.get as suggestions; no field a person filled in changes. Owner or admin.',
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: () => 'Asked for proposals on an invoice',
      inputSchema: idInput,
      outputSchema: z.object({ suggestions: z.record(z.string(), suggestion) }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = idInput.parse(input)
        const actor = await admin(port, ctx)
        await run(() => port.suggest(actor, i.id))
        return { suggestions: (await run(() => port.get(i.id))).suggestions }
      },
    },
    {
      name: 'invoices.record_update',
      module: 'business-ledger',
      summary: `Replace a received invoice’s fields before it is recorded (the whole record): supplier, number, dates, amounts per VAT rate as the document states them, how VAT applies (treatment: ${IN_TREATMENTS.join(', ')}) and what it was for (category: ${CATEGORIES.join(', ')}). Owner or admin.`,
      auditClass: 'mutate',
      approvalRisk: 'internal',
      activity: (input) => `Changed the received invoice from ${(input as { invoice: InDraft }).invoice.supplier?.name ?? 'an unnamed supplier'}`,
      inputSchema: recordUpdateInput,
      outputSchema: z.object({ id: z.string() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = recordUpdateInput.parse(input)
        const actor = await admin(port, ctx)
        await run(() => port.updateDraft(actor, i.id, 'in', i.invoice))
        return { id: i.id }
      },
    },
    {
      name: 'invoices.record',
      module: 'business-ledger',
      summary:
        'Record a received invoice in the books with the fields as they stand; it never changes again. Name supplier, total, treatment and category: they are what gets approved, and it is refused when the draft no longer matches. Also refused (data_conflict, details.findings) while something is missing or does not add up, also until treatment and category are chosen. Always waits for the owner’s or an admin’s yes.',
      auditClass: 'mutate',
      approvalAlways: true,
      approvalRisk: 'destructive',
      activity: () => 'Recorded a received invoice',
      inputSchema: recordInput,
      outputSchema: z.object({ id: z.string() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const { id, ...approved } = recordInput.parse(input)
        const actor = await admin(port, ctx)
        await port.assertLedger()
        await run(() => port.record(actor, id, approved))
        return { id }
      },
    },

    // ── Paid, filed, handed on ──
    {
      name: 'invoices.payment_add',
      module: 'business-ledger',
      summary: 'Enter a payment on a finished or recorded invoice: the day, the amount (part payments are fine) and the account it went through. Moves no money. Returns what is still open. Always waits for the owner’s or an admin’s yes.',
      auditClass: 'mutate',
      approvalAlways: true,
      approvalRisk: 'internal',
      activity: (input) => `Entered a payment of ${(input as { amount: string }).amount}`,
      inputSchema: paymentInput,
      outputSchema: z.object({ paymentId: z.string(), open: z.string(), paymentState: z.enum(PAYMENT_STATES) }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const { id, ...payment } = paymentInput.parse(input)
        const actor = await admin(port, ctx)
        return await run(() => port.addPayment(actor, id, payment))
      },
    },
    {
      name: 'invoices.payment_reverse',
      module: 'business-ledger',
      summary: 'Take back a payment that was entered wrongly, with a reason: a second entry cancels it out, both stay on record. Always waits for the owner’s or an admin’s yes.',
      auditClass: 'mutate',
      approvalAlways: true,
      approvalRisk: 'internal',
      activity: () => 'Took back a payment entry',
      inputSchema: reverseInput,
      outputSchema: z.object({ invoiceId: z.string() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = reverseInput.parse(input)
        const actor = await admin(port, ctx)
        return await run(() => port.reversePayment(actor, i.paymentId, i.reason))
      },
    },
    {
      name: 'invoices.set_filed',
      module: 'business-ledger',
      summary: 'Mark invoices as filed (handed to the tax adviser, or in a tax return), or take the mark off. Always waits for the owner’s or an admin’s yes.',
      auditClass: 'mutate',
      approvalAlways: true,
      approvalRisk: 'internal',
      activity: (input) => {
        const { ids, filed } = input as { ids: string[]; filed: boolean }
        return filed ? `Marked ${ids.length} invoices as filed` : `Took the filed mark off ${ids.length} invoices`
      },
      inputSchema: filedInput,
      outputSchema: z.object({ changed: z.number() }),
      permission: WRITE,
      handler: async (ctx, input) => {
        const i = filedInput.parse(input)
        const actor = await admin(port, ctx)
        return await run(() => port.setFiled(actor, i.ids, i.filed))
      },
    },
    {
      name: 'invoices.export',
      module: 'business-ledger',
      summary: 'A year’s finished and recorded invoices as a ZIP (base64): every document as archived, and tables of invoices, VAT per rate and payments, for a tax adviser, a bookkeeping program or an audit. Up to 25 MB here; the page downloads any size. Owner or admin.',
      auditClass: 'read',
      inputSchema: exportInput,
      outputSchema: fileOut.extend({ invoices: z.number(), openDrafts: z.number() }),
      permission: READ,
      handler: async (ctx, input) => {
        const i = exportInput.parse(input)
        const actor = await admin(port, ctx)
        const r = await run(() => port.export(actor, i.year))
        return { ...inline({ ...r, mime: 'application/zip' }), invoices: r.invoices, openDrafts: r.openDrafts }
      },
    },
  ]
}
