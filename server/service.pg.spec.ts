import { readFileSync } from 'node:fs'
import { randomBytes } from 'node:crypto'
import { join } from 'node:path'
import { booksOf, type BooksActor, type OfficialModuleContext } from 'eigen-sdk/official'
import { memoryBooks } from 'eigen-sdk/official/test-kernel'
import { strFromU8, unzipSync } from 'fflate'
import postgres from 'postgres'
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import type { InDraft, OutDraft } from '../invoices/types'
import { dbOf } from './db'
import { exportYear } from './export'
import { settle } from './outbox'
import * as s from './service'

/**
 * The invoice service on a real Postgres, AS THE MODULE ROLE on its own schema, after this repo's
 * migrations ran in journal order (each split on `--> statement-breakpoint`, as the core's runner does).
 * The core's archive and ledger are the SDK's in-memory books. Needs DATABASE_URL (a role that may create
 * roles and schemas); skipped without it.
 *
 * It works in a role and schema of its own (`mod_business_ledger_spec`), so it never touches a real one.
 */
const url = process.env.DATABASE_URL?.trim()
const ROLE = 'mod_business_ledger_spec'
const MIGRATIONS = join(import.meta.dirname, '../migrations')
const journal = JSON.parse(readFileSync(join(MIGRATIONS, 'meta/_journal.json'), 'utf8')) as { entries: { tag: string }[] }
const actor: BooksActor = { id: 'u_invoice_spec', name: 'Ada' }
const TABLES = ['archive_tasks', 'ledger_entries', 'invoice_payments', 'invoices', 'invoice_counters', 'invoice_settings']
const address = { street: 'Weg 1', postcode: '10115', city: 'Berlin', country: 'DE' }
const DRAFT: OutDraft = {
  customer: { name: 'Kunde AG', ...address }, contactId: null, issueDate: '2026-12-01', serviceFrom: '2026-11-01', serviceTo: '2026-11-30', dueDate: '2026-12-15', treatment: 'standard', language: 'de',
  lines: [{ description: 'Beratung', quantity: '10', unit: 'HUR', unitPrice: '100.00', vatRate: '19.00' }],
}
const YES_OUT = { customer: 'Kunde AG', gross: '1190.00', treatment: 'standard' as const }
const YES_IN = { supplier: 'Host GmbH', gross: '119.00', treatment: 'domestic_vat' as const, category: 'software' as const }
const RECORD: InDraft = {
  supplier: { name: 'Host GmbH', ...address, vatId: 'DE111111111' }, contactId: null, number: 'H-1', issueDate: '2026-12-03', serviceFrom: null, serviceTo: null, dueDate: null, currency: 'EUR',
  amounts: [{ rate: '19.00', net: '100.00', tax: '19.00', gross: '119.00' }], treatment: 'domestic_vat', category: 'software',
}

describe.skipIf(!url)('invoice service (Postgres)', () => {
  let owner: postgres.Sql
  let sql: postgres.Sql
  let books: ReturnType<typeof memoryBooks>
  let deps: s.InvoiceDeps
  let failPdf = false

  async function dropRole() {
    await owner.unsafe(`DROP SCHEMA IF EXISTS "${ROLE}" CASCADE`)
    const [role] = await owner`SELECT 1 FROM pg_roles WHERE rolname = ${ROLE}`
    if (role) await owner.unsafe(`DROP OWNED BY "${ROLE}"; DROP ROLE "${ROLE}"`)
  }
  beforeAll(async () => {
    owner = postgres(url!, { prepare: false, max: 1, onnotice: () => {} })
    await dropRole()
    const password = randomBytes(16).toString('hex')
    await owner.unsafe(`CREATE ROLE "${ROLE}" LOGIN NOINHERIT PASSWORD '${password}'; CREATE SCHEMA "${ROLE}" AUTHORIZATION "${ROLE}"; ALTER ROLE "${ROLE}" SET search_path = "${ROLE}"`)
    const as = new URL(url!)
    as.username = ROLE
    as.password = password
    // The core gives a module two connections.
    sql = postgres(as.toString(), { prepare: false, max: 2, onnotice: () => {} })
    for (const { tag } of journal.entries) {
      const file = readFileSync(join(MIGRATIONS, `${tag}.sql`), 'utf8')
      await sql.begin(async (tx) => {
        for (const part of file.split('--> statement-breakpoint')) if (part.trim()) await tx.unsafe(part)
      })
    }
  })
  async function reset() {
    failPdf = false
    books = memoryBooks([{ ...actor, admin: true }])
    deps = {
      db: dbOf(sql),
      books: booksOf({ moduleId: 'business-ledger', books } as unknown as OfficialModuleContext),
      now: () => new Date('2026-12-22T10:00:00Z'),
      eInvoice: {
        buildXml: (inv) => `<x>${inv.number}</x>`,
        buildPdf: async (inv, xml) => {
          if (failPdf) throw new Error('no pdf')
          return Buffer.from(`%PDF-1.7 ${xml} ${inv.totals.gross}`)
        },
      },
    }
    await sql.begin(async (tx) => {
      for (const t of TABLES) await tx.unsafe(`ALTER TABLE ${t} DISABLE TRIGGER USER`)
      await tx.unsafe(`TRUNCATE ${TABLES.join(', ')}`)
      for (const t of TABLES) await tx.unsafe(`ALTER TABLE ${t} ENABLE TRIGGER USER`)
    })
    await s.setInvoiceSettings(deps, actor, { seller: { name: 'Muster GmbH', ...address, vatId: 'DE123456789', iban: 'DE02120300000000202051' }, smallBusiness: false, numberPrefix: 'RE-', paymentDays: 14 })
  }
  const doc = (id: string | null) => books.documents.find((d) => d.id === id)!
  afterAll(async () => {
    await sql?.end()
    await dropRole()
    await owner.end()
  })
  beforeEach(reset)

  const issued = async (over: Partial<OutDraft> = {}) => {
    const { id } = await s.createOutDraft(deps, actor, { ...DRAFT, ...over })
    return { id, ...(await s.finalizeInvoice(deps, actor, id, YES_OUT)) }
  }
  const received = async (text = 'one') => s.receiveInvoice(deps, actor, { bytes: Buffer.from(`%PDF-1.4 ${text}`), filename: 'r.pdf' })

  it('numbers per year without a gap, also when finishing fails or runs in parallel', async () => {
    expect((await issued()).number).toBe('RE-2026-0001')
    const { id } = await s.createOutDraft(deps, actor, DRAFT)
    failPdf = true
    await expect(s.finalizeInvoice(deps, actor, id, YES_OUT)).rejects.toThrow('no pdf')
    failPdf = false
    expect((await s.getInvoice(deps, id)).status).toBe('draft')
    const drafts = await Promise.all([1, 2, 3].map(() => s.createOutDraft(deps, actor, DRAFT)))
    const numbers = await Promise.all(drafts.map((d) => s.finalizeInvoice(deps, actor, d.id, YES_OUT)))
    expect(numbers.map((n) => n.number).sort()).toEqual(['RE-2026-0002', 'RE-2026-0003', 'RE-2026-0004'])
    expect((await issued({ issueDate: '2027-01-02', dueDate: null })).number).toBe('RE-2027-0001')
    expect(books.entries.filter((e) => e.kind === 'finalized')).toHaveLength(5)
  })

  it('freezes a final invoice, in the service and in the database', async () => {
    const { id, archiveDocumentId } = await issued()
    await expect(s.updateDraft(deps, actor, id, 'out', DRAFT)).rejects.toMatchObject({ code: 'not_draft' })
    await expect(s.discardDraft(deps, actor, id, 'x')).rejects.toMatchObject({ code: 'not_draft' })
    await expect(sql`UPDATE invoices SET gross_cents = 1, net_cents = 1, tax_cents = 0 WHERE id = ${id}`).rejects.toThrow(/never changes again/)
    await expect(sql`DELETE FROM invoices WHERE id = ${id}`).rejects.toThrow(/cannot be deleted/)
    await expect(sql`UPDATE invoice_counters SET last = 0`).rejects.toThrow(/count up/)
    expect(doc(archiveDocumentId).metadata).toMatchObject({ docType: 'invoice_out', number: 'RE-2026-0001', documentDate: '2026-12-01' })
  })

  it('refuses to finish what the checks block, and says why', async () => {
    const { id } = await s.createOutDraft(deps, actor, { ...DRAFT, treatment: 'reverse_charge' })
    await expect(s.finalizeInvoice(deps, actor, id, YES_OUT)).rejects.toMatchObject({ code: 'blocked', details: { findings: expect.arrayContaining([expect.objectContaining({ code: 'vat_not_allowed' })]) } })
  })

  it('refuses when the invoice is not what was approved', async () => {
    const { id } = await s.createOutDraft(deps, actor, DRAFT)
    await expect(s.finalizeInvoice(deps, actor, id, { ...YES_OUT, gross: '1000.00' })).rejects.toMatchObject({ code: 'changed', details: { changed: ['gross'] } })
  })

  it('cancels with a mirrored invoice; what was paid is owed back', async () => {
    const { id } = await issued()
    await s.addPayment(deps, actor, id, { paidOn: '2026-12-10', amount: '500.00', account: 'bank' })
    const c = await s.cancelInvoice(deps, actor, id, 'wrong customer')
    expect(c.number).toBe('RE-2026-0002')
    expect(await s.getInvoice(deps, id)).toMatchObject({ status: 'cancelled', open: '0.00', cancelledById: c.newId })
    expect(await s.getInvoice(deps, c.newId)).toMatchObject({ kind: 'cancellation', status: 'final', gross: '-1190.00', open: '-500.00', cancelsId: id })
    await s.addPayment(deps, actor, c.newId, { paidOn: '2026-12-11', amount: '-500.00', account: 'bank' })
    expect(await s.getInvoice(deps, c.newId)).toMatchObject({ open: '0.00', paymentState: 'paid' })
    await expect(s.cancelInvoice(deps, actor, id, 'again')).rejects.toMatchObject({ code: 'already' })
  })

  it('keeps payments as entries: part, full, too much, taken back', async () => {
    const { id } = await issued()
    expect(await s.getInvoice(deps, id)).toMatchObject({ overdue: true, paymentState: 'open' })
    const p = await s.addPayment(deps, actor, id, { paidOn: '2026-12-10', amount: '190.00', account: 'bank' })
    expect(p).toMatchObject({ open: '1000.00', paymentState: 'partly_paid' })
    expect(await s.addPayment(deps, actor, id, { paidOn: '2026-12-11', amount: '1100.00', account: 'card' })).toMatchObject({ open: '-100.00', paymentState: 'overpaid' })
    await s.reversePayment(deps, actor, p.paymentId, 'typo')
    await expect(s.reversePayment(deps, actor, p.paymentId, 'typo')).rejects.toMatchObject({ code: 'already' })
    const d = await s.getInvoice(deps, id)
    expect(d).toMatchObject({ open: '90.00', paymentState: 'partly_paid' })
    expect(d.payments.map((x) => [x.amount, x.reversed])).toEqual([['190.00', true], ['1100.00', false], ['-190.00', false]])
    await expect(sql`UPDATE invoice_payments SET amount_cents = 1`).rejects.toThrow(/append-only/)
    await expect(s.addPayment(deps, actor, id, { paidOn: '2026-12-23', amount: '1.00', account: 'bank' })).rejects.toMatchObject({ code: 'invalid' })
  })

  it('archives a received file at once, once, and records it only when a person chose', async () => {
    const a = await received()
    expect(await received()).toMatchObject({ id: a.id, existing: true })
    await s.applyRead(deps, actor, a.id, { draft: RECORD, readFrom: 'pdf_text', problems: [] })
    const read = await s.getInvoice(deps, a.id)
    expect(read.in).toMatchObject({ number: 'H-1', treatment: null, category: null })
    await expect(s.recordInvoice(deps, actor, a.id, YES_IN)).rejects.toMatchObject({ code: 'blocked' })
    await s.updateDraft(deps, actor, a.id, 'in', RECORD)
    await s.recordInvoice(deps, actor, a.id, YES_IN)
    const d = await s.getInvoice(deps, a.id)
    expect(d).toMatchObject({ status: 'final', gross: '119.00', counterparty: 'Host GmbH', category: 'software' })
    expect(doc(d.archiveDocumentId).amendments.at(-1)!.metadata).toMatchObject({ number: 'H-1', documentDate: '2026-12-03' })
    const b = await received('two')
    await s.updateDraft(deps, actor, b.id, 'in', RECORD)
    expect((await s.getInvoice(deps, b.id)).findings.map((f) => f.code)).toContain('possible_duplicate')
  })

  it('corrects a recorded invoice through a new record on the same file', async () => {
    const { id } = await received()
    await s.updateDraft(deps, actor, id, 'in', RECORD)
    await s.recordInvoice(deps, actor, id, YES_IN)
    const p = await s.addPayment(deps, actor, id, { paidOn: '2026-12-10', amount: '119.00', account: 'bank' })
    await expect(s.cancelInvoice(deps, actor, id, 'wrong')).rejects.toMatchObject({ code: 'has_payments' })
    await s.reversePayment(deps, actor, p.paymentId, 'wrong invoice')
    const c = await s.cancelInvoice(deps, actor, id, 'wrong category')
    expect(await s.getInvoice(deps, c.newId)).toMatchObject({ status: 'draft', in: { category: 'software' }, gross: '119.00' })
  })

  it('discards a draft, voids its file and keeps the ledger', async () => {
    const { id } = await received()
    const file = (await s.getInvoice(deps, id)).archiveDocumentId!
    await s.discardDraft(deps, actor, id, 'not an invoice')
    await expect(s.getInvoice(deps, id)).rejects.toMatchObject({ code: 'not_found' })
    expect(doc(file).status).toBe('voided')
    expect((await received()).existing).toBe(false)
    await expect(s.receiveInvoice(deps, actor, { bytes: Buffer.from('hello'), filename: 'x.txt' })).rejects.toMatchObject({ code: 'invalid' })
  })

  it('lists, filters, sums and marks as filed', async () => {
    const { id } = await issued()
    await received()
    await s.createOutDraft(deps, actor, DRAFT)
    expect(await s.invoiceSummary(deps)).toEqual({ toReview: 1, drafts: 1, openIn: '0.00', openOut: '1190.00', overdueIn: 0, overdueOut: 1 })
    expect((await s.listInvoices(deps, { open: true, limit: 50 })).items.map((i) => i.id)).toEqual([id])
    expect(await s.setFiled(deps, actor, [id], true)).toEqual({ changed: 1 })
    expect(await s.setFiled(deps, actor, [id], true)).toEqual({ changed: 0 })
    expect((await s.listInvoices(deps, { filed: true, limit: 50 })).items).toHaveLength(1)
    expect((await s.listInvoices(deps, { q: 'kunde', limit: 1 })).nextOffset).toBe(1)
  })

  it('exports a year: every document unchanged, one row per invoice, rate and payment', async () => {
    const out = await issued()
    await s.addPayment(deps, actor, out.id, { paidOn: '2026-12-20', amount: '190.00', account: 'bank' })
    const { id } = await received()
    const name = '=Host; "GmbH"'
    await s.updateDraft(deps, actor, id, 'in', { ...RECORD, supplier: { ...RECORD.supplier!, name } })
    await s.recordInvoice(deps, actor, id, { ...YES_IN, supplier: name })
    await s.createOutDraft(deps, actor, DRAFT)
    const zip = await exportYear(deps, actor, 2026)
    expect(zip).toMatchObject({ filename: 'rechnungen-2026.zip', invoices: 2, openDrafts: 1 })
    const files = unzipSync(zip.bytes)
    const names = Object.keys(files)
    expect(names.filter((n) => n.startsWith('Ausgangsrechnungen/'))).toHaveLength(1)
    const incoming = names.find((n) => n.startsWith('Eingangsrechnungen/'))!
    expect(strFromU8(files[incoming])).toBe('%PDF-1.4 one')
    const rows = (n: string) => strFromU8(files[n]).replace('\uFEFF', '').trim().split('\r\n')
    expect(rows('rechnungen.csv')).toHaveLength(3)
    // A name a spreadsheet would run as a formula stays text.
    expect(rows('rechnungen.csv').join('\n')).toContain('"\'=Host; ""GmbH"""')
    expect(rows('steuersaetze.csv')).toHaveLength(3)
    expect(rows('zahlungen.csv')[1]).toContain('2026-12-20;190,00;EUR;bank')
    await expect(exportYear(deps, actor, 1999)).rejects.toMatchObject({ code: 'not_found' })
  })

  describe('when the core is away', () => {
    beforeEach(() => void vi.spyOn(console, 'error').mockImplementation(() => {}))

    it('a finished invoice stands, its file can be opened, and the next tick hands both over once', async () => {
      const { id } = await s.createOutDraft(deps, actor, DRAFT)
      const before = books.entries.length
      books.failNext(100)
      const done = await s.finalizeInvoice(deps, actor, id, YES_OUT)
      expect(done).toEqual({ number: 'RE-2026-0001', archiveDocumentId: null })
      const file = await s.invoiceFile(deps, id)
      expect(strFromU8(file.bytes)).toContain('%PDF-1.7 <x>RE-2026-0001</x>')
      expect(books.documents).toHaveLength(0)
      await expect(settle(deps)).rejects.toThrow('the core is away')
      books.failNext(0)
      await settle(deps)
      await settle(deps)
      const d = await s.getInvoice(deps, id)
      expect(Buffer.from(doc(d.archiveDocumentId).bytes)).toEqual(Buffer.from(file.bytes))
      expect(books.documents).toHaveLength(1)
      expect(books.entries.slice(before).map((e) => e.kind)).toEqual(['finalized'])
      expect((await sql`SELECT count(*)::int AS n FROM archive_tasks`)[0]!.n).toBe(0)
    })

    it('takes no received file it could not archive', async () => {
      books.failNext(100)
      await expect(received()).rejects.toThrow('the core is away')
      expect((await s.listInvoices(deps, { limit: 50 })).items).toHaveLength(0)
      books.failNext(0)
      expect((await received()).existing).toBe(false)
    })

    it('hands over what a crash left between archiving and noting it, without a second document', async () => {
      const { id } = await s.createOutDraft(deps, actor, DRAFT)
      books.failNext(100)
      await s.finalizeInvoice(deps, actor, id, YES_OUT)
      books.failNext(0)
      // The core archived the file, then the process died before the module noted the document.
      const file = await s.invoiceFile(deps, id)
      const put = await deps.books.put(actor, { bytes: file.bytes, filename: file.filename, mime: file.mime, retentionClass: 'voucher', metadata: { docType: 'invoice_out' }, ref: `invoice:${id}`, receivedAt: '2026-12-22T10:00:00Z' })
      await settle(deps)
      expect((await s.getInvoice(deps, id)).archiveDocumentId).toBe(put.documentId)
      expect(books.documents).toHaveLength(1)
    })

    it('never drops a file that is not archived yet', async () => {
      const { id } = await s.createOutDraft(deps, actor, DRAFT)
      books.failNext(100)
      await s.finalizeInvoice(deps, actor, id, YES_OUT)
      await expect(sql`DELETE FROM archive_tasks`).rejects.toThrow()
      books.failNext(0)
    })
  })
})
