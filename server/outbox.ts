import { randomUUID } from 'node:crypto'
import { sql } from 'drizzle-orm'
import type { ArchiveDocumentMetadata, BooksActor, ModuleBooks } from 'eigen-sdk/official'
import { rows, type Db } from './db'

/**
 * What must reach the core: every change as an entry of its tamper-proof ledger, every finished
 * invoice as a file in its sealed archive. The module's tables and the core's cannot change in one
 * transaction, so a change writes its entry and its archive task here, together with the change
 * itself; `settle` hands them over right after, and the module's tick tries again whatever is left.
 * Handing over twice is harmless: the core knows an entry by its id and a file by its bytes.
 */

type Deps = { db: Db; books: ModuleBooks }
const j = (v: unknown) => sql`${JSON.stringify(v)}::jsonb`

/** Writes the entry in the caller's transaction. */
export async function addEntry(tx: Db, actor: BooksActor, kind: string, subjectId: string | null, payload: unknown): Promise<void> {
  await tx.execute(sql`INSERT INTO ledger_entries (id, actor, kind, subject_id, payload) VALUES (${randomUUID()}, ${j(actor)}, ${kind}, ${subjectId}, ${j(payload)})`)
}

export type PutTask = { filename: string; mime: string; metadata: ArchiveDocumentMetadata; receivedAt: string }

/** The finished invoice's file, exactly as built: archived from here, never built again. */
export async function addPut(tx: Db, actor: BooksActor, invoiceId: string, bytes: Uint8Array, task: PutTask): Promise<void> {
  await tx.execute(sql`INSERT INTO archive_tasks (kind, invoice_id, actor, payload, file) VALUES ('put', ${invoiceId}, ${j(actor)}, ${j(task)}, ${Buffer.from(bytes).toString('base64')})`)
}
export async function addAmend(tx: Db, actor: BooksActor, documentId: string, metadata: ArchiveDocumentMetadata, reason: string): Promise<void> {
  await tx.execute(sql`INSERT INTO archive_tasks (kind, document_id, actor, payload) VALUES ('amend', ${documentId}, ${j(actor)}, ${j({ metadata, reason })})`)
}
export async function addVoid(tx: Db, actor: BooksActor, documentId: string, reason: string): Promise<void> {
  await tx.execute(sql`INSERT INTO archive_tasks (kind, document_id, actor, payload) VALUES ('void', ${documentId}, ${j(actor)}, ${j({ reason })})`)
}

/** The file of a finished invoice that is not in the archive yet. */
export async function pendingFile(db: Db, invoiceId: string): Promise<{ bytes: Uint8Array; mime: string; filename: string } | null> {
  const [t] = rows<{ file: string; payload: PutTask }>(await db.execute(sql`SELECT file, payload FROM archive_tasks WHERE kind = 'put' AND invoice_id = ${invoiceId}`))
  return t ? { bytes: Buffer.from(t.file, 'base64'), mime: t.payload.mime, filename: t.payload.filename } : null
}

/** One hand-over at a time, also across processes: held until the caller's transaction ends. */
export async function lockOutbox(tx: Db): Promise<void> {
  await tx.execute(sql`SELECT pg_advisory_xact_lock(hashtext('business-ledger.outbox'))`)
}

/** Hands over the oldest entry; false when none is left. */
const sendEntry = (deps: Deps): Promise<boolean> =>
  deps.db.transaction(async (tx) => {
    await lockOutbox(tx)
    const [e] = rows<{ id: string; at: Date | string; actor: BooksActor; kind: string; subject_id: string | null; payload: Record<string, unknown> }>(
      await tx.execute(sql`SELECT id, at, actor, kind, subject_id, payload FROM ledger_entries WHERE ledger_seq IS NULL ORDER BY n LIMIT 1`),
    )
    if (!e) return false
    const { seq } = await deps.books.append({ ledger: 'invoices', id: e.id, at: new Date(e.at).toISOString(), actor: e.actor, kind: e.kind, subjectId: e.subject_id, payload: e.payload })
    await tx.execute(sql`UPDATE ledger_entries SET ledger_seq = ${seq} WHERE id = ${e.id}`)
    return true
  })

type Task = { n: string | number; kind: 'put' | 'amend' | 'void'; invoice_id: string | null; document_id: string | null; actor: BooksActor; payload: unknown; file: string | null }

/** Does the next archive task after `after`; its number, or null when none is left. */
async function doTask(deps: Deps, after: number): Promise<{ n: number; error: unknown } | null> {
  const [next] = rows<{ n: string | number }>(await deps.db.execute(sql`SELECT n FROM archive_tasks WHERE n > ${after} ORDER BY n LIMIT 1`))
  if (!next) return null
  const n = Number(next.n)
  try {
    await deps.db.transaction(async (tx) => {
      await lockOutbox(tx)
      const [t] = rows<Task>(await tx.execute(sql`SELECT n, kind, invoice_id, document_id, actor, payload, file FROM archive_tasks WHERE n = ${n}`))
      // Someone else did it while this one waited for the lock.
      if (!t) return
      if (t.kind === 'put') {
        const p = t.payload as PutTask
        const ref = `invoice:${t.invoice_id}`
        const doc = await deps.books.put(t.actor, { ...p, bytes: Buffer.from(t.file!, 'base64'), retentionClass: 'voucher', ref })
        // Found by its bytes: right when an earlier try archived it, wrong when it is another invoice's file.
        if (doc.ref !== ref) throw new Error(`${p.filename}: the archive already holds these bytes as ${doc.number}`)
        await tx.execute(sql`UPDATE invoices SET archive_document_id = ${doc.documentId}, updated_at = now() WHERE id = ${t.invoice_id}`)
      } else if (t.kind === 'amend') {
        const p = t.payload as { metadata: ArchiveDocumentMetadata; reason: string }
        await deps.books.amend(t.actor, t.document_id!, p.metadata, p.reason)
      } else {
        await deps.books.void(t.actor, t.document_id!, (t.payload as { reason: string }).reason)
      }
      await tx.execute(sql`DELETE FROM archive_tasks WHERE n = ${n}`)
    })
    return { n, error: null }
  } catch (error) {
    return { n, error }
  }
}

/**
 * Hands everything over. Entries keep their order, so the first that fails stops the rest; archive
 * tasks stand on their own, so one that fails leaves the others alone. Throws what failed.
 */
export async function settle(deps: Deps): Promise<void> {
  const errors: unknown[] = []
  try {
    while (await sendEntry(deps));
  } catch (err) {
    errors.push(err)
  }
  for (let t = await doTask(deps, 0); t; t = await doTask(deps, t.n)) if (t.error) errors.push(t.error)
  if (errors.length === 1) throw errors[0]
  if (errors.length > 1) throw new AggregateError(errors, `business-ledger: ${errors.length} hand-overs to the core failed: ${errors.map((e) => (e instanceof Error ? e.message : String(e))).join('; ')}`)
}

/** After a change: the change stands whatever happens here; a failure is logged and the tick tries again. */
export async function settleNow(deps: Deps): Promise<void> {
  try {
    await settle(deps)
  } catch (err) {
    console.error('[business-ledger] not handed to the archive or the ledger yet, the next tick tries again:', err)
  }
}
