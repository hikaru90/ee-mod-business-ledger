import type { Actions, PageServerLoad } from 'eigen-sdk/official/ui/types'
import { fail } from '@sveltejs/kit'
import {
  ARCHIVED_CLASSES,
  DOC_TYPES,
  DOCUMENT_STATUSES,
  HOLD_REASONS,
  lawByClass,
  type ArchivedClass,
  type ArchiveHold,
  type ArchiveListItem,
  type ArchiveSettings,
  type LawAnswer,
  type LedgerStatus,
} from '../../../../archive/types'
import { archiveRefusal as failed, formText as text, isDenied, ledgerIncluded, member, personRun } from '../../../../ui/page-server'

/**
 * Business ledger › Archive (GoBD): the company's documents, kept unchanged for their legal period.
 * Every read and write runs through the archive.* registry tools as the signed-in person (personRun),
 * so the CLI and the agent reach the same and every change is a logged tool call. A member sees what
 * the tools let them see; the owner's and admins' reads (holds, settings, the chain's status, the
 * plan) are only asked for the owner and admins.
 */

type Counts = { year: number; retentionClass: ArchivedClass; status: 'active' | 'voided'; count: number }[]
type VerifyResult = {
  ledger: { ok: true; count: number } | { ok: false; count: number; firstBadSeq: number; reason: string }
  blobs: { ok: boolean; checked: number; bad: { sha256: string; reason: string }[] }
}

async function readOrRefused<T>(run: () => Promise<T>): Promise<T | null> {
  try {
    return await run()
  } catch (err) {
    if (isDenied(err)) return null
    throw err
  }
}

const oneOf = <T extends string>(all: readonly T[], v: string | null): T | undefined =>
  v !== null && (all as readonly string[]).includes(v) ? (v as T) : undefined

export const load = (async (event) => {
  await event.parent()
  const user = await member(event.locals)
  const manage = user.admin

  const sp = event.url.searchParams
  const yearText = sp.get('year')
  const filters = {
    year: yearText && /^\d{4}$/.test(yearText) ? Number(yearText) : undefined,
    retentionClass: oneOf(ARCHIVED_CLASSES, sp.get('class')),
    status: oneOf(DOCUMENT_STATUSES, sp.get('status')),
    q: sp.get('q')?.trim() || undefined,
    cursor: sp.get('cursor') || undefined,
  }

  const [list, law, counts, status, holds, settings, plan] = await Promise.all([
    personRun<{ items: ArchiveListItem[]; nextCursor: string | null }>(user, 'archive.list', {
      ...(filters.year !== undefined ? { year: filters.year } : {}),
      ...(filters.retentionClass ? { retentionClass: filters.retentionClass } : {}),
      ...(filters.status ? { status: filters.status } : {}),
      ...(filters.q ? { q: filters.q } : {}),
      ...(filters.cursor ? { cursor: filters.cursor } : {}),
      limit: 50,
    }),
    personRun<LawAnswer>(user, 'archive.law', {}).then(lawByClass),
    readOrRefused(() => personRun<{ counts: Counts }>(user, 'archive.counts', {}).then((r) => r.counts)),
    manage ? personRun<LedgerStatus>(user, 'ledger.status', {}) : null,
    manage ? personRun<{ holds: ArchiveHold[] }>(user, 'archive.holds', { active: true }).then((r) => r.holds) : null,
    manage ? personRun<ArchiveSettings>(user, 'archive.settings', {}) : null,
    // Whether the plan includes the ledger is the owner's and admins' read; for a member the upload says so itself.
    manage ? ledgerIncluded(user) : null,
  ])

  // The years to filter by: every year the archive holds (counts), or, when counts are not this person's
  // to read, the years of the documents on this page.
  const yearsOf = counts ? counts.map((c) => c.year) : list.items.map((i) => Number((i.documentDate ?? i.receivedAt).slice(0, 4)))
  const years = [...new Set(yearsOf)].sort((a, b) => b - a)
  const archive = status?.ledgers.find((l) => l.ledger === 'archive') ?? null

  return {
    manage,
    filters: { year: filters.year ?? null, retentionClass: filters.retentionClass ?? null, status: filters.status ?? null, q: filters.q ?? '' },
    items: list.items,
    nextCursor: list.nextCursor,
    years,
    law,
    docTypes: DOC_TYPES,
    holdReasons: HOLD_REASONS,
    chain: status ? { witnessing: status.witnessing, archive } : null,
    holds,
    settings,
    ledgerIncluded: plan,
  }
}) satisfies PageServerLoad

export const actions = {
  put: async ({ request, locals }) => {
    const user = await member(locals)
    const form = await request.formData()
    const file = form.get('file')
    if (!(file instanceof File) || file.size === 0) return fail(400, { action: 'put', kind: 'error' as const, error: 'missing_file' })
    const retentionClass = oneOf(ARCHIVED_CLASSES, text(form, 'retentionClass'))
    const docType = oneOf(DOC_TYPES, text(form, 'docType'))
    if (!retentionClass || !docType) return fail(400, { action: 'put', kind: 'error' as const, error: 'missing_class' })
    const counterparty = text(form, 'counterparty')
    const documentDate = text(form, 'documentDate')
    const number = text(form, 'number')
    const metadata = {
      docType,
      ...(counterparty ? { counterparty: { name: counterparty } } : {}),
      ...(documentDate ? { documentDate } : {}),
      ...(number ? { number } : {}),
    }
    try {
      const out = await personRun<{ documentId: string; number: string; retainUntil: string; existing: boolean }>(user, 'archive.put', {
        filename: file.name,
        mime: file.type || 'application/octet-stream',
        base64: Buffer.from(await file.arrayBuffer()).toString('base64'),
        retentionClass,
        metadata,
      })
      return { action: 'put', put: out }
    } catch (err) {
      return failed('put', err)
    }
  },
  hold: async ({ request, locals }) => {
    const user = await member(locals)
    const form = await request.formData()
    const year = text(form, 'fiscalYear')
    const reason = oneOf(HOLD_REASONS, text(form, 'reason'))
    if (!/^\d{4}$/.test(year) || !reason) return fail(400, { action: 'hold', kind: 'error' as const, error: 'missing_hold' })
    const note = text(form, 'note')
    try {
      await personRun(user, 'archive.hold', { fiscalYear: Number(year), reason, ...(note ? { note } : {}) })
      return { action: 'hold' }
    } catch (err) {
      return failed('hold', err)
    }
  },
  release: async ({ request, locals }) => {
    const user = await member(locals)
    const form = await request.formData()
    const holdId = text(form, 'holdId')
    const reason = text(form, 'reason')
    if (!holdId || !reason) return fail(400, { action: 'release', kind: 'error' as const, error: 'missing_reason', holdId })
    try {
      await personRun(user, 'archive.release', { holdId, reason })
      return { action: 'release' }
    } catch (err) {
      return failed('release', err)
    }
  },
  settings: async ({ request, locals }) => {
    const user = await member(locals)
    const form = await request.formData()
    try {
      await personRun(user, 'archive.set_settings', { financialInstitution: text(form, 'financialInstitution') === 'on' })
      return { action: 'settings' }
    } catch (err) {
      return failed('settings', err)
    }
  },
  verify: async ({ locals }) => {
    const user = await member(locals)
    try {
      const result = await personRun<VerifyResult>(user, 'archive.verify', {})
      return { action: 'verify', verify: { ...result, at: new Date().toISOString() } }
    } catch (err) {
      return failed('verify', err)
    }
  },
} satisfies Actions
