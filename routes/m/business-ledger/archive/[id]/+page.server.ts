import type { Actions, PageServerLoad } from 'eigen-sdk/official/ui/types'
import { error, fail } from '@sveltejs/kit'
import { toolErrorCode, type ArchiveDocumentMetadata } from 'eigen-sdk/official'
import { ARCHIVED_CLASSES, DOC_TYPES, lawByClass, type ArchiveDocumentDetail, type ArchiveHistory, type LawAnswer } from '../../../../../archive/types'
import { archiveRefusal as failed, formText as text, member, personRun } from '../../../../../ui/page-server'

/**
 * One archived document (Business ledger › Archive): its file, current metadata, renditions, links,
 * the holds covering it and its full history (metadata versions and chain events). Correcting and
 * voiding are the owner's and admins', through archive.amend / archive.void as the
 * signed-in person; the archive itself refuses what the law forbids (a shorter period) and says why.
 */

export const load = (async (event) => {
  await event.parent()
  const user = await member(event.locals)
  const id = event.params.id
  const manage = user.admin
  try {
    const [detail, history, law] = await Promise.all([
      personRun<ArchiveDocumentDetail>(user, 'archive.get', { id }),
      personRun<ArchiveHistory>(user, 'archive.history', { id }),
      personRun<LawAnswer>(user, 'archive.law', {}).then(lawByClass),
    ])
    return { manage, detail, history, law, docTypes: DOC_TYPES, classes: ARCHIVED_CLASSES }
  } catch (err) {
    const code = toolErrorCode(err)
    if (code === 'permission_denied') error(403, (err as Error).message)
    if (code === 'data_not_found' || code === 'invalid_input') error(404, 'Document not found')
    throw err
  }
}) satisfies PageServerLoad

export const actions = {
  amend: async ({ request, locals, params }) => {
    const user = await member(locals)
    const form = await request.formData()
    const reason = text(form, 'reason')
    if (!reason) return fail(400, { action: 'amend', kind: 'error' as const, error: 'missing_reason' })
    const docType = text(form, 'docType')
    if (!(DOC_TYPES as readonly string[]).includes(docType)) return fail(400, { action: 'amend', kind: 'error' as const, error: 'missing_class' })
    const retentionClass = text(form, 'retentionClass')
    const counterparty = text(form, 'counterparty')
    const documentDate = text(form, 'documentDate')
    const number = text(form, 'number')
    // The fields this form does not show (amounts, tags, note …) stay as they are: start from the current version.
    let current: ArchiveDocumentMetadata
    try {
      current = (await personRun<ArchiveDocumentDetail>(user, 'archive.get', { id: params.id })).metadata
    } catch (err) {
      return failed('amend', err)
    }
    const rest: ArchiveDocumentMetadata = { ...current }
    delete rest.counterparty
    delete rest.documentDate
    delete rest.number
    const was = current.counterparty
    const metadata: ArchiveDocumentMetadata = {
      ...rest,
      docType: docType as ArchiveDocumentMetadata['docType'],
      ...(counterparty ? { counterparty: { ...(was ?? {}), name: counterparty } } : {}),
      ...(documentDate ? { documentDate } : {}),
      ...(number ? { number } : {}),
    }
    try {
      await personRun(user, 'archive.amend', {
        id: params.id,
        metadata,
        ...((ARCHIVED_CLASSES as readonly string[]).includes(retentionClass) ? { retentionClass } : {}),
        reason,
      })
      return { action: 'amend' }
    } catch (err) {
      return failed('amend', err)
    }
  },
  void: async ({ request, locals, params }) => {
    const user = await member(locals)
    const form = await request.formData()
    const reason = text(form, 'reason')
    if (!reason) return fail(400, { action: 'void', kind: 'error' as const, error: 'missing_reason' })
    try {
      await personRun(user, 'archive.void', { id: params.id, reason })
      return { action: 'void' }
    } catch (err) {
      return failed('void', err)
    }
  },
} satisfies Actions
