import { redirect } from '@sveltejs/kit'
import type { PageServerLoad } from 'eigen-sdk/official/ui/types'
import { member } from '../../../ui/page-server'

/** The Business ledger opens on the invoices; a member who may not see them starts at the archive. */
export const load = (async ({ locals, parent }) => {
  await parent()
  throw redirect(303, (await member(locals)).admin ? '/m/business-ledger/invoices' : '/m/business-ledger/archive')
}) satisfies PageServerLoad
