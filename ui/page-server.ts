import { error, fail, redirect } from '@sveltejs/kit'
import { pageActions, pageHost, toolErrorCode, toolErrorDetails, toolRefusal, type PageMember } from 'eigen-sdk/official'
import type { ModuleLocals } from 'eigen-sdk/official/ui/types'
import type { Outcome } from '../components/outcome'

/**
 * Shared by the Business ledger's pages: who may be here, running a registry tool as the signed-in
 * person (so the CLI and the agent reach the same), and a refusal in a form the page can word.
 */
export type Person = PageMember & { name: string }

/** A member: the archive shows each person what the tools let them see. */
export async function member(locals: ModuleLocals): Promise<Person> {
  if (!locals.user) throw redirect(302, '/login')
  const m = await pageHost().member(locals.user.id)
  if (!m) error(403, 'Only members of this company see its business ledger.')
  return { ...m, name: locals.user.name }
}

/** The invoices are the owner's and admins'. */
export async function invoiceManager(locals: ModuleLocals): Promise<Person> {
  const m = await member(locals)
  if (!m.admin) error(403, 'Only the owner and admins handle invoices.')
  return m
}

export const personRun = async <T>(user: { id: string }, tool: string, input: unknown): Promise<T> => (await pageActions().runAsPerson(user.id, tool, input)) as T

/** The plan's yes or no to taking in anything new. */
export const ledgerIncluded = async (user: { id: string }): Promise<boolean> => (await personRun<{ ledger: boolean }>(user, 'settings.plan_get', {})).ledger

export const isPlanRefusal = (err: unknown): err is Error => toolErrorCode(err) === 'plan_limit'
export const isDenied = (err: unknown): err is Error => toolErrorCode(err) === 'permission_denied'

const KINDS: Record<string, Outcome['kind']> = { blocked: 'blocked', changed: 'changed', has_payments: 'has_payments' }

export function refusal(action: string, err: unknown) {
  const code = toolErrorCode(err)
  if (code === null) throw err
  if (code === 'plan_limit') return fail(402, { action, kind: 'plan' as const })
  if (code === 'permission_denied') return fail(403, { action, kind: 'denied' as const })
  const d = toolErrorDetails(err) as { invoice?: string; eInvoice?: string } | null
  if (d?.eInvoice === 'unprintable_character' || d?.eInvoice === 'illegal_character') return fail(400, { action, kind: 'unprintable' as const })
  if (d?.invoice && KINDS[d.invoice]) return fail(409, { action, kind: KINDS[d.invoice] })
  // The input did not have the shape of an invoice: an empty or malformed field.
  if (code === 'invalid_input' && !d?.invoice) return fail(400, { action, kind: 'incomplete' as const })
  return fail(400, { action, kind: 'error' as const, error: (err as Error).message })
}

/** A refused archive change: the plan's refusal, a permission refusal, or the archive's own words. */
export function archiveRefusal(action: string, err: unknown) {
  if (toolErrorCode(err) === null) throw err
  const kind = isPlanRefusal(err) ? ('plan' as const) : isDenied(err) ? ('denied' as const) : ('error' as const)
  return fail(kind === 'plan' ? 402 : kind === 'denied' ? 403 : 400, { action, kind, error: (err as Error).message })
}

export const formText = (f: FormData, k: string) => {
  const v = f.get(k)
  return typeof v === 'string' ? v.trim() : ''
}

/** The invoice the editor posts as JSON; its shape is checked by the tool. */
export function postedInvoice(f: FormData): unknown {
  try {
    return JSON.parse(formText(f, 'invoice'))
  } catch {
    throw toolRefusal('invalid_input', 'The posted invoice is not JSON.')
  }
}
