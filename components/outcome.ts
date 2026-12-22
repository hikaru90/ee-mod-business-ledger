import { m } from '../ui/words'

/** What a page action answered: done, or refused with a kind the page words. */
export type Outcome = { action?: string; kind?: 'plan' | 'denied' | 'blocked' | 'changed' | 'has_payments' | 'unprintable' | 'incomplete' | 'missing_file' | 'wrong_file' | 'error'; error?: string }

export function outcomeText(o: Outcome | null | undefined): string | null {
  if (!o?.kind) return null
  const words: Record<Exclude<NonNullable<Outcome['kind']>, 'error'>, () => string> = {
    plan: m.invoices_plan_refusal,
    denied: m.invoices_denied,
    blocked: m.invoices_blocked,
    changed: m.invoices_changed,
    has_payments: m.invoices_has_payments,
    unprintable: m.invoices_unprintable,
    incomplete: m.invoices_incomplete,
    missing_file: m.invoices_missing_file,
    wrong_file: m.invoices_wrong_file,
  }
  return o.kind === 'error' ? (o.error ?? null) : words[o.kind]()
}
