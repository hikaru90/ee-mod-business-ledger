import { readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { FINDING_CODES } from './labels'

it('every finding the checks can make has words', () => {
  const src = readFileSync('invoices/checks.ts', 'utf8') + readFileSync('server/service.ts', 'utf8')
  const made = new Set([...src.matchAll(/(?:block|warn|finding\('\w+')\(?,?\s*\(?'([a-z_]+)'/g)].map((m) => m[1]!))
  made.add('suggestions_unavailable').add('treatment_differs').add('category_differs')
  expect(made.size).toBeGreaterThan(35)
  expect([...made].filter((c) => !FINDING_CODES.includes(c))).toEqual([])
})
