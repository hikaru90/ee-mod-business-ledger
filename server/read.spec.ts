import { describe, expect, it } from 'vitest'
import { linesOf } from './pdf-lines'
import { proposeIn, proposeOut, readFile, type AnyDecisionKind, type ClefAnswer, type ReadDeps } from './read'
import { EMPTY_IN } from './service'

const TEXT = `Hetzner Online GmbH   Rechnungsnummer: R0012345678
Industriestr. 25   Rechnungsdatum: 03.12.2026
USt-IdNr. DE812871812   Zahlbar bis 17.12.2026
Server CX22   1.000,00 €
19 % USt   190,00 €
Gesamtbetrag   1.190,00 €`
const RIGHT: Record<string, string> = { supplier: 'Hetzner Online GmbH', number: 'R0012345678', issue_date: '2026-12-03', due_date: '2026-12-17', gross: '1190.00', tax: '190.00' }

/** Clef, answering from exactly the choices it was offered. */
const clef = (right: Record<string, string>) => async (kind: AnyDecisionKind, input: unknown): Promise<ClefAnswer> => {
  const offered = (kind.offer ? kind.offer(input) : kind.criteria) as Record<string, string>
  const i = input as { field: string }
  const choice = Object.keys(offered).find((k) => k !== 'none' && (offered[k] === right[i.field] || offered[k]!.startsWith(`${right[i.field]} (`))) ?? 'none'
  return { choice, confidence: 0.9, distribution: { [choice]: 0.9, none: 0.1 }, decisionId: 'd' }
}
const deps = (over: Partial<ReadDeps> = {}): ReadDeps => ({ readEInvoice: async () => null, pdfLines: async () => TEXT, ask: clef(RIGHT), ...over })
const read = (d: ReadDeps, mime = 'application/pdf') => readFile(d, new Uint8Array([1]), mime, { vatId: 'DE123456789', vatFree: false })

describe('reading a received invoice', () => {
  it('fills the fields Clef picked from the text and works out the amounts', async () => {
    const r = await read(deps())
    expect(r.draft).toMatchObject({ supplier: { name: 'Hetzner Online GmbH', country: 'DE', vatId: 'DE812871812' }, number: 'R0012345678', issueDate: '2026-12-03', dueDate: '2026-12-17', treatment: null, category: null })
    expect(r.draft.amounts).toEqual([{ rate: '19.00', net: '1000.00', tax: '190.00', gross: '1190.00' }])
    expect(r.suggestions.field_gross).toMatchObject({ choice: '1190.00', confidence: 0.9 })
  })
  it('drops amounts that contradict each other instead of bending them', async () => {
    expect((await read(deps({ ask: clef({ ...RIGHT, tax: '1000.00' }) }))).draft.amounts).toEqual([])
  })
  it('takes an e-invoice at its word and asks nothing', async () => {
    const ask = async () => {
      throw new Error('asked')
    }
    const r = await read(deps({ ask, readEInvoice: async () => ({ record: { ...EMPTY_IN, number: 'X' }, problems: ['p'], text: 't' }) }))
    expect(r).toMatchObject({ readFrom: 'e_invoice', draft: { number: 'X' }, problems: ['p'], errors: [] })
  })
  it('leaves a photo or a scan to the person', async () => {
    expect(await read(deps(), 'image/png')).toMatchObject({ readFrom: null, draft: EMPTY_IN })
    expect(await read(deps({ pdfLines: async () => ' \n' }))).toMatchObject({ readFrom: null, draft: EMPTY_IN })
  })
  it('reports it when Clef does not answer', async () => {
    const down = async () => {
      throw new Error('down')
    }
    const r = await read(deps({ ask: down }))
    expect(r.errors.length).toBeGreaterThan(0)
    expect((await proposeIn(down, EMPTY_IN, TEXT, false)).errors).toHaveLength(2)
  })
})

describe('proposals', () => {
  it('carry the choice, how sure, and what else was close', async () => {
    const ask = async (): Promise<ClefAnswer> => ({ choice: 'software', confidence: 0.7, distribution: { software: 0.7, telecom: 0.25, office: 0.01 }, decisionId: 'd1' })
    expect((await proposeIn(ask, EMPTY_IN, TEXT, false)).suggestions.category).toEqual({ choice: 'software', confidence: 0.7, alternatives: [{ choice: 'telecom', probability: 0.25 }], decisionId: 'd1' })
  })
  it('asks nothing about VAT for a small business', async () => {
    const line = { description: 'x', quantity: '1', unit: 'C62' as const, unitPrice: '1', vatRate: '0.00' }
    const draft = { customer: { name: 'A', street: '', postcode: '', city: '', country: 'DE' }, contactId: null, issueDate: '2026-12-01', serviceFrom: '2026-12-01', serviceTo: '2026-12-01', dueDate: null, treatment: 'small_business' as const, language: 'de' as const, lines: [line] }
    expect(await proposeOut(clef({}), draft, true)).toEqual({ suggestions: {}, errors: [] })
  })
})

describe('PDF text as rows', () => {
  it('joins a baseline left to right and marks gaps', () => {
    const it = (str: string, x: number, y: number) => ({ str, transform: [1, 0, 0, 1, x, y], width: str.length * 5, height: 10 })
    expect(linesOf([it('1.190,00', 400, 100), it('Gesamt', 50, 100.5), it('betrag', 80, 100), it('Oben', 50, 700)])).toEqual(['Oben', 'Gesamtbetrag   1.190,00'])
  })
})
