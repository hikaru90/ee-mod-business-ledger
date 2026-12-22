import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { describe, expect, it } from 'vitest'
import type { FinalInvoice } from '../../invoices/types'
import { buildCii } from './cii'
import { CASES, invoice, line } from './fixtures'
import { buildInvoicePdf } from './pdf'

const build = (inv: FinalInvoice) => buildInvoicePdf(inv, buildCii(inv))

/** Text per page as a reader extracts it. */
async function pagesOf(pdf: Uint8Array): Promise<string[]> {
  const task = getDocument({ data: pdf.slice(), verbosity: 0 })
  const doc = await task.promise
  const out: string[] = []
  for (let i = 1; i <= doc.numPages; i++) {
    const { items } = await (await doc.getPage(i)).getTextContent()
    out.push(items.map((t) => ('str' in t ? t.str : '')).join(' ').replace(/\s+/g, ' '))
  }
  await task.destroy()
  return out
}

describe('buildInvoicePdf', () => {
  it('prints everything § 14 Abs. 4 UStG asks for', async () => {
    const [page] = await pagesOf(await build(CASES.standard!))
    for (const s of [
      'Müller & Söhne Digital GmbH', 'Lindenstraße 12', '10969 Berlin', 'Beispiel AG', 'Hauptstraße 5', '80331 München',
      'DE123456789', '37/123/45678', '22.12.2026', 'RE-2026-0042', '01.12.2026', '19.12.2026', 'Umsetzung Website', '12,5 Std.', '6 Tage',
      '28,9907', '6.630,00 €', '86,97 €', 'zzgl. 19 % USt.', '1.259,70 €', 'zzgl. 7 % USt.', '6,09 €', '7.982,76 €', '05.01.2027', 'DE89 3704 0044 0532 0130 00', 'Seite 1 von 1',
    ]) expect(page).toContain(s)
  })

  it.each([
    ['smallBusiness', 'Gemäß § 19 UStG steuerfrei (Kleinunternehmer).'],
    ['reverseCharge', 'Steuerschuldnerschaft des Leistungsempfängers'],
    ['intraEuSupply', 'Steuerfreie innergemeinschaftliche Lieferung'],
    ['export', 'Steuerfreie Ausfuhrlieferung'],
    ['exempt', 'Steuerfrei nach § 4 Nr. 21 UStG.'],
  ])('%s prints its note and no VAT', async (name, note) => {
    const text = (await pagesOf(await build(CASES[name]!))).join(' ')
    expect(text).toContain(note)
    expect(text).not.toMatch(/zzgl\.|plus \d/)
  })

  it('prints both VAT ids and English words on an English invoice', async () => {
    const [page] = await pagesOf(await build(CASES.reverseCharge!))
    for (const s of ['Invoice RE-2026-0042', '22 December 2026', 'FR40303265045', 'DE123456789', 'France', 'Page 1 of 1']) expect(page).toContain(s)
  })

  it('prints a cancellation with its original and no payment request', async () => {
    const [page] = await pagesOf(await build(CASES.cancellation!))
    expect(page).toContain('Stornorechnung RE-2026-0043')
    expect(page).toContain('Rechnung RE-2026-0042 vom 22.12.2026')
    expect(page).toContain('−1.500,00')
    expect(page).not.toContain('Bitte überweisen')
  })

  it('repeats header, table head and page numbers over several pages and loses no line', async () => {
    const pages = await pagesOf(await build(CASES.long!))
    expect(pages.length).toBeGreaterThan(2)
    pages.forEach((p, i) => {
      expect(p).toContain(`Seite ${i + 1} von ${pages.length}`)
      expect(p).toContain('RE-2026-0042')
    })
    expect(pages[1]).toContain('Beschreibung')
    for (let i = 1; i <= 70; i++) expect(pages.join(' ')).toContain(`Position ${i}: `)
  })

  it('splits a description longer than a page, and a word wider than its column', async () => {
    const text = `${'Zeile\n'.repeat(120)}${'x'.repeat(300)}`
    const pages = await pagesOf(await build(invoice({ lines: [line({ description: text })] })))
    expect(pages.length).toBeGreaterThan(1)
    expect(pages.join(' ').match(/Zeile/g)).toHaveLength(120)
    expect(pages.join('').match(/x/g)!.length).toBeGreaterThanOrEqual(300)
  })

  it('gives the same bytes for the same invoice', async () => {
    const [a, b] = [await build(CASES.standard!), await build(CASES.standard!)]
    expect(Buffer.compare(a, b)).toBe(0)
  })

  it('refuses a character the font lacks instead of printing a box', async () => {
    await expect(build(invoice({ lines: [line({ description: 'Party 🎉' })] }))).rejects.toMatchObject({ code: 'unprintable_character' })
  })
})
