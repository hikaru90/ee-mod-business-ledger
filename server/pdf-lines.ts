import { openPdf, PdfPasswordError } from 'eigen-sdk/official/office/pdf/text'

type Item = { str: string; transform: number[]; width: number; height: number }

/**
 * One page's text as the rows a reader sees: pieces on one baseline make a line, left to right, with
 * three spaces where the page has a gap (columns, a label and its amount at the right edge).
 */
export function linesOf(items: readonly Item[]): string[] {
  const rows: { y: number; items: Item[] }[] = []
  for (const it of items) {
    if (!it.str.trim()) continue
    const y = it.transform[5]!
    const row = rows.find((r) => Math.abs(r.y - y) <= Math.max(2, it.height * 0.3))
    if (row) row.items.push(it)
    else rows.push({ y, items: [it] })
  }
  return rows
    .sort((a, b) => b.y - a.y)
    .map(({ items: row }) => {
      let line = ''
      let end: number | null = null
      for (const it of row.sort((a, b) => a.transform[4]! - b.transform[4]!)) {
        const x = it.transform[4]!
        const size = it.height || 10
        if (end !== null) line += x - end > size * 1.5 ? '   ' : x - end > size * 0.15 ? ' ' : ''
        line += it.str
        end = x + it.width
      }
      return line.trim()
    })
}

/** The first pages are enough: an invoice names itself on the first and totals on one of the next. */
const MAX_PAGES = 6

export async function pdfLines(bytes: Uint8Array): Promise<string> {
  const task = await openPdf(bytes)
  try {
    const doc = await task.promise
    const out: string[] = []
    for (let n = 1; n <= Math.min(doc.numPages, MAX_PAGES); n++) {
      const page = await doc.getPage(n)
      const content = await page.getTextContent()
      out.push(...linesOf(content.items.filter((i) => 'str' in i) as unknown as Item[]))
      page.cleanup()
    }
    return out.join('\n')
  } finally {
    await task.destroy()
  }
}

/** Why a PDF's text cannot be read, when the file is the reason: locked, or no valid PDF. Else null. */
export function unreadable(err: unknown): 'password_protected' | 'unreadable_pdf' | null {
  if (err instanceof PdfPasswordError) return 'password_protected'
  return err instanceof Error && err.name === 'InvalidPDFException' ? 'unreadable_pdf' : null
}
