import { openPdf } from './text'

/**
 * A PDF's pages as JPEGs, for a vision model that reads images but no PDF files (Mistral,
 * src/lib/server/llm/llm-client.ts). pdf.js draws on @napi-rs/canvas, its own Node canvas.
 */

/** More pages than one look takes: said, never cut off silently. */
export class PdfTooManyPagesError extends Error {
  constructor(readonly pages: number) {
    super(`This PDF has ${pages} pages; the AI can look at PDFs of up to ${PDF_IMAGE_MAX_PAGES} pages at once. Split it and try again.`)
    this.name = 'PdfTooManyPagesError'
  }
}

export const PDF_IMAGE_MAX_PAGES = 50
/** Long side of a page image in pixels: small print of an A4 page stays readable. */
const LONG_SIDE_PX = 1540

type NodeCanvas = { encode(format: 'jpeg', quality: number): Promise<Buffer> }

export async function pdfPageImages(bytes: Uint8Array): Promise<Buffer[]> {
  const task = await openPdf(bytes)
  try {
    const doc = await task.promise
    if (doc.numPages > PDF_IMAGE_MAX_PAGES) throw new PdfTooManyPagesError(doc.numPages)
    const { createCanvas } = await import('@napi-rs/canvas')
    const out: Buffer[] = []
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n)
      const size = page.getViewport({ scale: 1 })
      const viewport = page.getViewport({ scale: LONG_SIDE_PX / Math.max(size.width, size.height) })
      const canvas = createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height))
      await page.render({ canvas: canvas as unknown as HTMLCanvasElement, viewport, background: 'white' }).promise
      out.push(await (canvas as unknown as NodeCanvas).encode('jpeg', 82))
      page.cleanup()
    }
    return out
  } finally {
    await task.destroy()
  }
}
