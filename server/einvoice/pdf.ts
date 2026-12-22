import type { Color, PDFFont, PDFPage } from 'pdf-lib'
import { createHash } from 'node:crypto'
import fontkit from '@pdf-lib/fontkit'
import { AFRelationship, PDFDocument, PDFHexString, PDFName, PDFString, rgb } from 'pdf-lib/dist/pdf-lib.esm.js'
import { fromCents, lineNet } from '../../invoices/money'
import type { FinalInvoice } from '../../invoices/types'
import { EInvoiceError } from './errors'
// Inlined into the server bundle as data URLs: no path to resolve at run time, in tests or in production.
import regularUrl from './fonts/Inter-Regular.ttf?inline'
import semiBoldUrl from './fonts/Inter-SemiBold.ttf?inline'
import { assertIssuable } from './guard'
import { srgbIcc } from './icc'
import { cancellationText, pageText, paymentText, printDay, printMoney, printNumber, printPrice, printQuantity, printRate, vatLine, WORDS } from './texts'
import { printedVatNotes } from './vat'
import { facturXXmp } from './xmp'

const PRODUCER = 'eigenEnterprise'
export const XML_NAME = 'factur-x.xml'

// A4 in points, DIN 5008 form B: address window 45 mm from the top, text from 25 mm to 190 mm.
const PAGE = { width: 595.28, height: 841.89 }
const FOOT_MARGIN = 34
const LEFT = 70.87
const RIGHT = PAGE.width - 56.69
const WIDTH = RIGHT - LEFT
const WINDOW_TOP = 128
const INFO_LEFT = 338
const CONTINUED_TOP = 92

const INK = rgb(0.1, 0.1, 0.11)
const MUTED = rgb(0.42, 0.42, 0.44)
const LINE = rgb(0.86, 0.86, 0.87)

type Style = { font: PDFFont; size: number; lead: number; color: Color }

/** The printed invoice with its XML inside: PDF/A-3b, Factur-X. The same input gives the same bytes. */
export async function buildInvoicePdf(inv: FinalInvoice, xml: string): Promise<Uint8Array> {
  assertIssuable(inv)
  const doc = await PDFDocument.create({ updateMetadata: false })
  doc.registerFontkit(fontkit)
  const embed = (url: string, name: string, tnum: boolean) => doc.embedFont(url, { subset: true, customName: name, features: { tnum } })
  const regular = await embed(regularUrl, 'EEINVR+Inter-Regular', false)
  // Figures of one width, so amounts line up under each other. Only for amounts: it widens hyphens too.
  const figures = await embed(regularUrl, 'EEINVF+Inter-Regular', true)
  const semiBold = await embed(semiBoldUrl, 'EEINVS+Inter-SemiBold', false)
  drawInvoice(doc, inv, { regular, figures, semiBold })
  await describe(doc, inv, xml)
  return doc.save({ useObjectStreams: false, addDefaultPage: false, updateFieldAppearances: false })
}

// ── page content ───────────────────────────────────────────────────────────

/** What fonts print: composed characters, plain spaces for tabs, no invisible formatting characters. */
const printable = (s: string) => s.normalize('NFC').replace(/\r\n?/g, '\n').replace(/\t/g, ' ').replace(/[\u00AD\u200B-\u200F\u2060\uFEFF]/g, '')

const covered = new WeakMap<PDFFont, Set<number>>()
function assertCovered(text: string, font: PDFFont): void {
  let set = covered.get(font)
  if (!set) covered.set(font, (set = new Set(font.getCharacterSet())))
  for (const c of text) if (!set.has(c.codePointAt(0)!)) throw new EInvoiceError('unprintable_character', `"${c}" in "${text.slice(0, 60)}" is not in the invoice font`)
}

/** Breaks text into lines that fit; a word wider than the column breaks inside the word. */
function wrap(raw: string, style: Pick<Style, 'font' | 'size'>, width: number): string[] {
  const fits = (s: string) => style.font.widthOfTextAtSize(s, style.size) <= width
  const out: string[] = []
  for (const paragraph of printable(raw).split('\n')) {
    assertCovered(paragraph, style.font)
    let line = ''
    for (const word of paragraph.split(/ +/)) {
      const longer = line ? `${line} ${word}` : word
      if (fits(longer)) { line = longer; continue }
      if (line) out.push(line)
      line = ''
      for (const c of word) {
        if (line && !fits(line + c)) { out.push(line); line = '' }
        line += c
      }
    }
    out.push(line)
  }
  return out
}

function drawInvoice(doc: PDFDocument, inv: FinalInvoice, { regular, figures, semiBold }: Record<'regular' | 'figures' | 'semiBold', PDFFont>): void {
  const { invoice: d, seller, totals } = inv
  const lang = d.language
  const w = WORDS[lang]
  const cancels = inv.kind === 'cancellation' ? inv.cancels! : null
  const title = `${cancels ? w.cancellation : w.invoice} ${inv.number}`

  const style = (size: number, lead: number, font = regular, color = INK): Style => ({ font, size, lead, color })
  const body = style(9.5, 14)
  const strong = style(9.5, 14, semiBold)
  const cell = style(9, 13)
  const cellAmount = style(9, 13, figures)
  const bodyAmount = style(9.5, 14, figures)
  const small = style(8, 11.5, regular, MUTED)
  const foot = style(7.5, 10.5, regular, MUTED)

  // The footer is measured first: how far down a page may be filled depends on it.
  const colWidth = (WIDTH - 2 * 14) / 3
  const present = (...parts: (string | undefined | false)[]) => parts.filter((p): p is string => Boolean(p))
  const footer = [
    present(seller.name, seller.street, `${seller.postcode} ${seller.city}`, seller.country !== 'DE' && seller.country),
    present(seller.contactName, seller.phone, seller.email, seller.vatId && `${w.vatId} ${seller.vatId}`, seller.taxNumber && `${w.taxNumber} ${seller.taxNumber}`),
    present(seller.bankName, seller.iban && `IBAN ${groupIban(seller.iban)}`, seller.bic && `BIC ${seller.bic}`),
  ].map((texts) => texts.flatMap((t) => wrap(t, foot, colWidth)))
  const register = seller.registerInfo ? wrap(seller.registerInfo, foot, WIDTH) : []
  const footerRows = Math.max(...footer.map((c) => c.length)) + (register.length ? register.length + 0.4 : 0)
  const footerTop = PAGE.height - FOOT_MARGIN - footerRows * foot.lead
  const bottom = footerTop - 18

  const pages: PDFPage[] = []
  let page!: PDFPage
  let y = 0 // from the top edge down to where the next line begins
  const text = (s: string, x: number, top: number, st: Style, align: 'left' | 'right' = 'left', on = page) => {
    if (!s) return
    const t = printable(s)
    assertCovered(t, st.font)
    on.drawText(t, { x: align === 'right' ? x - st.font.widthOfTextAtSize(t, st.size) : x, y: PAGE.height - top - st.size, size: st.size, font: st.font, color: st.color })
  }
  const rule = (top: number, from = LEFT, color = LINE, on = page) => on.drawLine({ start: { x: from, y: PAGE.height - top }, end: { x: RIGHT, y: PAGE.height - top }, thickness: 0.6, color })
  const newPage = () => {
    page = doc.addPage([PAGE.width, PAGE.height])
    pages.push(page)
    if (pages.length > 1) {
      const heading = wrap(title, small, WIDTH / 2 - 10)
      heading.forEach((t, i) => text(t, LEFT, 48 + i * small.lead, small))
      text(wrap(seller.name, small, WIDTH / 2 - 10)[0]!, RIGHT, 48, small, 'right')
      y = Math.max(CONTINUED_TOP, 48 + heading.length * small.lead + 16)
    }
  }
  /** Starts a new page unless `height` still fits. */
  const room = (height: number) => { if (y + height > bottom) newPage() }
  const flow = (s: string, st: Style, x = LEFT, width = WIDTH) => {
    for (const t of wrap(s, st, width)) {
      room(st.lead)
      text(t, x, y, st)
      y += st.lead
    }
  }

  // ── first page: sender, address, facts ──
  newPage()
  const sellerName = style(13, 17, semiBold)
  wrap(seller.name, sellerName, WIDTH).slice(0, 3).forEach((t, i) => text(t, LEFT, 48 + i * sellerName.lead, sellerName))

  const from = style(7, 9, regular, MUTED)
  let left = WINDOW_TOP
  for (const t of wrap(`${seller.name} · ${seller.street} · ${seller.postcode} ${seller.city}`, from, 240)) { text(t, LEFT, left, from); left += from.lead }
  left += 9
  const c = d.customer
  // An address abroad names the country; the ISO code is what the invoice knows.
  for (const t of present(c.name, c.street, `${c.postcode} ${c.city}`.trim(), c.country !== seller.country && countryName(c.country, lang)).flatMap((s) => wrap(s, body, 240))) {
    text(t, LEFT, left, body)
    left += body.lead
  }

  const oneDay = d.serviceFrom === d.serviceTo
  const facts: [string, string][] = [
    [w.number, inv.number],
    [w.issued, printDay(d.issueDate, lang)],
    ...(cancels ? [[w.cancels, cancels.number], [w.cancelsIssued, printDay(cancels.issueDate, lang)]] as [string, string][] : []),
    oneDay ? [w.service, printDay(d.serviceFrom, lang)] : [w.period, `${printDay(d.serviceFrom, lang)} – ${printDay(d.serviceTo, lang)}`],
    ...(!cancels && d.dueDate ? [[w.due, printDay(d.dueDate, lang)]] as [string, string][] : []),
    ...(c.reference ? [[w.reference, c.reference]] as [string, string][] : []),
    ...(c.vatId ? [[w.customerVatId, c.vatId]] as [string, string][] : c.taxNumber ? [[w.customerTaxNumber, c.taxNumber]] as [string, string][] : []),
  ]
  let right = WINDOW_TOP
  for (const [label, value] of facts) {
    text(label, INFO_LEFT, right + 0.5, style(8.5, 13.5, regular, MUTED))
    for (const t of wrap(value, cell, RIGHT - INFO_LEFT - 84)) { text(t, RIGHT, right, cell, 'right'); right += cell.lead }
    right += 2.5
  }

  y = Math.max(left, right, 256) + 22
  flow(title, style(17, 23, semiBold))
  y += 8
  if (cancels) { flow(cancellationText(cancels.number, cancels.issueDate, lang), body); y += 6 }
  if (d.intro) { flow(d.intro, body); y += 6 }

  // ── lines ──
  const vatColumn = d.treatment === 'standard'
  const rows = d.lines.map((l, i) => ({
    position: String(i + 1),
    description: l.description,
    quantity: printQuantity(l.quantity, l.unit, lang),
    unitPrice: printPrice(l.unitPrice, lang),
    vat: printRate(l.vatRate, lang),
    amount: printNumber(fromCents(lineNet(l)), lang),
  }))
  const measured = (key: 'position' | 'quantity' | 'unitPrice' | 'vat' | 'amount') =>
    Math.max(small.font.widthOfTextAtSize(w[key], small.size), ...rows.map((r) => cellAmount.font.widthOfTextAtSize(r[key], cellAmount.size)))
  const GAP = 14
  const xAmount = RIGHT
  const xVat = xAmount - measured('amount') - GAP
  const xPrice = vatColumn ? xVat - measured('vat') - GAP : xVat
  const xQuantity = xPrice - measured('unitPrice') - GAP
  const xDescription = LEFT + measured('position') + 10
  const descriptionWidth = xQuantity - measured('quantity') - GAP - xDescription

  const tableHead = () => {
    text(w.position, LEFT, y, small)
    text(w.description, xDescription, y, small)
    text(w.quantity, xQuantity, y, small, 'right')
    text(w.unitPrice, xPrice, y, small, 'right')
    if (vatColumn) text(w.vat, xVat, y, small, 'right')
    text(w.amount, xAmount, y, small, 'right')
    y += small.lead + 4
    rule(y, LEFT, MUTED)
    y += 7
  }
  const HEAD = small.lead + 11
  y += 8
  room(HEAD + 2 * cell.lead + 12)
  tableHead()
  for (const r of rows) {
    const texts = wrap(r.description, cell, descriptionWidth)
    if (y + Math.min(texts.length, 2) * cell.lead + 6 > bottom) { newPage(); tableHead() }
    text(r.position, LEFT, y, cell)
    text(r.quantity, xQuantity, y, cellAmount, 'right')
    text(r.unitPrice, xPrice, y, cellAmount, 'right')
    if (vatColumn) text(r.vat, xVat, y, cellAmount, 'right')
    text(r.amount, xAmount, y, cellAmount, 'right')
    for (const t of texts) {
      if (y + cell.lead > bottom) { newPage(); tableHead() }
      text(t, xDescription, y, cell)
      y += cell.lead
    }
    y += 5
    rule(y)
    y += 7
  }

  // ── totals, kept together ──
  const sums: [string, string][] = vatColumn ? [[w.net, printMoney(totals.net, lang)], ...totals.byRate.map((r): [string, string] => [vatLine(r.rate, r.net, lang), printMoney(r.tax, lang)])] : []
  const notes = printedVatNotes(d)
  const total = style(11, 16, semiBold)
  room(sums.length * body.lead + 14 + total.lead + 10 + notes.length * body.lead)
  y += 3
  const sumsLeft = LEFT + WIDTH * 0.42
  for (const [label, value] of sums) {
    text(label, sumsLeft, y, body)
    text(value, RIGHT, y, bodyAmount, 'right')
    y += body.lead + 1
  }
  if (sums.length) { y += 4; rule(y, sumsLeft, MUTED); y += 7 }
  text(w.gross, sumsLeft, y, total)
  text(printMoney(totals.gross, lang), RIGHT, y, total, 'right')
  y += total.lead + 14

  for (const n of notes) flow(n, body)
  if (notes.length) y += 10
  if (d.note) { flow(d.note, body); y += 10 }

  // ── payment ──
  if (!cancels) {
    const account: [string, string][] = seller.iban
      ? [[w.holder, seller.name], ['IBAN', groupIban(seller.iban)], ...(seller.bic ? [['BIC', seller.bic]] as [string, string][] : []), ...(seller.bankName ? [[w.bank, seller.bankName]] as [string, string][] : []), [w.paymentReference, inv.number]]
      : []
    const request = paymentText(totals.gross, d.dueDate, account.length > 0, lang)
    room(strong.lead + (1 + account.length) * body.lead + 12)
    text(w.payment, LEFT, y, strong)
    y += strong.lead + 2
    flow(request, body)
    y += 3
    for (const [label, value] of account) {
      const values = wrap(value, body, WIDTH - 110)
      room(body.lead)
      text(label, LEFT, y, { ...body, color: MUTED })
      for (const t of values) { room(body.lead); text(t, LEFT + 110, y, body); y += body.lead }
    }
  }

  // ── footers, once the page count is known ──
  pages.forEach((p, i) => {
    text(pageText(i + 1, pages.length, lang), RIGHT, footerTop - 14, foot, 'right', p)
    rule(footerTop, LEFT, LINE, p)
    footer.forEach((column, k) => column.forEach((t, row) => text(t, LEFT + k * (colWidth + 14), footerTop + 8 + row * foot.lead, foot, 'left', p)))
    const under = footerTop + 8 + (Math.max(...footer.map((col) => col.length)) + 0.4) * foot.lead
    register.forEach((t, row) => text(t, LEFT, under + row * foot.lead, foot, 'left', p))
  })
}

const groupIban = (iban: string) => iban.replace(/\s/g, '').replace(/(.{4})(?=.)/g, '$1 ')

function countryName(code: string, lang: string): string {
  const name = new Intl.DisplayNames([lang], { type: 'region' }).of(code)
  if (!name) throw new EInvoiceError('unprintable_character', `no name for country ${code}`)
  return name
}

// ── PDF/A-3 and Factur-X ───────────────────────────────────────────────────

async function describe(doc: PDFDocument, inv: FinalInvoice, xml: string): Promise<void> {
  const { context, catalog } = doc
  const w = WORDS[inv.invoice.language]
  const title = `${inv.kind === 'cancellation' ? w.cancellation : w.invoice} ${inv.number}`
  // The invoice's own day, not the clock: the same invoice always gives the same file.
  const at = new Date(`${inv.invoice.issueDate}T00:00:00Z`)
  const subject = `${title}, ${inv.seller.name}`
  doc.setTitle(title)
  doc.setAuthor(inv.seller.name)
  doc.setSubject(subject)
  doc.setCreator(PRODUCER)
  doc.setProducer(PRODUCER)
  doc.setCreationDate(at)
  doc.setModificationDate(at)
  doc.setLanguage(inv.invoice.language)

  await doc.attach(new TextEncoder().encode(xml), XML_NAME, {
    mimeType: 'text/xml',
    description: 'Factur-X/ZUGFeRD invoice data (EN 16931)',
    creationDate: at,
    modificationDate: at,
    afRelationship: AFRelationship.Alternative,
  })

  const xmp = facturXXmp({ title, author: inv.seller.name, subject, creator: PRODUCER, producer: PRODUCER, at: `${inv.invoice.issueDate}T00:00:00Z`, fileName: XML_NAME })
  // Uncompressed: PDF/A wants the metadata readable without unpacking.
  catalog.set(PDFName.of('Metadata'), context.register(context.stream(new TextEncoder().encode(xmp), { Type: 'Metadata', Subtype: 'XML' })))

  const profile = context.register(context.flateStream(srgbIcc(), { N: 3 }))
  catalog.set(
    PDFName.of('OutputIntents'),
    context.obj([{ Type: 'OutputIntent', S: 'GTS_PDFA1', OutputConditionIdentifier: PDFString.of('sRGB IEC61966-2.1'), Info: PDFString.of('sRGB IEC61966-2.1'), DestOutputProfile: profile }]),
  )

  const id = PDFHexString.of(createHash('sha256').update(inv.number).update('\0').update(xml).digest('hex').slice(0, 32))
  context.trailerInfo.ID = context.obj([id, id])
}
