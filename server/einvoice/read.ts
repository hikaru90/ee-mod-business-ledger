import type { Element } from '@xmldom/xmldom'
import { inflateSync } from 'node:zlib'
// pdf-lib's self-contained ES bundle, as everywhere in this repo (contracts/sdk/official/office/pdf).
import { PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFRawStream, PDFString, type PDFObject } from 'pdf-lib/dist/pdf-lib.esm.js'
import { divRound, fromCents, toCents, toScaled } from '../../invoices/money'
import { inDraftSchema, partySchema, type InDraft, type Party } from '../../invoices/types'
import { CII_NS } from './cii'
import { EInvoiceError } from './errors'
import { children, decodeXml, descend, MAX_XML_BYTES, parseXml, textOf } from './xml'

/** What a person should know about the file; none of these stops reading. */
export type EInvoiceProblem =
  /** MINIMUM / BASIC WL: only a booking aid, no e-invoice under § 14 Abs. 1 UStG. */
  | 'profile_not_an_e_invoice'
  | 'profile_missing' | 'profile_unknown'
  | 'number_missing' | 'issue_date_missing' | 'supplier_missing' | 'supplier_country_missing' | 'buyer_country_missing'
  | 'date_unreadable' | 'vat_breakdown_missing' | 'totals_mismatch' | 'amount_rounded' | 'text_shortened'
  /** Part of the total is already paid: less is due than the invoice says in total. */
  | 'partly_prepaid'

export type EInvoiceProfile = 'minimum' | 'basic_wl' | 'basic' | 'en16931' | 'extended' | 'xrechnung' | 'peppol' | 'unknown'

export type EInvoiceRead = {
  format: 'cii' | 'ubl'
  profile: EInvoiceProfile
  /** The profile exactly as the file names it (BT-24). */
  profileId: string
  /** The invoice data as text, decoded. */
  xml: string
  /** Amounts as the document states them; a credit note (381) states them without a minus. */
  record: InDraft & { treatment: null; category: null }
  /** The document's own totals; null where it gives none. payable = after prepayments. */
  totals: { net: string | null; tax: string | null; gross: string | null; payable: string | null }
  lineCount: number
  /** UNTDID 5305 codes used in the VAT breakdown: S, E, AE, K, G, O, Z … */
  vatCategories: string[]
  /** Reason texts and VATEX codes, as written. */
  exemptionReasons: string[]
  buyer: Party | null
  isCreditNote: boolean
  problems: EInvoiceProblem[]
}

const { rsm: RSM, ram: RAM, udt: UDT } = CII_NS
const CAC = 'urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'
const CBC = 'urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2'
const UBL_INVOICE = 'urn:oasis:names:specification:ubl:schema:xsd:Invoice-2'
const UBL_CREDIT_NOTE = 'urn:oasis:names:specification:ubl:schema:xsd:CreditNote-2'

/** The invoice data in a file, or null when it carries none. Throws EInvoiceError when it carries broken data. */
export async function readEInvoice(bytes: Uint8Array, mime: string): Promise<EInvoiceRead | null> {
  const type = mime.split(';')[0]!.trim().toLowerCase()
  if (isPdf(bytes)) {
    const attached = await attachedInvoice(bytes)
    if (!attached) return null
    const read = readXml(attached)
    if (!read) throw new EInvoiceError('unsupported_format', 'the attached invoice data is neither CII D16B nor UBL 2.1')
    return read
  }
  // Mail programs send XML as octet-stream or without a type; then the first character tells.
  const isXml = type === 'text/xml' || type === 'application/xml' || type.endsWith('+xml')
  const untyped = type === '' || type === 'application/octet-stream' || type === 'text/plain'
  return isXml || (untyped && startsLikeXml(bytes)) ? readXml(bytes) : null
}

const isPdf = (b: Uint8Array) => new TextDecoder('latin1').decode(b.subarray(0, 1024)).includes('%PDF-')
const startsLikeXml = (b: Uint8Array) => /^(?:\xEF\xBB\xBF|\xFF\xFE|\xFE\xFF)?\s*\0?<\0?\?\0?x/.test(new TextDecoder('latin1').decode(b.subarray(0, 64)))

function readXml(bytes: Uint8Array): EInvoiceRead | null {
  const xml = decodeXml(bytes)
  const root = parseXml(xml)
  const { namespaceURI: ns, localName: name } = root
  if (ns === RSM && name === 'CrossIndustryInvoice') return finish('cii', xml, fromCii(root))
  if ((ns === UBL_INVOICE && name === 'Invoice') || (ns === UBL_CREDIT_NOTE && name === 'CreditNote')) return finish('ubl', xml, fromUbl(root))
  return null
}

// ── PDF attachments ────────────────────────────────────────────────────────

const MAX_PDF_BYTES = 50 * 1024 * 1024
/** Factur-X / ZUGFeRD 2.1+, ZUGFeRD 2.0, XRechnung profile: the names the standards fix. */
const ATTACHMENT_NAMES = ['factur-x.xml', 'zugferd-invoice.xml', 'xrechnung.xml']

async function attachedInvoice(bytes: Uint8Array): Promise<Uint8Array | null> {
  if (bytes.length > MAX_PDF_BYTES) throw new EInvoiceError('too_large', `PDF of ${bytes.length} bytes`)
  let doc: PDFDocument
  try {
    doc = await PDFDocument.load(bytes, { updateMetadata: false, ignoreEncryption: true })
  } catch (cause) {
    throw new EInvoiceError('unreadable_pdf', cause instanceof Error ? cause.message : String(cause), { cause })
  }
  // pdf-lib reads past almost any damage; without a catalog there is no document to look into.
  if (!(doc.context.lookup(doc.context.trailerInfo.Root) instanceof PDFDict)) throw new EInvoiceError('unreadable_pdf', 'the file has no document catalog')
  // PDF/A-3, the only carrier of a hybrid invoice, forbids encryption: such a file is an ordinary PDF.
  if (doc.isEncrypted) return null

  const found = new Map<string, PDFRawStream>()
  const { context } = doc
  const dict = (o: PDFObject | undefined) => { const v = context.lookup(o); return v instanceof PDFDict ? v : null }
  const array = (o: PDFObject | undefined) => { const v = context.lookup(o); return v instanceof PDFArray ? v.asArray() : [] }
  const get = (d: PDFDict | null, key: string) => d?.get(PDFName.of(key))
  const seen = new Set<unknown>()

  const fileSpec = (spec: PDFDict | null) => {
    const file = dict(get(spec, 'EF'))
    for (const key of ['UF', 'F']) {
      const name = context.lookup(get(spec, key))
      const stream = context.lookup(get(file, 'UF') ?? get(file, 'F'))
      if ((name instanceof PDFString || name instanceof PDFHexString) && stream instanceof PDFRawStream) found.set(name.decodeText().toLowerCase(), stream)
    }
  }
  // The name tree may be nested; a broken file may even loop.
  const queue = [dict(get(dict(get(doc.catalog, 'Names')), 'EmbeddedFiles'))]
  for (let node = queue.pop(); node !== undefined; node = queue.pop()) {
    if (!node || seen.has(node)) continue
    seen.add(node)
    array(get(node, 'Names')).forEach((o, i) => { if (i % 2 === 1) fileSpec(dict(o)) })
    queue.push(...array(get(node, 'Kids')).map(dict))
  }
  for (const o of array(get(doc.catalog, 'AF'))) fileSpec(dict(o))

  for (const name of ATTACHMENT_NAMES) {
    const stream = found.get(name)
    if (stream) return unpack(stream, name)
  }
  return null
}

function unpack(stream: PDFRawStream, name: string): Uint8Array {
  const { dict: d, contents } = stream
  const filter = d.context.lookup(d.get(PDFName.of('Filter')))
  const filters = filter instanceof PDFArray ? filter.asArray().map((f) => d.context.lookup(f)) : filter ? [filter] : []
  if (filters.length === 0) return contents
  if (filters.length > 1 || filters[0] !== PDFName.of('FlateDecode')) throw new EInvoiceError('unreadable_pdf', `${name} is packed as ${filters.join(' ')}`)
  try {
    return inflateSync(contents, { maxOutputLength: MAX_XML_BYTES })
  } catch (cause) {
    const tooLarge = (cause as NodeJS.ErrnoException).code === 'ERR_BUFFER_TOO_LARGE'
    throw new EInvoiceError(tooLarge ? 'too_large' : 'unreadable_pdf', `${name} could not be unpacked`, { cause })
  }
}

// ── both syntaxes ──────────────────────────────────────────────────────────

/** Fields as the XML gives them: '' = not there. */
type RawParty = { name: string; street: string[]; postcode: string; city: string; country: string; vatId: string; taxNumber: string; email: string; reference?: string }
type RawDay = { text: string; format: 'iso' | '102' | 'other' }
type Raw = {
  profileId: string
  typeCode: string
  number: string
  issued: RawDay
  due: RawDay
  from: RawDay
  to: RawDay
  currency: string
  supplier: RawParty
  buyer: RawParty
  vat: { category: string; rate: string; net: string; tax: string; reasons: string[] }[]
  net: string
  tax: string
  gross: string
  prepaid: string
  payable: string
  lineCount: number
}

/** The identifiers the standards publish; the version of XRechnung and Peppol moves, the rest is fixed. */
function profileOf(id: string): EInvoiceProfile {
  const fixed: Record<string, EInvoiceProfile> = {
    'urn:factur-x.eu:1p0:minimum': 'minimum',
    'urn:zugferd.de:2p0:minimum': 'minimum',
    'urn:factur-x.eu:1p0:basicwl': 'basic_wl',
    'urn:zugferd.de:2p0:basicwl': 'basic_wl',
    'urn:cen.eu:en16931:2017#compliant#urn:factur-x.eu:1p0:basic': 'basic',
    'urn:cen.eu:en16931:2017#compliant#urn:zugferd.de:2p0:basic': 'basic',
    'urn:cen.eu:en16931:2017': 'en16931',
    'urn:cen.eu:en16931:2017#conformant#urn:factur-x.eu:1p0:extended': 'extended',
    'urn:cen.eu:en16931:2017#conformant#urn:zugferd.de:2p0:extended': 'extended',
  }
  if (Object.hasOwn(fixed, id)) return fixed[id]!
  if (/^urn:cen\.eu:en16931:2017#compliant#urn:(?:xeinkauf\.de|xoev-de):kosit:(?:standard:)?xrechnung_\d+\.\d+(?:#.+)?$/.test(id)) return 'xrechnung'
  if (/^urn:cen\.eu:en16931:2017#compliant#urn:fdc:peppol\.eu:2017:poacc:billing:3\.\d+$/.test(id)) return 'peppol'
  return 'unknown'
}

/** UNTDID 1001 codes EN 16931 counts as credit notes. */
const CREDIT_NOTE_CODES = ['81', '83', '261', '262', '296', '308', '381', '396', '420', '458', '532']

function finish(format: 'cii' | 'ubl', xml: string, raw: Raw): EInvoiceRead {
  const problems = new Set<EInvoiceProblem>()
  const profile = profileOf(raw.profileId)
  if (profile === 'minimum' || profile === 'basic_wl') problems.add('profile_not_an_e_invoice')
  else if (!raw.profileId) problems.add('profile_missing')
  else if (profile === 'unknown') problems.add('profile_unknown')

  const fit = (s: string, max: number) => {
    if (s.length > max) problems.add('text_shortened')
    return s.slice(0, max).trim()
  }
  const party = (p: RawParty, missingCountry: EInvoiceProblem): Party | null => {
    if (!p.name) return null
    const known = /^[A-Z]{2}$/.test(p.country)
    if (!known) problems.add(missingCountry)
    const optional = { vatId: fit(p.vatId.replace(/\s/g, ''), 20), taxNumber: fit(p.taxNumber, 30), email: fit(p.email, 320), reference: fit(p.reference ?? '', 100) }
    return partySchema.parse({
      name: fit(p.name, 300),
      street: fit(p.street.filter(Boolean).join(', '), 300),
      postcode: fit(p.postcode, 20),
      city: fit(p.city, 200),
      ...(known ? { country: p.country } : {}), // else the schema's DE, reported above
      ...Object.fromEntries(Object.entries(optional).filter(([, v]) => v)),
    })
  }
  const amount = (s: string): string => {
    const m = /^([+-]?)(\d{0,12})(?:\.(\d*))?$/.exec(s)
    if (!m || !(m[2] || m[3])) throw new EInvoiceError('unreadable_value', `"${s.slice(0, 40)}" is not an amount`)
    const frac = (m[3] ?? '').replace(/0+$/, '')
    if (frac.length > 2) problems.add('amount_rounded')
    const scale = 10n ** BigInt(frac.length)
    const cents = divRound(BigInt((m[2] || '0') + frac) * 100n, scale)
    return fromCents(m[1] === '-' ? -cents : cents)
  }
  const optionalAmount = (s: string) => (s ? amount(s) : null)
  const day = (d: RawDay): string | null => {
    if (!d.text) return null
    const m = (d.format === 'iso' ? /^(\d{4})-(\d{2})-(\d{2})(?:Z|[+-]\d{2}:\d{2})?$/ : d.format === '102' ? /^(\d{4})(\d{2})(\d{2})$/ : null)?.exec(d.text)
    const iso = m ? `${m[1]}-${m[2]}-${m[3]}` : ''
    const real = m && !Number.isNaN(Date.parse(iso)) && new Date(iso).toISOString().startsWith(iso)
    if (real) return iso
    problems.add('date_unreadable')
    return null
  }

  // One entry per rate: two categories may share the rate 0.
  const byRate = new Map<string, { net: bigint; tax: bigint }>()
  for (const v of raw.vat) {
    // Category O ("outside the scope") has no rate at all.
    const rate = amount(v.rate || '0')
    if (!/^\d{1,2}\.\d{2}$/.test(rate)) throw new EInvoiceError('unreadable_value', `VAT rate ${v.rate}`)
    const sum = byRate.get(rate) ?? { net: 0n, tax: 0n }
    byRate.set(rate, { net: sum.net + toCents(amount(v.net)), tax: sum.tax + toCents(amount(v.tax || '0')) })
  }
  const amounts = [...byRate]
    .sort(([a], [b]) => Number(toScaled(b, 2) - toScaled(a, 2)))
    .map(([rate, { net, tax }]) => ({ rate, net: fromCents(net), tax: fromCents(tax), gross: fromCents(net + tax) }))
  if (amounts.length === 0) problems.add('vat_breakdown_missing')

  const totals = { net: optionalAmount(raw.net), tax: optionalAmount(raw.tax), gross: optionalAmount(raw.gross), payable: optionalAmount(raw.payable) }
  if (amounts.length > 0) {
    const sum = (key: 'net' | 'tax' | 'gross') => fromCents(amounts.reduce((s, a) => s + toCents(a[key]), 0n))
    // The document's tax total may be left out when it is zero (category O).
    if ((['net', 'tax', 'gross'] as const).some((k) => (totals[k] ?? (k === 'tax' ? '0.00' : null)) !== sum(k))) problems.add('totals_mismatch')
  }
  if (raw.prepaid && toCents(amount(raw.prepaid)) !== 0n) problems.add('partly_prepaid')

  const supplier = party(raw.supplier, 'supplier_country_missing')
  if (!supplier) problems.add('supplier_missing')
  const number = fit(raw.number, 200) || null
  if (!number) problems.add('number_missing')
  const issueDate = day(raw.issued)
  if (!issueDate) problems.add('issue_date_missing')

  const record = inDraftSchema.safeParse({
    supplier,
    number,
    issueDate,
    serviceFrom: day(raw.from),
    serviceTo: day(raw.to),
    dueDate: day(raw.due),
    currency: raw.currency,
    amounts,
    treatment: null,
    category: null,
  } satisfies Partial<Record<keyof InDraft, unknown>>)
  if (!record.success) throw new EInvoiceError('unreadable_value', record.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`).join('; '))

  return {
    format,
    profile,
    profileId: raw.profileId,
    xml,
    record: { ...record.data, treatment: null, category: null },
    totals,
    lineCount: raw.lineCount,
    vatCategories: [...new Set(raw.vat.map((v) => v.category).filter(Boolean))],
    exemptionReasons: [...new Set(raw.vat.flatMap((v) => v.reasons).filter(Boolean))],
    buyer: party(raw.buyer, 'buyer_country_missing'),
    isCreditNote: CREDIT_NOTE_CODES.includes(raw.typeCode),
    problems: [...problems],
  }
}

/** The total in the invoice's currency: a second one may state the tax in the accounting currency. */
const inCurrency = (all: Element[], currency: string) => all.find((e) => e.getAttribute('currencyID') === currency) ?? all.find((e) => !e.getAttribute('currencyID')) ?? null

// ── CII ────────────────────────────────────────────────────────────────────

function fromCii(root: Element): Raw {
  const ram = (from: Element | null, ...names: string[]) => descend(from, ...names.map((n): [string, string] => [RAM, n]))
  const t = (from: Element | null, ...names: string[]) => textOf(ram(from, ...names))
  const day = (e: Element | null): RawDay => {
    const s = descend(e, [UDT, 'DateTimeString']) ?? descend(e, [UDT, 'DateTime'])
    return { text: textOf(s), format: s?.localName === 'DateTimeString' && s.getAttribute('format') === '102' ? '102' : 'other' }
  }
  const party = (p: Element | null): RawParty => {
    const ids = children(p, RAM, 'SpecifiedTaxRegistration').flatMap((r) => children(r, RAM, 'ID'))
    const id = (scheme: string) => textOf(ids.find((e) => e.getAttribute('schemeID') === scheme) ?? null)
    const uri = ram(p, 'URIUniversalCommunication', 'URIID')
    const a = ram(p, 'PostalTradeAddress')
    return {
      name: t(p, 'Name'),
      street: [t(a, 'LineOne'), t(a, 'LineTwo'), t(a, 'LineThree')],
      postcode: t(a, 'PostcodeCode'),
      city: t(a, 'CityName'),
      country: t(a, 'CountryID'),
      vatId: id('VA'),
      taxNumber: id('FC'),
      email: t(p, 'DefinedTradeContact', 'EmailURIUniversalCommunication', 'URIID') || (uri?.getAttribute('schemeID') === 'EM' ? textOf(uri) : ''),
    }
  }

  const doc = descend(root, [RSM, 'ExchangedDocument'])
  const trade = descend(root, [RSM, 'SupplyChainTradeTransaction'])
  const agreement = ram(trade, 'ApplicableHeaderTradeAgreement')
  const settlement = ram(trade, 'ApplicableHeaderTradeSettlement')
  const sums = ram(settlement, 'SpecifiedTradeSettlementHeaderMonetarySummation')
  const period = ram(settlement, 'BillingSpecifiedPeriod')
  const delivered = day(ram(trade, 'ApplicableHeaderTradeDelivery', 'ActualDeliverySupplyChainEvent', 'OccurrenceDateTime'))
  const [from, to] = [day(ram(period, 'StartDateTime')), day(ram(period, 'EndDateTime'))]
  const currency = t(settlement, 'InvoiceCurrencyCode')
  return {
    profileId: textOf(descend(root, [RSM, 'ExchangedDocumentContext'], [RAM, 'GuidelineSpecifiedDocumentContextParameter'], [RAM, 'ID'])),
    typeCode: t(doc, 'TypeCode'),
    number: t(doc, 'ID'),
    issued: day(ram(doc, 'IssueDateTime')),
    due: children(settlement, RAM, 'SpecifiedTradePaymentTerms').map((p) => day(ram(p, 'DueDateDateTime'))).find((d) => d.text) ?? NO_DAY,
    ...servicePeriod(from, to, delivered),
    currency,
    supplier: party(ram(agreement, 'SellerTradeParty')),
    buyer: { ...party(ram(agreement, 'BuyerTradeParty')), reference: t(agreement, 'BuyerReference') },
    vat: children(settlement, RAM, 'ApplicableTradeTax').map((v) => ({
      category: t(v, 'CategoryCode'),
      rate: t(v, 'RateApplicablePercent'),
      net: t(v, 'BasisAmount'),
      tax: t(v, 'CalculatedAmount'),
      reasons: [t(v, 'ExemptionReason'), t(v, 'ExemptionReasonCode')],
    })),
    net: t(sums, 'TaxBasisTotalAmount'),
    tax: textOf(inCurrency(children(sums, RAM, 'TaxTotalAmount'), currency)),
    gross: t(sums, 'GrandTotalAmount'),
    prepaid: t(sums, 'TotalPrepaidAmount'),
    payable: t(sums, 'DuePayableAmount'),
    lineCount: children(trade, RAM, 'IncludedSupplyChainTradeLineItem').length,
  }
}

const NO_DAY: RawDay = { text: '', format: 'iso' }

/** The invoicing period, or the delivery day as a period of one day. */
const servicePeriod = (from: RawDay, to: RawDay, delivered: RawDay) => (from.text || to.text ? { from, to } : { from: delivered, to: delivered })

// ── UBL ────────────────────────────────────────────────────────────────────

function fromUbl(root: Element): Raw {
  const cac = (from: Element | null, ...names: string[]) => descend(from, ...names.map((n): [string, string] => [CAC, n]))
  const t = (from: Element | null, name: string) => textOf(descend(from, [CBC, name]))
  const day = (from: Element | null, name: string): RawDay => ({ text: t(from, name), format: 'iso' })
  const credit = root.localName === 'CreditNote'
  const party = (p: Element | null): RawParty => {
    const ids = children(p, CAC, 'PartyTaxScheme').map((s) => ({ id: t(s, 'CompanyID'), scheme: t(cac(s, 'TaxScheme'), 'ID') }))
    const a = cac(p, 'PostalAddress')
    const endpoint = descend(p, [CBC, 'EndpointID'])
    return {
      name: t(cac(p, 'PartyLegalEntity'), 'RegistrationName') || t(cac(p, 'PartyName'), 'Name'),
      street: [t(a, 'StreetName'), t(a, 'AdditionalStreetName'), t(cac(a, 'AddressLine'), 'Line')],
      postcode: t(a, 'PostalZone'),
      city: t(a, 'CityName'),
      country: t(cac(a, 'Country'), 'IdentificationCode'),
      vatId: ids.find((i) => i.scheme === 'VAT')?.id ?? '',
      taxNumber: ids.find((i) => i.scheme !== 'VAT')?.id ?? '',
      email: t(cac(p, 'Contact'), 'ElectronicMail') || (endpoint?.getAttribute('schemeID') === 'EM' ? textOf(endpoint) : ''),
    }
  }
  const currency = t(root, 'DocumentCurrencyCode')
  const taxTotals = children(root, CAC, 'TaxTotal')
  const taxAmount = inCurrency(taxTotals.flatMap((x) => children(x, CBC, 'TaxAmount')), currency)
  const sums = cac(root, 'LegalMonetaryTotal')
  const period = cac(root, 'InvoicePeriod')
  const due = [day(root, 'DueDate'), ...children(root, CAC, 'PaymentMeans').map((p) => day(p, 'PaymentDueDate'))]
  return {
    profileId: t(root, 'CustomizationID'),
    typeCode: t(root, credit ? 'CreditNoteTypeCode' : 'InvoiceTypeCode') || (credit ? '381' : ''),
    number: t(root, 'ID'),
    issued: day(root, 'IssueDate'),
    due: due.find((d) => d.text) ?? NO_DAY,
    ...servicePeriod(day(period, 'StartDate'), day(period, 'EndDate'), day(cac(root, 'Delivery'), 'ActualDeliveryDate')),
    currency,
    supplier: party(cac(root, 'AccountingSupplierParty', 'Party')),
    buyer: { ...party(cac(root, 'AccountingCustomerParty', 'Party')), reference: t(root, 'BuyerReference') },
    // Only the total in the document currency carries the breakdown.
    vat: taxTotals.flatMap((x) => children(x, CAC, 'TaxSubtotal')).map((s) => {
      const c = cac(s, 'TaxCategory')
      return { category: t(c, 'ID'), rate: t(c, 'Percent'), net: t(s, 'TaxableAmount'), tax: t(s, 'TaxAmount'), reasons: [t(c, 'TaxExemptionReason'), t(c, 'TaxExemptionReasonCode')] }
    }),
    net: t(sums, 'TaxExclusiveAmount'),
    tax: textOf(taxAmount),
    gross: t(sums, 'TaxInclusiveAmount'),
    prepaid: t(sums, 'PrepaidAmount'),
    payable: t(sums, 'PayableAmount'),
    lineCount: children(root, CAC, credit ? 'CreditNoteLine' : 'InvoiceLine').length,
  }
}
