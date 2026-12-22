import { PDFDocument } from 'pdf-lib/dist/pdf-lib.esm.js'
import { describe, expect, it } from 'vitest'
import { buildCii } from './cii'
import { EInvoiceError } from './errors'
import { CASES, SELLER } from './fixtures'
import { buildInvoicePdf } from './pdf'
import { readEInvoice } from './read'

const bytes = (s: string) => new TextEncoder().encode(s)
const read = (xml: string, mime = 'application/xml') => readEInvoice(bytes(xml), mime)
const codeOf = (p: Promise<unknown>) => p.then((r) => r, (e) => (e instanceof EInvoiceError ? e.code : e))

const UBL = (root: 'Invoice' | 'CreditNote', extra = '') => `<?xml version="1.0" encoding="UTF-8"?>
<u:${root} xmlns:u="urn:oasis:names:specification:ubl:schema:xsd:${root}-2" xmlns:a="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2" xmlns:b="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
 <b:CustomizationID>urn:cen.eu:en16931:2017#compliant#urn:xeinkauf.de:kosit:xrechnung_3.0</b:CustomizationID>
 <b:ID>4711</b:ID><b:IssueDate>2026-11-30</b:IssueDate>${root === 'Invoice' ? '<b:DueDate>2026-12-14</b:DueDate><b:InvoiceTypeCode>380</b:InvoiceTypeCode>' : '<b:CreditNoteTypeCode>381</b:CreditNoteTypeCode>'}
 <b:DocumentCurrencyCode>EUR</b:DocumentCurrencyCode><b:BuyerReference>04011000-12345-03</b:BuyerReference>${extra}
 <a:AccountingSupplierParty><a:Party>
  <b:EndpointID schemeID="EM">post@lieferant.example</b:EndpointID>
  <a:PartyName><b:Name>Handelsname</b:Name></a:PartyName>
  <a:PostalAddress><b:StreetName>Weg 1</b:StreetName><b:AdditionalStreetName>Hof 2</b:AdditionalStreetName><b:CityName>Köln</b:CityName><b:PostalZone>50667</b:PostalZone><a:Country><b:IdentificationCode>DE</b:IdentificationCode></a:Country></a:PostalAddress>
  <a:PartyTaxScheme><b:CompanyID>214/5000/1234</b:CompanyID><a:TaxScheme><b:ID>FC</b:ID></a:TaxScheme></a:PartyTaxScheme>
  <a:PartyTaxScheme><b:CompanyID>DE 999 999 999</b:CompanyID><a:TaxScheme><b:ID>VAT</b:ID></a:TaxScheme></a:PartyTaxScheme>
  <a:PartyLegalEntity><b:RegistrationName>Lieferant GmbH</b:RegistrationName></a:PartyLegalEntity>
 </a:Party></a:AccountingSupplierParty>
 <a:AccountingCustomerParty><a:Party><a:PostalAddress><a:Country><b:IdentificationCode>DE</b:IdentificationCode></a:Country></a:PostalAddress><a:PartyLegalEntity><b:RegistrationName>Wir GmbH</b:RegistrationName></a:PartyLegalEntity></a:Party></a:AccountingCustomerParty>
 <a:Delivery><b:ActualDeliveryDate>2026-11-28</b:ActualDeliveryDate></a:Delivery>
 <a:TaxTotal><b:TaxAmount currencyID="EUR">20.40</b:TaxAmount>
  <a:TaxSubtotal><b:TaxableAmount currencyID="EUR">20.00</b:TaxableAmount><b:TaxAmount currencyID="EUR">1.40</b:TaxAmount><a:TaxCategory><b:ID>S</b:ID><b:Percent>7</b:Percent></a:TaxCategory></a:TaxSubtotal>
  <a:TaxSubtotal><b:TaxableAmount currencyID="EUR">100.0000</b:TaxableAmount><b:TaxAmount currencyID="EUR">19</b:TaxAmount><a:TaxCategory><b:ID>S</b:ID><b:Percent>19.0</b:Percent></a:TaxCategory></a:TaxSubtotal>
  <a:TaxSubtotal><b:TaxableAmount currencyID="EUR">5.00</b:TaxableAmount><b:TaxAmount currencyID="EUR">0.00</b:TaxAmount><a:TaxCategory><b:ID>E</b:ID><b:Percent>0</b:Percent><b:TaxExemptionReason>Porto</b:TaxExemptionReason></a:TaxCategory></a:TaxSubtotal>
 </a:TaxTotal>
 <a:LegalMonetaryTotal><b:TaxExclusiveAmount currencyID="EUR">125.00</b:TaxExclusiveAmount><b:TaxInclusiveAmount currencyID="EUR">145.40</b:TaxInclusiveAmount><b:PayableAmount currencyID="EUR">145.40</b:PayableAmount></a:LegalMonetaryTotal>
 <a:${root}Line/><a:${root}Line/>
</u:${root}>`

describe('readEInvoice: CII', () => {
  it.each(Object.entries(CASES))('reads back what we build: %s', async (_name, inv) => {
    const r = (await read(buildCii(inv)))!
    expect(r).toMatchObject({ format: 'cii', profile: 'en16931', isCreditNote: false, problems: [], lineCount: inv.invoice.lines.length })
    expect(r.record).toMatchObject({
      number: inv.number, issueDate: inv.invoice.issueDate, serviceFrom: inv.invoice.serviceFrom, serviceTo: inv.invoice.serviceTo,
      dueDate: inv.invoice.dueDate, currency: 'EUR', amounts: inv.totals.byRate, treatment: null, category: null,
    })
    expect(r.record.supplier).toMatchObject({ name: SELLER.name, street: SELLER.street, city: 'Berlin', taxNumber: SELLER.taxNumber, email: SELLER.email })
    expect(r.record.supplier?.vatId).toBe(inv.seller.vatId)
    expect(r.buyer).toMatchObject({ name: inv.invoice.customer.name, country: inv.invoice.customer.country })
    expect(r.totals).toEqual({ net: inv.totals.net, tax: inv.totals.tax, gross: inv.totals.gross, payable: inv.totals.gross })
  })

  it('hands over VAT categories and reasons', async () => {
    const r = (await read(buildCii(CASES.reverseCharge!)))!
    expect(r.vatCategories).toEqual(['AE'])
    expect(r.exemptionReasons).toEqual(['Steuerschuldnerschaft des Leistungsempfängers', 'VATEX-EU-AE'])
  })

  it('reports MINIMUM and BASIC WL as no e-invoice, and a missing breakdown', async () => {
    const xml = buildCii(CASES.standard!)
    const minimum = xml.replace('urn:cen.eu:en16931:2017', 'urn:factur-x.eu:1p0:minimum').replace(/(<ram:ApplicableHeaderTradeSettlement>[\s\S]*)/, (s) => s.replace(/<ram:ApplicableTradeTax>[\s\S]*?<\/ram:ApplicableTradeTax>/g, ''))
    const r = (await read(minimum))!
    expect(r.profile).toBe('minimum')
    expect(r.problems).toEqual(['profile_not_an_e_invoice', 'vat_breakdown_missing'])
    expect(r.record.amounts).toEqual([])
    expect(r.totals.gross).toBe('7982.76')
    expect((await read(xml.replace('urn:cen.eu:en16931:2017', 'urn:factur-x.eu:1p0:basicwl')))!.problems).toEqual(['profile_not_an_e_invoice'])
  })

  it('reports totals that differ from the breakdown, prepayments, unreadable dates and unknown profiles', async () => {
    const xml = buildCii(CASES.standard!)
    expect((await read(xml.replace('<ram:GrandTotalAmount>7982.76', '<ram:GrandTotalAmount>7982.77')))!.problems).toEqual(['totals_mismatch'])
    expect((await read(xml.replace('<ram:DuePayableAmount>7982.76', '<ram:TotalPrepaidAmount>982.76</ram:TotalPrepaidAmount><ram:DuePayableAmount>7000.00')))!).toMatchObject({ problems: ['partly_prepaid'], totals: { payable: '7000.00' } })
    expect((await read(xml.replace('20261222', '20261322')))!).toMatchObject({ problems: ['date_unreadable', 'issue_date_missing'], record: { issueDate: null } })
    expect((await read(xml.replace('urn:cen.eu:en16931:2017', 'urn:example')))!).toMatchObject({ profile: 'unknown', profileId: 'urn:example', problems: ['profile_unknown'] })
  })

  it('refuses an amount that is no number', async () => {
    expect(await codeOf(read(buildCii(CASES.standard!).replace('<ram:GrandTotalAmount>7982.76', '<ram:GrandTotalAmount>7.982,76')))).toBe('unreadable_value')
  })
})

describe('readEInvoice: UBL', () => {
  it('reads an XRechnung whatever its prefixes', async () => {
    const r = (await read(UBL('Invoice'), 'text/xml; charset=utf-8'))!
    expect(r).toMatchObject({ format: 'ubl', profile: 'xrechnung', isCreditNote: false, problems: [], lineCount: 2, vatCategories: ['S', 'E'], exemptionReasons: ['Porto'], buyer: { name: 'Wir GmbH', reference: '04011000-12345-03' } })
    expect(r.record).toMatchObject({
      number: '4711', issueDate: '2026-11-30', dueDate: '2026-12-14', serviceFrom: '2026-11-28', serviceTo: '2026-11-28',
      supplier: { name: 'Lieferant GmbH', street: 'Weg 1, Hof 2', postcode: '50667', city: 'Köln', country: 'DE', vatId: 'DE999999999', taxNumber: '214/5000/1234', email: 'post@lieferant.example' },
      amounts: [{ rate: '19.00', net: '100.00', tax: '19.00', gross: '119.00' }, { rate: '7.00', net: '20.00', tax: '1.40', gross: '21.40' }, { rate: '0.00', net: '5.00', tax: '0.00', gross: '5.00' }],
    })
  })

  it('reads a credit note and says it is one; amounts stay as stated', async () => {
    const r = (await read(UBL('CreditNote', '<a:InvoicePeriod><b:StartDate>2026-11-01</b:StartDate><b:EndDate>2026-11-30</b:EndDate></a:InvoicePeriod>')))!
    expect(r).toMatchObject({ isCreditNote: true, record: { serviceFrom: '2026-11-01', serviceTo: '2026-11-30' }, totals: { gross: '145.40' } })
  })
})

describe('readEInvoice: files that are no invoice, or broken', () => {
  it('gives null when there is no structured invoice', async () => {
    const plain = await PDFDocument.create()
    plain.addPage()
    expect(await readEInvoice(await plain.save(), 'application/pdf')).toBeNull()
    await plain.attach(bytes('<a/>'), 'other.xml')
    expect(await readEInvoice(await plain.save(), 'application/pdf')).toBeNull()
    expect(await read('<rss/>')).toBeNull()
    expect(await readEInvoice(new Uint8Array([0xff, 0xd8, 0xff]), 'image/jpeg')).toBeNull()
  })

  it('throws on malformed XML', async () => {
    const xml = buildCii(CASES.standard!)
    for (const bad of [xml.slice(0, -40), '', 'hello', '<a>', '<a></b>', '<a b="1" b="2"/>', '<a>&nope;</a>', '<!-- open'])
      expect(await codeOf(read(bad)), bad.slice(-40)).toBe('malformed_xml')
    expect(await codeOf(readEInvoice(new Uint8Array([0x3c, 0x61, 0x3e, 0xff, 0xfe]), 'application/xml'))).toBe('malformed_xml')
  })

  it('refuses document types and entities, but not the words in a comment or CDATA', async () => {
    const xml = buildCii(CASES.standard!)
    const lol = '<!DOCTYPE lolz [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;">]>'
    expect(await codeOf(read(xml.replace('?>\n', `?>\n${lol}\n`)))).toBe('doctype_refused')
    expect(await codeOf(read(xml.replace('?>\n', '?>\n<!DOCTYPE x SYSTEM "file:///etc/passwd">\n')))).toBe('doctype_refused')
    expect(await read(xml.replace('?>\n', '?>\n<!-- <!DOCTYPE x> -->\n').replace('Umsetzung Website', '<![CDATA[<!DOCTYPE html>]]>'))).not.toBeNull()
  })

  it('caps the size', async () => {
    expect(await codeOf(readEInvoice(new Uint8Array(20 * 1024 * 1024 + 1).fill(0x20), 'text/xml'))).toBe('too_large')
    const bomb = await PDFDocument.create()
    bomb.addPage()
    await bomb.attach(new Uint8Array(20 * 1024 * 1024 + 1).fill(0x20), 'factur-x.xml')
    expect(await codeOf(readEInvoice(await bomb.save(), 'application/pdf'))).toBe('too_large')
  })

  it('reads the declared encoding and a mail attachment without a type', async () => {
    const latin = Buffer.from(UBL('Invoice').replace('UTF-8', 'ISO-8859-1'), 'latin1')
    expect((await readEInvoice(latin, 'application/octet-stream'))!.record.supplier?.city).toBe('Köln')
    const utf16 = Buffer.from(`\uFEFF${UBL('Invoice').replace('UTF-8', 'UTF-16')}`, 'utf16le')
    expect((await readEInvoice(utf16, 'application/octet-stream'))!.record.supplier?.city).toBe('Köln')
  })
})

describe('readEInvoice: PDF attachments', () => {
  it('reads the data out of our own PDF', async () => {
    const xml = buildCii(CASES.standard!)
    const r = (await readEInvoice(await buildInvoicePdf(CASES.standard!, xml), 'application/pdf'))!
    expect(r.xml).toBe(xml)
    expect(r.record.number).toBe('RE-2026-0042')
  })

  it.each(['zugferd-invoice.xml', 'ZUGFeRD-invoice.xml', 'xrechnung.xml'])('finds %s', async (name) => {
    const doc = await PDFDocument.create()
    doc.addPage()
    await doc.attach(bytes('<other/>'), 'terms.xml')
    await doc.attach(bytes(UBL('Invoice')), name)
    expect((await readEInvoice(await doc.save(), 'application/octet-stream'))!.record.number).toBe('4711')
  })

  it('throws when the attached data is broken or of an unknown kind, or the PDF is', async () => {
    const withData = async (data: string) => {
      const doc = await PDFDocument.create()
      doc.addPage()
      await doc.attach(bytes(data), 'factur-x.xml')
      return codeOf(readEInvoice(await doc.save(), 'application/pdf'))
    }
    expect(await withData('<a>')).toBe('malformed_xml')
    expect(await withData('<rsm:CrossIndustryDocument xmlns:rsm="urn:ferd:CrossIndustryDocument:invoice:1p0"/>')).toBe('unsupported_format')
    expect(await codeOf(readEInvoice(bytes('%PDF-1.7 nothing'), 'application/pdf'))).toBe('unreadable_pdf')
  })
})
