import { fromCents, lineNet } from '../../invoices/money'
import type { FinalInvoice, InvoiceLine, Party, Seller } from '../../invoices/types'
import { assertIssuable, compactId } from './guard'
import { paymentTermsText } from './texts'
import { exemptionReason, VAT_CATEGORY } from './vat'
import { el, serialize, type XmlNode } from './xml'

export const EN16931_GUIDELINE = 'urn:cen.eu:en16931:2017'

export const CII_NS = {
  rsm: 'urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100',
  ram: 'urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100',
  qdt: 'urn:un:unece:uncefact:data:standard:QualifiedDataType:100',
  udt: 'urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100',
} as const

/**
 * Document type (UNTDID 1001). A full Stornorechnung is 384 "corrected invoice" with every amount
 * negated and the cancelled invoice in BG-3, not 381 "credit note":
 * - 381 carries positive amounts and reverses the sign by its type. Our printed cancellation shows
 *   minus amounts, and the page and the XML of one document must say the same.
 * - In German VAT law a "Gutschrift" is an invoice the customer issues (§ 14 Abs. 2 UStG); 381 is
 *   read as one.
 * - 384 is the type that exists only in relation to an earlier invoice, which is what § 31 Abs. 5
 *   UStDV asks: specific and unambiguous reference to it.
 */
const TYPE_CODE = { invoice: '380', cancellation: '384' } as const

const date = (name: string, day: string, type: 'udt' | 'qdt' = 'udt') =>
  el(name, [el(`${type}:DateTimeString`, day.replaceAll('-', ''), { format: '102' })])

const address = (p: Party | Seller) =>
  el('ram:PostalTradeAddress', [
    p.postcode && el('ram:PostcodeCode', p.postcode),
    p.street && el('ram:LineOne', p.street),
    p.city && el('ram:CityName', p.city),
    el('ram:CountryID', p.country),
  ])

const email = (p: Party | Seller) => p.email && el('ram:URIUniversalCommunication', [el('ram:URIID', p.email, { schemeID: 'EM' })])
const registration = (id: string | undefined, schemeID: 'VA' | 'FC') => id && el('ram:SpecifiedTaxRegistration', [el('ram:ID', schemeID === 'VA' ? compactId(id) : id, { schemeID })])

function seller(s: Seller): XmlNode {
  const contact = s.contactName || s.phone
  return el('ram:SellerTradeParty', [
    // BR-CO-26 wants a seller id, register id or VAT id. Without a VAT id (small businesses) the tax
    // number is the company's identifier, so it also stands in BT-29.
    !s.vatId && s.taxNumber && el('ram:ID', s.taxNumber),
    el('ram:Name', s.name),
    s.registerInfo && el('ram:Description', s.registerInfo),
    contact &&
      el('ram:DefinedTradeContact', [
        s.contactName && el('ram:PersonName', s.contactName),
        s.phone && el('ram:TelephoneUniversalCommunication', [el('ram:CompleteNumber', s.phone)]),
        s.email && el('ram:EmailURIUniversalCommunication', [el('ram:URIID', s.email)]),
      ]),
    address(s),
    email(s),
    registration(s.taxNumber, 'FC'),
    registration(s.vatId, 'VA'),
  ])
}

const buyer = (c: Party, treatment: FinalInvoice['invoice']['treatment']) =>
  el('ram:BuyerTradeParty', [
    el('ram:Name', c.name),
    // BR-AE-02: a reverse-charge customer without a VAT id is identified by its tax number (BT-47).
    treatment === 'reverse_charge' && !c.vatId && c.taxNumber && el('ram:SpecifiedLegalOrganization', [el('ram:ID', c.taxNumber)]),
    address(c),
    email(c),
    registration(c.vatId, 'VA'),
  ])

/** EN 16931 allows no negative price (BR-27): the minus moves to the quantity, the net stays the same. */
function signed(l: InvoiceLine): { quantity: string; unitPrice: string } {
  if (!l.unitPrice.startsWith('-')) return l
  return { quantity: l.quantity.startsWith('-') ? l.quantity.slice(1) : `-${l.quantity}`, unitPrice: l.unitPrice.slice(1) }
}

function line(l: InvoiceLine, index: number, category: string): XmlNode {
  // First line of the text = item name (BT-153), the rest = description (BT-154).
  const [name, ...rest] = l.description.split(/\r?\n/)
  const { quantity, unitPrice } = signed(l)
  return el('ram:IncludedSupplyChainTradeLineItem', [
    el('ram:AssociatedDocumentLineDocument', [el('ram:LineID', String(index + 1))]),
    el('ram:SpecifiedTradeProduct', [el('ram:Name', name!.trim()), rest.join('\n').trim() && el('ram:Description', rest.join('\n').trim())]),
    el('ram:SpecifiedLineTradeAgreement', [el('ram:NetPriceProductTradePrice', [el('ram:ChargeAmount', unitPrice)])]),
    el('ram:SpecifiedLineTradeDelivery', [el('ram:BilledQuantity', quantity, { unitCode: l.unit })]),
    el('ram:SpecifiedLineTradeSettlement', [
      el('ram:ApplicableTradeTax', [el('ram:TypeCode', 'VAT'), el('ram:CategoryCode', category), el('ram:RateApplicablePercent', l.vatRate)]),
      el('ram:SpecifiedTradeSettlementLineMonetarySummation', [el('ram:LineTotalAmount', fromCents(lineNet(l)))]),
    ]),
  ])
}

/** The invoice as UN/CEFACT CII D16B, profile EN 16931. Throws EInvoiceError when a required fact is missing. */
export function buildCii(inv: FinalInvoice): string {
  assertIssuable(inv)
  const { invoice: d, totals } = inv
  const { category, code } = VAT_CATEGORY[d.treatment]
  const reason = exemptionReason(d)
  const oneDay = d.serviceFrom === d.serviceTo
  const cancels = inv.kind === 'cancellation' ? inv.cancels : null
  const iban = !cancels && inv.seller.iban ? compactId(inv.seller.iban) : null

  return serialize(
    el(
      'rsm:CrossIndustryInvoice',
      [
        el('rsm:ExchangedDocumentContext', [el('ram:GuidelineSpecifiedDocumentContextParameter', [el('ram:ID', EN16931_GUIDELINE)])]),
        el('rsm:ExchangedDocument', [
          el('ram:ID', inv.number),
          el('ram:TypeCode', TYPE_CODE[inv.kind]),
          date('ram:IssueDateTime', d.issueDate),
          [d.intro, d.note].map((n) => n && el('ram:IncludedNote', [el('ram:Content', n)])),
        ]),
        el('rsm:SupplyChainTradeTransaction', [
          d.lines.map((l, i) => line(l, i, category)),
          el('ram:ApplicableHeaderTradeAgreement', [
            d.customer.reference && el('ram:BuyerReference', d.customer.reference),
            seller(inv.seller),
            buyer(d.customer, d.treatment),
          ]),
          el('ram:ApplicableHeaderTradeDelivery', [
            // BR-IC-12: an intra-EU supply says which country the goods went to.
            d.treatment === 'intra_eu_supply' && el('ram:ShipToTradeParty', [el('ram:Name', d.customer.name), address(d.customer)]),
            // BT-72: the day the supply was made or completed; a period is stated in BG-14 as well.
            el('ram:ActualDeliverySupplyChainEvent', [date('ram:OccurrenceDateTime', d.serviceTo)]),
          ]),
          el('ram:ApplicableHeaderTradeSettlement', [
            !cancels && el('ram:PaymentReference', inv.number),
            el('ram:InvoiceCurrencyCode', 'EUR'),
            iban &&
              el('ram:SpecifiedTradeSettlementPaymentMeans', [
                el('ram:TypeCode', '58'), // SEPA credit transfer
                el('ram:PayeePartyCreditorFinancialAccount', [el('ram:IBANID', iban), el('ram:AccountName', inv.seller.name)]),
                inv.seller.bic && el('ram:PayeeSpecifiedCreditorFinancialInstitution', [el('ram:BICID', compactId(inv.seller.bic))]),
              ]),
            totals.byRate.map((r) =>
              el('ram:ApplicableTradeTax', [
                el('ram:CalculatedAmount', r.tax),
                el('ram:TypeCode', 'VAT'),
                reason && el('ram:ExemptionReason', reason),
                el('ram:BasisAmount', r.net),
                el('ram:CategoryCode', category),
                code && el('ram:ExemptionReasonCode', code),
                el('ram:RateApplicablePercent', r.rate),
              ]),
            ),
            !oneDay && el('ram:BillingSpecifiedPeriod', [date('ram:StartDateTime', d.serviceFrom), date('ram:EndDateTime', d.serviceTo)]),
            // BR-CO-25: an amount due needs a due date or terms.
            !cancels && el('ram:SpecifiedTradePaymentTerms', [d.dueDate ? date('ram:DueDateDateTime', d.dueDate) : el('ram:Description', paymentTermsText(d.language))]),
            el('ram:SpecifiedTradeSettlementHeaderMonetarySummation', [
              el('ram:LineTotalAmount', fromCents(d.lines.reduce((sum, l) => sum + lineNet(l), 0n))),
              el('ram:TaxBasisTotalAmount', totals.net),
              el('ram:TaxTotalAmount', totals.tax, { currencyID: 'EUR' }),
              el('ram:GrandTotalAmount', totals.gross),
              el('ram:DuePayableAmount', totals.gross),
            ]),
            cancels && el('ram:InvoiceReferencedDocument', [el('ram:IssuerAssignedID', cancels.number), date('ram:FormattedIssueDateTime', cancels.issueDate, 'qdt')]),
          ]),
        ]),
      ],
      Object.fromEntries(Object.entries(CII_NS).map(([p, uri]) => [`xmlns:${p}`, uri])),
    ),
  )
}
