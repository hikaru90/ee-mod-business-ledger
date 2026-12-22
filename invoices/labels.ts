import { uiLocale } from 'eigen-sdk/official/ui'
import type { Category, Finding, InTreatment, InvoiceListItem, OutTreatment, PaymentAccount, UNITS } from './types'
import { formatDay } from '../archive/labels'
import { m } from '../ui/words'

/** Invoices in the reader's words. Lookups by closed sets only. */
type Words = () => string

export const CATEGORY: Record<Category, Words> = {
  goods: m.invoices_cat_goods, external_services: m.invoices_cat_external_services, software: m.invoices_cat_software, telecom: m.invoices_cat_telecom, office: m.invoices_cat_office,
  equipment: m.invoices_cat_equipment, rent: m.invoices_cat_rent, travel: m.invoices_cat_travel, entertainment: m.invoices_cat_entertainment, vehicle: m.invoices_cat_vehicle,
  advertising: m.invoices_cat_advertising, insurance: m.invoices_cat_insurance, bank_fees: m.invoices_cat_bank_fees, advice: m.invoices_cat_advice, training: m.invoices_cat_training,
  shipping: m.invoices_cat_shipping, taxes_dues: m.invoices_cat_taxes_dues, other: m.invoices_cat_other,
}
export const OUT_TREATMENT: Record<OutTreatment, { label: Words; hint: Words }> = {
  standard: { label: m.invoices_out_standard, hint: m.invoices_out_standard_hint },
  small_business: { label: m.invoices_out_small_business, hint: m.invoices_out_small_business_hint },
  reverse_charge: { label: m.invoices_out_reverse_charge, hint: m.invoices_out_reverse_charge_hint },
  intra_eu_supply: { label: m.invoices_out_intra_eu_supply, hint: m.invoices_out_intra_eu_supply_hint },
  export: { label: m.invoices_out_export, hint: m.invoices_out_export_hint },
  exempt: { label: m.invoices_out_exempt, hint: m.invoices_out_exempt_hint },
}
export const IN_TREATMENT: Record<InTreatment, { label: Words; hint: Words }> = {
  domestic_vat: { label: m.invoices_in_domestic_vat, hint: m.invoices_in_domestic_vat_hint },
  small_business: { label: m.invoices_in_small_business, hint: m.invoices_in_small_business_hint },
  reverse_charge: { label: m.invoices_in_reverse_charge, hint: m.invoices_in_reverse_charge_hint },
  eu_acquisition: { label: m.invoices_in_eu_acquisition, hint: m.invoices_in_eu_acquisition_hint },
  exempt: { label: m.invoices_in_exempt, hint: m.invoices_in_exempt_hint },
  no_vat: { label: m.invoices_in_no_vat, hint: m.invoices_in_no_vat_hint },
}
export const UNIT: Record<(typeof UNITS)[number], Words> = {
  HUR: m.invoices_unit_HUR, DAY: m.invoices_unit_DAY, MON: m.invoices_unit_MON, C62: m.invoices_unit_C62, LS: m.invoices_unit_LS, KMT: m.invoices_unit_KMT, KGM: m.invoices_unit_KGM,
}
export const ACCOUNT: Record<PaymentAccount, Words> = {
  bank: m.invoices_acc_bank, card: m.invoices_acc_card, cash: m.invoices_acc_cash, paypal: m.invoices_acc_paypal, private: m.invoices_acc_private, offset: m.invoices_acc_offset,
}
const EVENT: Record<string, Words> = {
  drafted: m.invoices_event_drafted, draft_changed: m.invoices_event_draft_changed, finalized: m.invoices_event_finalized, received: m.invoices_event_received, read: m.invoices_event_read,
  suggested: m.invoices_event_suggested, recorded: m.invoices_event_recorded, paid: m.invoices_event_paid, payment_reversed: m.invoices_event_payment_reversed,
  filed: m.invoices_event_filed, unfiled: m.invoices_event_unfiled, cancelled: m.invoices_event_cancelled,
}
export const eventLabel = (kind: string, payload?: unknown) =>
  kind === 'suggested' && (payload as { failed?: boolean } | null)?.failed ? m.invoices_event_suggested_failed() : (EVENT[kind]?.() ?? kind)

const PROBLEM: Record<string, Words> = {
  profile_not_an_e_invoice: m.invp_profile_not_an_e_invoice, profile_missing: m.invp_unknown_profile, profile_unknown: m.invp_unknown_profile, totals_mismatch: m.invp_totals_mismatch,
  number_missing: m.invp_missing, issue_date_missing: m.invp_missing, supplier_missing: m.invp_missing, supplier_country_missing: m.invp_missing, buyer_country_missing: m.invp_missing, vat_breakdown_missing: m.invp_missing,
  date_unreadable: m.invp_unreadable, amount_rounded: m.invp_shortened, text_shortened: m.invp_shortened, partly_prepaid: m.invp_partly_prepaid, credit_note: m.invp_credit_note,
  too_large: m.invp_unreadable, malformed_xml: m.invp_unreadable, doctype_refused: m.invp_unreadable, unsupported_format: m.invp_unknown_profile, unreadable_pdf: m.invp_unreadable, unreadable_value: m.invp_unreadable, password_protected: m.invp_password,
}

const treatmentWord = (t: string) => (OUT_TREATMENT as Record<string, { label: Words }>)[t]?.label() ?? (IN_TREATMENT as Record<string, { label: Words }>)[t]?.label() ?? t
const categoryWord = (c: string) => (CATEGORY as Record<string, Words>)[c]?.() ?? c

const pct = (rate: string) => new Intl.NumberFormat(uiLocale(), { maximumFractionDigits: 2 }).format(Number(rate))
export const percent = (rate: string) => pct(rate)

/** Every finding the checks can make (checks.ts, service.ts), in words. */
const FINDING: Record<string, (p: Record<string, string>) => string> = {
  seller_address_missing: () => m.invf_seller_address_missing(), seller_tax_id_missing: () => m.invf_seller_tax_id_missing(), seller_vat_id_malformed: () => m.invf_seller_vat_id_malformed(),
  seller_vat_id_missing: () => m.invf_seller_vat_id_missing(), seller_iban_missing: () => m.invf_seller_iban_missing(), customer_address_missing: () => m.invf_customer_address_missing(),
  customer_address_optional: () => m.invf_customer_address_optional(), customer_vat_id_missing: () => m.invf_customer_vat_id_missing(), customer_vat_id_malformed: () => m.invf_customer_vat_id_malformed(),
  customer_id_missing: () => m.invf_customer_id_missing(), customer_not_in_other_eu_state: () => m.invf_customer_not_in_other_eu_state(), no_lines: () => m.invf_no_lines(), total_not_positive: () => m.invf_total_not_positive(),
  service_period_reversed: () => m.invf_service_period_reversed(), issue_date_future: () => m.invf_issue_date_future(), due_before_issue: () => m.invf_due_before_issue(),
  small_business_charges_vat: () => m.invf_small_business_charges_vat(), not_a_small_business: () => m.invf_not_a_small_business(), small_business_other_treatment: () => m.invf_small_business_other_treatment(),
  standard_without_vat: () => m.invf_standard_without_vat(), vat_rate_unknown: (p) => m.invf_vat_rate_unknown({ rate: pct(p.rate!) }), reduced_rate_used: () => m.invf_reduced_rate_used(),
  foreign_customer_with_vat: () => m.invf_foreign_customer_with_vat(), vat_not_allowed: () => m.invf_vat_not_allowed(), domestic_reverse_charge: () => m.invf_domestic_reverse_charge(),
  export_inside_eu: () => m.invf_export_inside_eu(), exemption_note_missing: () => m.invf_exemption_note_missing(),
  supplier_missing: () => m.invf_supplier_missing(), supplier_address_missing: () => m.invf_supplier_address_missing(), supplier_tax_id_missing: () => m.invf_supplier_tax_id_missing(),
  issue_date_missing: () => m.invf_issue_date_missing(), amounts_missing: () => m.invf_amounts_missing(), treatment_missing: () => m.invf_treatment_missing(), category_missing: () => m.invf_category_missing(),
  number_missing: () => m.invf_number_missing(), number_optional: () => m.invf_number_optional(), amounts_do_not_add_up: (p) => m.invf_amounts_do_not_add_up({ rate: pct(p.rate!) }),
  vat_does_not_match_rate: (p) => m.invf_vat_does_not_match_rate({ rate: pct(p.rate!) }), foreign_currency: (p) => m.invf_foreign_currency({ currency: p.currency! }), domestic_without_vat: () => m.invf_domestic_without_vat(),
  vat_shown_but_not_owed: () => m.invf_vat_shown_but_not_owed(), you_owe_the_vat: () => m.invf_you_owe_the_vat(), supplier_not_in_other_eu_state: () => m.invf_supplier_not_in_other_eu_state(),
  possible_duplicate: (p) => m.invf_possible_duplicate({ number: p.number! }), e_invoice_problem: (p) => m.invf_e_invoice_problem({ problem: PROBLEM[p.problem!]?.() ?? p.problem! }), no_e_invoice: () => m.invf_no_e_invoice(),
  suggestions_unavailable: () => m.invf_suggestions_unavailable(), treatment_differs: (p) => m.invf_treatment_differs({ suggested: treatmentWord(p.suggested!) }), category_differs: (p) => m.invf_category_differs({ suggested: categoryWord(p.suggested!) }),
}
export const findingText = (f: Finding) => FINDING[f.code]?.(f.params ?? {}) ?? f.code
export const FINDING_CODES = Object.keys(FINDING)

/** "1190.00" → "1.190,00 €". Display only: Number() is exact enough to print twelve digits. */
export const money = (amount: string, currency = 'EUR') => new Intl.NumberFormat(uiLocale(), { style: 'currency', currency }).format(Number(amount))

export type Dot = 'on' | 'wait' | 'off' | 'bad'
/** The one state a list row shows: the thing that most needs doing. */
export function stateOf(i: Pick<InvoiceListItem, 'status' | 'direction' | 'overdue' | 'paymentState' | 'filedAt'>): { label: string; dot: Dot } {
  if (i.status === 'draft') return i.direction === 'in' ? { label: m.invoices_state_check(), dot: 'wait' } : { label: m.invoices_state_draft(), dot: 'off' }
  if (i.status === 'cancelled') return { label: m.invoices_state_cancelled(), dot: 'off' }
  if (i.overdue) return { label: m.invoices_state_overdue(), dot: 'bad' }
  if (i.paymentState === 'paid') return i.filedAt ? { label: m.invoices_state_filed(), dot: 'on' } : { label: m.invoices_state_paid(), dot: 'on' }
  if (i.paymentState === 'overpaid') return { label: m.invoices_state_overpaid(), dot: 'wait' }
  return { label: i.paymentState === 'partly_paid' ? m.invoices_state_partly_paid() : m.invoices_state_open(), dot: 'wait' }
}
export { formatDay }

const ISO =
  'AD AE AF AG AI AL AM AO AR AS AT AU AW AX AZ BA BB BD BE BF BG BH BI BJ BL BM BN BO BQ BR BS BT BW BY BZ CA CC CD CF CG CH CI CK CL CM CN CO CR CU CV CW CX CY CZ DE DJ DK DM DO DZ EC EE EG EH ER ES ET FI FJ FK FM FO FR GA GB GD GE GF GG GH GI GL GM GN GP GQ GR GT GU GW GY HK HN HR HT HU ID IE IL IM IN IO IQ IR IS IT JE JM JO JP KE KG KH KI KM KN KP KR KW KY KZ LA LB LC LI LK LR LS LT LU LV LY MA MC MD ME MF MG MH MK ML MM MN MO MP MQ MR MS MT MU MV MW MX MY MZ NA NC NE NF NG NI NL NO NP NR NU NZ OM PA PE PF PG PH PK PL PM PN PR PS PT PW PY QA RE RO RS RU RW SA SB SC SD SE SG SH SI SJ SK SL SM SN SO SR SS ST SV SX SY SZ TC TD TF TG TH TJ TK TL TM TN TO TR TT TV TW TZ UA UG UM US UY UZ VA VC VE VG VI VN VU WF WS YE YT ZA ZM ZW'.split(' ')
export const countryName = (code: string) => new Intl.DisplayNames([uiLocale()], { type: 'region' }).of(code) ?? code
/** Germany and its neighbours first, then every country by name. */
export function countries(): { code: string; name: string }[] {
  const near = ['DE', 'AT', 'CH', 'FR', 'NL', 'BE', 'LU', 'PL', 'CZ', 'DK']
  const rest = ISO.filter((c) => !near.includes(c)).map((code) => ({ code, name: countryName(code) }))
  return [...near.map((code) => ({ code, name: countryName(code) })), ...rest.sort((a, b) => a.name.localeCompare(b.name, uiLocale()))]
}
