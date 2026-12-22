/** Why an e-invoice could not be built or read. The caller words the code; `detail` says what exactly. */
export const E_INVOICE_ERROR_CODES = [
  // building: the invoice may not leave the house like this
  'number_missing', 'no_lines', 'totals_mismatch', 'service_period_reversed',
  'seller_address_missing', 'seller_tax_id_missing', 'seller_vat_id_missing',
  'customer_vat_id_missing', 'customer_id_missing', 'vat_not_allowed', 'vat_rate_missing', 'exemption_note_missing',
  'cancelled_invoice_missing', 'cancellation_not_negative', 'illegal_character', 'unprintable_character',
  // reading
  'too_large', 'malformed_xml', 'doctype_refused', 'unsupported_format', 'unreadable_pdf', 'unreadable_value',
] as const
export type EInvoiceErrorCode = (typeof E_INVOICE_ERROR_CODES)[number]

export class EInvoiceError extends Error {
  readonly code: EInvoiceErrorCode
  constructor(code: EInvoiceErrorCode, detail: string, options?: ErrorOptions) {
    super(`${code}: ${detail}`, options)
    this.name = 'EInvoiceError'
    this.code = code
  }
}
