/** What the invoice service refuses, typed so the tools map it to a code without reading the message. */
export const INVOICE_ERROR_CODES = ['not_found', 'invalid', 'not_draft', 'already', 'blocked', 'has_payments', 'changed'] as const
export type InvoiceErrorCode = (typeof INVOICE_ERROR_CODES)[number]

export class InvoiceError extends Error {
  readonly code: InvoiceErrorCode
  readonly details?: Record<string, unknown>
  constructor(code: InvoiceErrorCode, message: string, details?: Record<string, unknown>) {
    super(message)
    this.name = 'InvoiceError'
    this.code = code
    this.details = details
  }
}
