import type { ArchiveDocType, ArchiveDocumentMetadata, ArchiveRetentionClass } from 'eigen-sdk/official'

/** The archive is the core's (archive.* tools); these are the shapes its answers have, as the pages read them. */
export const ARCHIVED_CLASSES = ['voucher', 'business_letter', 'books', 'tax_other'] as const satisfies readonly ArchiveRetentionClass[]
export type ArchivedClass = ArchiveRetentionClass
export const DOC_TYPES = [
  'invoice_in', 'invoice_out', 'credit_note', 'receipt', 'bank_statement', 'contract', 'offer', 'order', 'order_confirmation',
  'complaint', 'letter_in', 'letter_out', 'payroll', 'assessment_notice', 'tax_return', 'annual_statement', 'procedure_doc', 'other',
] as const satisfies readonly ArchiveDocType[]
export const HOLD_REASONS = ['audit', 'appeal', 'litigation', 'reservation', 'other'] as const
export type HoldReason = (typeof HOLD_REASONS)[number]
export const DOCUMENT_STATUSES = ['active', 'voided'] as const

type Actor = { id: string; name: string }
export type ArchiveDocument = {
  id: string
  number: string
  originalSha256: string
  filename: string
  mime: string
  size: number
  retentionClass: ArchivedClass
  receivedAt: string
  documentDate: string | null
  retainUntil: string
  status: (typeof DOCUMENT_STATUSES)[number]
  voidReason: string | null
  currentVersion: number
  createdAt: string
  createdBy: Actor
}
export type ArchiveListItem = ArchiveDocument & { docType: ArchiveDocType; counterpartyName: string | null }
export type ArchiveHold = {
  id: string
  fiscalYear: number | null
  documentIds: string[] | null
  reason: HoldReason
  note: string | null
  createdAt: string
  createdBy: Actor
  releasedAt: string | null
  releasedBy: Actor | null
  releaseReason: string | null
}
export type ArchiveSettings = { financialInstitution: boolean; updatedAt: string }
export type ArchiveDocumentDetail = {
  document: ArchiveDocument
  metadata: ArchiveDocumentMetadata
  renditions: { id: string; kind: string; sha256: string; mime: string; filename: string; createdAt: string; actor: Actor }[]
  links: { id: string; toRef: string; relation: string; at: string; actor: Actor }[]
  holds: ArchiveHold[]
}
export type ArchiveHistory = {
  versions: { version: number; at: string; actor: Actor; reason: string; retentionClass: ArchivedClass; metadata: ArchiveDocumentMetadata }[]
  events: { seq: number; at: string; actor: Actor; kind: string; payload: unknown; hash: string }[]
}
/** ledger.status: the head of each tamper-proof ledger and who witnesses it. */
export type LedgerStatus = {
  witnessing: 'cloud' | 'none'
  ledgers: { ledger: string; seq: number; witnessState: 'witnessed' | 'behind' | 'unwitnessed'; lastVerify: { at: string; ok: boolean } | null }[]
}

/** archive.law's answer: each class's period and legal basis, and whether vouchers run 10 years here. */
export type ArchiveLaw = {
  classes: Record<ArchivedClass, { years: number; basis: string }>
  financialInstitution: boolean
}

/** What archive.law answers: one row per class (years as they apply here, the law's own years, the basis). */
export type LawAnswer = {
  financialInstitution: boolean
  classes: { retentionClass: ArchivedClass; years: number; lawYears: number; basis: string }[]
}

/** archive.law's rows, keyed by class, as the pages read them. */
export const lawByClass = (a: LawAnswer): ArchiveLaw => ({
  financialInstitution: a.financialInstitution,
  classes: Object.fromEntries(a.classes.map((c) => [c.retentionClass, { years: c.years, basis: c.basis }])) as ArchiveLaw['classes'],
})
