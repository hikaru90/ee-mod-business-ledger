import type { OfficialModuleManifestFull } from 'eigen-sdk/official'
import { INVOICE_TOOL_NAMES } from './tools'

/**
 * The Business ledger (id business-ledger): the company's invoices, sent and received, and its way to
 * the archive. The sealed archive and the tamper-proof ledger themselves are the core's. Part of the
 * Professional plan (`ledger`): taking in anything new needs it, reading and exporting never does.
 */
export const ledgerManifest: OfficialModuleManifestFull = {
  id: 'business-ledger',
  name: 'Business ledger',
  version: '0.1.0',
  description: 'Write invoices, take in the ones you receive, mark them as paid and filed — with every document kept the way the tax office asks.',
  tools: [...INVOICE_TOOL_NAMES],
  // The books are there from the start; an owner can still switch the module off.
  system: true,
  // The core refuses a module that does not own its id as a namespace, even with no tool under it.
  toolNamespaces: ['business-ledger', 'invoices'],
  permissions: { roles: ['admin', 'member', 'agent'] },
}
