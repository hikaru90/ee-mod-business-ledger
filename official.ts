// The Business ledger as an official module: built by the core's scripts/module-build and loaded by its
// module host. Its tables are its own (migrations/, schema mod_business_ledger); what must be kept for
// years goes to the core's sealed archive and tamper-proof ledger (server/outbox.ts). Its pages
// (routes/: /m/business-ledger) are clients of the invoices.*, archive.* and ledger.* tools.
import { defineOfficialModule, type OfficialModuleContext } from 'eigen-sdk/official'
import { ledgerManifest } from './manifest'
import { bindLedger, liveInvoicesPort, startTick } from './server/live'
import { createInvoiceTools } from './tools'

let stopTick: (() => void) | null = null

export default defineOfficialModule({
  manifest: ledgerManifest,
  tools: (ctx: OfficialModuleContext) => {
    bindLedger(ctx)
    return createInvoiceTools({ port: liveInvoicesPort })
  },
  start: (ctx: OfficialModuleContext) => {
    bindLedger(ctx)
    stopTick?.()
    stopTick = startTick(ctx)
  },
  stop: () => {
    stopTick?.()
    stopTick = null
  },
})
