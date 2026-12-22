<script lang="ts">
  import { PageHeader } from 'eigen-sdk/official/ui'
  import type { Snippet } from 'svelte'
  import { m } from '../ui/words'

  /** The Business ledger's head: its two parts as tabs. The invoices are the owner's and admins'; a member sees the archive only. */
  let { current, manage, actions }: { current: 'invoices' | 'archive'; manage: boolean; actions?: Snippet } = $props()
  const tabs = $derived(
    manage
      ? [
          { id: 'invoices', label: m.ledger_tab_invoices(), href: '/m/business-ledger/invoices' },
          { id: 'archive', label: m.ledger_tab_archive(), href: '/m/business-ledger/archive' },
        ]
      : [],
  )
</script>

<PageHeader title={m.ledger_title()} part="business-ledger" {tabs} {current} {actions} navTestId="ledger-tabs" />
