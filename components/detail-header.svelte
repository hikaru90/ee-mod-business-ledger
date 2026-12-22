<script lang="ts">
  import ArrowLeft from '@lucide/svelte/icons/arrow-left'
  import { Button, PageHeader, resolve } from 'eigen-sdk/official/ui'
  import type { Snippet } from 'svelte'

  /** The head of one page inside the ledger (an invoice, a document, the settings): back first, then its own actions. */
  let { title, description, back, lead, actions }: { title: string; description?: string | null; back: { href: string; label: string }; lead?: Snippet; actions?: Snippet } = $props()
</script>

<PageHeader {title} part="business-ledger" {description} {lead} actions={all} />

{#snippet all()}
  <Button variant="ghost" href={resolve(back.href)}><ArrowLeft />{back.label}</Button>
  {@render actions?.()}
{/snippet}
