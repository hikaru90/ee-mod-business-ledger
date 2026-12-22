<script lang="ts">
  import { Button, docTitle, PageFrame, type PageProps, resolve, Text } from 'eigen-sdk/official/ui'
  import DetailHeader from '../../../../../components/detail-header.svelte'
  import OutEditor from '../../../../../components/out-editor.svelte'
  import type { Outcome } from '../../../../../components/outcome'
  import { m } from '../../../../../ui/words'
  import type { actions, load } from './+page.server'

  let { data, form }: PageProps<typeof load, typeof actions> = $props()
</script>

<svelte:head><title>{docTitle(m.invoices_new(), m.invoices_title())}</title></svelte:head>

<PageFrame testid="invoice-new">
<DetailHeader title={m.invoices_new()} back={{ href: '/m/business-ledger/invoices?tab=out', label: m.invoices_back() }} />
<div class="@container mt-2 flex min-w-0 flex-col gap-6">
  {#if !data.settings.seller}
    <div class="flex flex-wrap items-center justify-between gap-3 rounded-lg border p-4" data-testid="invoice-setup">
      <Text as="p">{m.invoices_setup_needed()}</Text>
      <Button variant="outline" href={resolve('/m/business-ledger/invoices/settings')}>{m.invoices_setup_open()}</Button>
    </div>
  {/if}
  <OutEditor initial={data.draft} settings={data.settings} today={data.today} outcome={(form ?? null) as Outcome | null} />
</div>
</PageFrame>
