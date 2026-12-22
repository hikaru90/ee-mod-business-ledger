<script lang="ts">
  import { Badge, Button, Dialog, docTitle, Empty, enhance, Field, Input, Item, PageFrame, type PageProps, PillTabs, resolve, Select, Table, Text } from 'eigen-sdk/official/ui'
  import ReceiptText from '@lucide/svelte/icons/receipt-text'
  import Settings from '@lucide/svelte/icons/settings'
  import { tick } from 'svelte'
  import LedgerHeader from '../../../../components/ledger-header.svelte'
  import { outcomeText, type Outcome } from '../../../../components/outcome'
  import { formatDay, money, stateOf } from '../../../../invoices/labels'
  import { m } from '../../../../ui/words'
  import type { actions, load } from './+page.server'

  let { data, form }: PageProps<typeof load, typeof actions> = $props()
  const outcome = $derived((form ?? null) as Outcome | null)
  const base = resolve('/m/business-ledger/invoices')
  const isIn = $derived(data.direction === 'in')
  const filtered = $derived(Boolean(data.filters.state || data.filters.year || data.filters.q))

  const ALL = 'all'
  let filterForm = $state<HTMLFormElement | null>(null)
  let receiveForm = $state<HTMLFormElement | null>(null)
  let fileInput = $state<HTMLInputElement | null>(null)
  let receiving = $state(false)
  let exportOpen = $state(false)
  // the last full year is what is usually handed on
  // svelte-ignore state_referenced_locally
  let exportYear = $state(String(data.years[1]))

  const states = $derived([
    { value: ALL, label: m.invoices_filter_all() },
    { value: 'draft', label: isIn ? m.invoices_filter_draft_in() : m.invoices_filter_draft_out() },
    { value: 'open', label: m.invoices_filter_open() },
    { value: 'settled', label: m.invoices_filter_settled() },
    { value: 'unfiled', label: m.invoices_filter_unfiled() },
  ])
  async function applyFilters() {
    await tick()
    filterForm?.requestSubmit()
  }
  const query = (over: Record<string, string>) =>
    `?${new URLSearchParams({
      tab: data.direction,
      ...(data.filters.state ? { state: data.filters.state } : {}),
      ...(data.filters.year ? { year: String(data.filters.year) } : {}),
      ...(data.filters.q ? { q: data.filters.q } : {}),
      ...over,
    }).toString()}`
</script>

<svelte:head>
  <title>{docTitle(m.invoices_title(), m.ledger_title())}</title>
</svelte:head>

<PageFrame testid="invoices-page">
  <LedgerHeader current="invoices" manage actions={actionButtons} />
<div class="@container mt-6 flex min-w-0 flex-col gap-6">
  {#if !data.ledgerIncluded}<Text as="p" tone="muted">{m.invoices_plan_refusal()}</Text>{/if}
  {#if data.exportEmpty}<Text as="p" tone="muted">{m.invoices_export_empty({ year: data.exportEmpty })}</Text>{/if}
  {#if outcomeText(outcome)}<Text as="p" tone="destructive" data-testid="invoices-error">{outcomeText(outcome)}</Text>{/if}

  <dl class="grid grid-cols-2 gap-4 @3xl:grid-cols-4" data-testid="invoices-summary">
    {#each [
      { id: 'open-out', label: m.invoices_sum_open_out(), value: money(data.summary.openOut), overdue: data.summary.overdueOut },
      { id: 'open-in', label: m.invoices_sum_open_in(), value: money(data.summary.openIn), overdue: data.summary.overdueIn },
      { id: 'review', label: m.invoices_sum_review(), value: String(data.summary.toReview), overdue: 0 },
      { id: 'drafts', label: m.invoices_sum_drafts(), value: String(data.summary.drafts), overdue: 0 },
    ] as s (s.id)}
      <div class="flex min-w-0 flex-col gap-1 rounded-lg border p-4">
        <Text as="dt" size="small" tone="muted">{s.label}</Text>
        <dd class="flex flex-wrap items-center gap-2">
          <Text class="font-medium tabular-nums">{s.value}</Text>
          {#if s.overdue > 0}<Badge variant="outline" dot="bad">{m.invoices_sum_overdue({ count: String(s.overdue) })}</Badge>{/if}
        </dd>
      </div>
    {/each}
  </dl>

  <div class="flex flex-wrap items-center gap-3">
    <PillTabs
      resolved
      tabs={[
        { id: 'in', label: m.invoices_tab_in(), href: '?tab=in' },
        { id: 'out', label: m.invoices_tab_out(), href: '?tab=out' },
      ]}
      current={data.direction}
      label={m.invoices_title()}
      testId="invoices-tabs"
    />
    {#key data.direction}
      <form method="GET" bind:this={filterForm} class="flex min-w-0 basis-full flex-wrap items-center gap-2 @3xl:flex-1 @3xl:basis-0" data-testid="invoices-filters">
        <input type="hidden" name="tab" value={data.direction} />
        <Select.Root type="single" name="state" value={data.filters.state ?? ALL} onValueChange={() => void applyFilters()}>
          <Select.Trigger aria-label={m.invoices_filter_state()}>{states.find((s) => s.value === (data.filters.state ?? ALL))?.label}</Select.Trigger>
          <Select.Content>
            {#each states as s (s.value)}<Select.Item value={s.value} label={s.label}>{s.label}</Select.Item>{/each}
          </Select.Content>
        </Select.Root>
        <Select.Root type="single" name="year" value={data.filters.year ? String(data.filters.year) : ALL} onValueChange={() => void applyFilters()}>
          <Select.Trigger aria-label={m.invoices_filter_year()}>{data.filters.year ?? m.invoices_filter_all_years()}</Select.Trigger>
          <Select.Content>
            <Select.Item value={ALL} label={m.invoices_filter_all_years()}>{m.invoices_filter_all_years()}</Select.Item>
            {#each data.years as y (y)}<Select.Item value={String(y)} label={String(y)}>{y}</Select.Item>{/each}
          </Select.Content>
        </Select.Root>
        <div class="min-w-48 flex-1">
          <Input type="search" name="q" value={data.filters.q} placeholder={m.invoices_search_placeholder()} aria-label={m.invoices_search()} />
        </div>
        <Button type="submit" variant="outline">{m.invoices_search()}</Button>
      </form>
    {/key}
  </div>

  {#if data.items.length === 0}
    <Empty.Root class="border" data-testid="invoices-empty">
      <Empty.Header>
        <Empty.Media variant="icon"><ReceiptText /></Empty.Media>
        <Empty.Title>{filtered ? m.invoices_empty_filtered() : isIn ? m.invoices_empty_in() : m.invoices_empty_out()}</Empty.Title>
        <Empty.Description>{filtered ? m.invoices_empty_filtered_body() : isIn ? m.invoices_empty_in_body() : m.invoices_empty_out_body()}</Empty.Description>
      </Empty.Header>
    </Empty.Root>
  {:else}
    <!-- Narrow: one card per invoice, so its amounts are never scrolled out of sight. -->
    <div class="flex flex-col gap-2 @3xl:hidden" data-testid="invoices-cards">
      {#each data.items as i (i.id)}
        {@const s = stateOf(i)}
        <Item.Root variant="outline">
          {#snippet child({ props })}
            <a {...props} href={resolve(`/m/business-ledger/invoices/${i.id}`)}>
              <Item.Content class="min-w-0">
                <Item.Title>{i.counterparty ?? i.filename ?? m.invoices_unnamed()}</Item.Title>
                <Item.Description>{[i.number, i.issueDate && formatDay(i.issueDate)].filter(Boolean).join(' · ') || m.invoices_no_number()}</Item.Description>
              </Item.Content>
              <div class="flex shrink-0 flex-col items-end gap-1">
                <Text class="font-medium tabular-nums">{i.status === 'draft' && i.gross === '0.00' ? '—' : money(i.gross, i.currency)}</Text>
                <Badge variant="outline" dot={s.dot}>{s.label}</Badge>
              </div>
            </a>
          {/snippet}
        </Item.Root>
      {/each}
    </div>
    <div class="hidden @3xl:block">
    <Table.Root data-testid="invoices-table">
      <Table.Header>
        <Table.Row>
          <Table.Head>{isIn ? m.invoices_col_supplier() : m.invoices_col_customer()}</Table.Head>
          <Table.Head>{m.invoices_col_number()}</Table.Head>
          <Table.Head>{m.invoices_col_date()}</Table.Head>
          <Table.Head>{m.invoices_col_due()}</Table.Head>
          <Table.Head>{m.invoices_col_state()}</Table.Head>
          <Table.Head class="text-right">{m.invoices_col_total()}</Table.Head>
          <Table.Head class="text-right">{m.invoices_col_open()}</Table.Head>
        </Table.Row>
      </Table.Header>
      <Table.Body>
        {#each data.items as i (i.id)}
          {@const s = stateOf(i)}
          <Table.Row data-testid="invoice-row">
            <Table.Cell>
              <a class="font-medium underline-offset-4 hover:underline" href={resolve(`/m/business-ledger/invoices/${i.id}`)}>{i.counterparty ?? i.filename ?? m.invoices_unnamed()}</a>
            </Table.Cell>
            <Table.Cell>{i.number ?? '—'}</Table.Cell>
            <Table.Cell>{formatDay(i.issueDate)}</Table.Cell>
            <Table.Cell>{formatDay(i.dueDate)}</Table.Cell>
            <Table.Cell>
              <div class="flex items-center gap-1">
                <Badge variant="outline" dot={s.dot}>{s.label}</Badge>
                {#if i.kind === 'cancellation'}<Badge variant="muted">{m.invoices_cancellation()}</Badge>{/if}
              </div>
            </Table.Cell>
            <Table.Cell class="text-right tabular-nums">{i.status === 'draft' && i.gross === '0.00' ? '—' : money(i.gross, i.currency)}</Table.Cell>
            <Table.Cell class="text-right tabular-nums">{i.status === 'draft' || i.open === '0.00' ? '—' : money(i.open, i.currency)}</Table.Cell>
          </Table.Row>
        {/each}
      </Table.Body>
    </Table.Root>
    </div>
    {#if data.nextOffset !== null}
      <div class="flex items-center"><Button variant="outline" href={query({ offset: String(data.nextOffset) })}>{m.invoices_more()}</Button></div>
    {/if}
  {/if}
</div>
</PageFrame>

{#snippet actionButtons()}
  <Button variant="ghost" href={`${base}/settings`} data-testid="invoices-settings"><Settings />{m.invoices_settings()}</Button>
  <Button variant="outline" onclick={() => (exportOpen = true)} data-testid="invoices-export">{m.invoices_export()}</Button>
  <form
    method="POST"
    action="?/receive"
    enctype="multipart/form-data"
    bind:this={receiveForm}
    use:enhance={() => {
      receiving = true
      return async ({ update }) => {
        await update()
        receiving = false
      }
    }}
  >
    <input bind:this={fileInput} type="file" name="file" multiple accept=".pdf,.xml,.png,.jpg,.jpeg" class="sr-only" tabindex="-1" aria-label={m.invoices_receive()} onchange={() => receiveForm?.requestSubmit()} />
    <Button type="button" variant="outline" disabled={receiving || !data.ledgerIncluded} onclick={() => fileInput?.click()} data-testid="invoices-receive">
      {receiving ? m.invoices_receiving() : m.invoices_receive()}
    </Button>
  </form>
  <Button variant="accent" href={data.ledgerIncluded ? `${base}/new` : undefined} disabled={!data.ledgerIncluded} data-testid="invoices-new">{m.invoices_new()}</Button>
{/snippet}

<Dialog.Root bind:open={exportOpen}>
  <Dialog.Content>
    <Dialog.Header>
      <Dialog.Title>{m.invoices_export_title()}</Dialog.Title>
      <Dialog.Description>{m.invoices_export_body()}</Dialog.Description>
    </Dialog.Header>
    <Field.Field>
      <Field.Label for="export-year">{m.invoices_filter_year()}</Field.Label>
      <Select.Root type="single" bind:value={exportYear}>
        <Select.Trigger id="export-year" class="w-full">{exportYear}</Select.Trigger>
        <Select.Content>
          {#each data.years as y (y)}<Select.Item value={String(y)} label={String(y)}>{y}</Select.Item>{/each}
        </Select.Content>
      </Select.Root>
    </Field.Field>
    <Dialog.Footer>
      <Button variant="outline" onclick={() => (exportOpen = false)}>{m.invoices_close()}</Button>
      <Button variant="accent" href={resolve(`/api/m/business-ledger/export?year=${exportYear}`)} data-sveltekit-reload data-testid="invoices-export-go">{m.invoices_download()}</Button>
    </Dialog.Footer>
  </Dialog.Content>
</Dialog.Root>
