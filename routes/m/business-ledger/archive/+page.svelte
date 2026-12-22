<script lang="ts">
  import { Badge, Button, Dialog, docTitle, Empty, enhance, Field, Heading, Input, Item, PageFrame, resolve, Select, Switch, Table, Text, Textarea, type PageProps } from 'eigen-sdk/official/ui'
  import { tick } from 'svelte'
  import Archive from '@lucide/svelte/icons/archive'
  import LedgerHeader from '../../../../components/ledger-header.svelte'
  import { classHint, classLabel, docTypeLabel, formatDay, formatMoment, holdReasonLabel } from '../../../../archive/labels'
  import { m } from '../../../../ui/words'
  import type { actions, load } from './+page.server'

  /**
   * Business ledger › Archive: what the company must keep (invoices, letters, books), unchangeable for
   * its legal period. A filter row, the documents, an upload dialog; for the owner and admins the
   * chain's status, legal holds, the retention setting and the full check.
   */
  let { data, form }: PageProps<typeof load, typeof actions> = $props()

  type Outcome = {
    action?: string
    kind?: 'plan' | 'denied' | 'error'
    error?: string
    holdId?: string
    put?: { documentId: string; number: string; retainUntil: string; existing: boolean }
    verify?: {
      at: string
      ledger: { ok: boolean; count: number; firstBadSeq?: number; reason?: string }
      blobs: { ok: boolean; checked: number; bad: { sha256: string; reason: string }[] }
    }
  }
  const out = $derived((form ?? null) as Outcome | null)
  const outcomeOf = (action: string) => (out?.action === action ? out : null)

  /** The person-facing words for a refusal: the plan's own sentence, or the tool's. */
  const errorText = (o: Outcome | null) => {
    if (!o?.error) return null
    if (o.kind === 'plan') return m.archive_plan_refusal()
    if (o.kind === 'denied') return m.archive_denied()
    if (o.error === 'missing_file') return m.archive_missing_file()
    if (o.error === 'missing_class') return m.archive_missing_class()
    if (o.error === 'missing_hold') return m.archive_missing_hold()
    if (o.error === 'missing_reason') return m.archive_missing_reason()
    return o.error
  }

  const ALL = 'all'
  let filterForm = $state<HTMLFormElement | null>(null)
  let year = $state(data.filters.year === null ? ALL : String(data.filters.year))
  let cls = $state(data.filters.retentionClass ?? ALL)
  let status = $state(data.filters.status ?? ALL)
  /** A filter changed: submit the filter form (a GET, so the address keeps the filters). */
  async function applyFilters() {
    await tick()
    filterForm?.requestSubmit()
  }

  const classes = $derived(Object.entries(data.law.classes) as [string, { years: number; basis: string }][])
  const yearsOf = (c: string, years: number) =>
    c === 'voucher' && data.law.financialInstitution ? 10 : years

  // Upload dialog.
  let uploadOpen = $state(false)
  let uploading = $state(false)
  let putClass = $state('voucher')
  let putType = $state('invoice_in')
  const putOutcome = $derived(outcomeOf('put'))
  const planBlocked = $derived(data.ledgerIncluded === false)

  // Admin: hold dialog, the setting, the check.
  let holdOpen = $state(false)
  let holdReason = $state('audit')
  let settingsForm = $state<HTMLFormElement | null>(null)
  let financialInstitution = $state(data.settings?.financialInstitution ?? false)
  let verifying = $state(false)
  const verify = $derived(outcomeOf('verify')?.verify ?? null)

  const witness = $derived.by(() => {
    const chain = data.chain
    if (!chain) return null
    const head = chain.archive
    if (chain.witnessing === 'none' || !head || head.witnessState === 'unwitnessed')
      return { dot: 'off' as const, label: m.archive_witness_none() }
    if (head.witnessState === 'behind') return { dot: 'wait' as const, label: m.archive_witness_behind() }
    return { dot: 'on' as const, label: m.archive_witness_ok() }
  })
  const chainCheck = $derived.by(() => {
    const last = data.chain?.archive?.lastVerify ?? null
    if (!last) return { dot: 'wait' as const, label: m.archive_chain_unchecked() }
    return last.ok
      ? { dot: 'on' as const, label: m.archive_chain_ok({ when: formatMoment(last.at) }) }
      : { dot: 'bad' as const, label: m.archive_chain_bad({ when: formatMoment(last.at) }) }
  })
</script>

<svelte:head>
  <title>{docTitle(m.archive_title(), m.ledger_title())}</title>
</svelte:head>

{#snippet uploadButton()}
  <Button variant="accent" onclick={() => (uploadOpen = true)} disabled={planBlocked} data-testid="archive-upload">{m.archive_upload()}</Button>
{/snippet}

<PageFrame testid="archive-page">
<LedgerHeader current="archive" manage={data.manage} actions={uploadButton} />
<div class="@container mt-6 flex min-w-0 flex-col gap-8">
  <section class="flex flex-col gap-4">
    <Text as="p" tone="muted">{m.archive_intro()}</Text>
    {#if planBlocked}
      <Text as="p" tone="muted" data-testid="archive-plan-note">{m.archive_plan_refusal()}</Text>
    {/if}

    {#if data.chain}
      <div class="flex flex-wrap items-center gap-2" data-testid="archive-status">
        <Badge variant="outline" dot={chainCheck.dot}>{chainCheck.label}</Badge>
        {#if witness}<Badge variant="outline" dot={witness.dot}>{witness.label}</Badge>{/if}
      </div>
    {/if}

    <form
      method="GET"
      bind:this={filterForm}
      class="flex flex-wrap items-center gap-2"
      data-testid="archive-filters"
    >
      <Select.Root type="single" name="year" bind:value={year} onValueChange={() => void applyFilters()}>
        <Select.Trigger aria-label={m.archive_filter_year()}>
          {year === ALL ? m.archive_filter_all_years() : year}
        </Select.Trigger>
        <Select.Content>
          <Select.Item value={ALL} label={m.archive_filter_all_years()}>{m.archive_filter_all_years()}</Select.Item>
          {#each data.years as y (y)}
            <Select.Item value={String(y)} label={String(y)}>{y}</Select.Item>
          {/each}
        </Select.Content>
      </Select.Root>
      <Select.Root type="single" name="class" bind:value={cls} onValueChange={() => void applyFilters()}>
        <Select.Trigger aria-label={m.archive_filter_class()}>
          {cls === ALL ? m.archive_filter_all_classes() : classLabel(cls)}
        </Select.Trigger>
        <Select.Content>
          <Select.Item value={ALL} label={m.archive_filter_all_classes()}>{m.archive_filter_all_classes()}</Select.Item>
          {#each classes as [c] (c)}
            <Select.Item value={c} label={classLabel(c)}>{classLabel(c)}</Select.Item>
          {/each}
        </Select.Content>
      </Select.Root>
      <Select.Root type="single" name="status" bind:value={status} onValueChange={() => void applyFilters()}>
        <Select.Trigger aria-label={m.archive_filter_status()}>
          {status === 'active' ? m.archive_status_active() : status === 'voided' ? m.archive_status_voided() : m.archive_filter_all_statuses()}
        </Select.Trigger>
        <Select.Content>
          <Select.Item value={ALL} label={m.archive_filter_all_statuses()}>{m.archive_filter_all_statuses()}</Select.Item>
          <Select.Item value="active" label={m.archive_status_active()}>{m.archive_status_active()}</Select.Item>
          <Select.Item value="voided" label={m.archive_status_voided()}>{m.archive_status_voided()}</Select.Item>
        </Select.Content>
      </Select.Root>
      <div class="min-w-48 flex-1">
        <Input type="search" name="q" value={data.filters.q} placeholder={m.archive_search_placeholder()} aria-label={m.archive_search()} />
      </div>
      <Button type="submit" variant="outline">{m.archive_search()}</Button>
    </form>

    {#if data.items.length === 0}
      <Empty.Root class="border" data-testid="archive-empty">
        <Empty.Header>
          <Empty.Media variant="icon"><Archive /></Empty.Media>
          <Empty.Title>{data.filters.q || data.filters.year || data.filters.retentionClass || data.filters.status ? m.archive_empty_filtered() : m.archive_empty_title()}</Empty.Title>
          <Empty.Description>{m.archive_empty_body()}</Empty.Description>
        </Empty.Header>
      </Empty.Root>
    {:else}
      <Table.Root data-testid="archive-table">
        <Table.Header>
          <Table.Row>
            <Table.Head>{m.archive_col_number()}</Table.Head>
            <Table.Head>{m.archive_col_file()}</Table.Head>
            <Table.Head>{m.archive_col_type()}</Table.Head>
            <Table.Head>{m.archive_col_counterparty()}</Table.Head>
            <Table.Head>{m.archive_col_date()}</Table.Head>
            <Table.Head>{m.archive_col_class()}</Table.Head>
            <Table.Head>{m.archive_col_retain_until()}</Table.Head>
            <Table.Head>{m.archive_col_status()}</Table.Head>
          </Table.Row>
        </Table.Header>
        <Table.Body>
          {#each data.items as doc (doc.id)}
            <Table.Row data-testid="archive-row">
              <Table.Cell>
                <a class="font-medium underline-offset-4 hover:underline" href={resolve(`/m/business-ledger/archive/${doc.id}`)}>{doc.number}</a>
              </Table.Cell>
              <Table.Cell><Text truncate class="max-w-56">{doc.filename}</Text></Table.Cell>
              <Table.Cell>{docTypeLabel(doc.docType)}</Table.Cell>
              <Table.Cell>{doc.counterpartyName ?? '—'}</Table.Cell>
              <Table.Cell>{formatDay(doc.documentDate)}</Table.Cell>
              <Table.Cell><Badge variant="secondary">{classLabel(doc.retentionClass)}</Badge></Table.Cell>
              <Table.Cell>{formatDay(doc.retainUntil)}</Table.Cell>
              <Table.Cell>
                {#if doc.status === 'voided'}
                  <Badge variant="muted" dot="off">{m.archive_status_voided()}</Badge>
                {:else}
                  <Badge variant="outline" dot="on">{m.archive_status_active()}</Badge>
                {/if}
              </Table.Cell>
            </Table.Row>
          {/each}
        </Table.Body>
      </Table.Root>
      {#if data.nextCursor}
        <div class="flex items-center">
          <Button
            variant="outline"
            href={`?${new URLSearchParams({
              ...(data.filters.year !== null ? { year: String(data.filters.year) } : {}),
              ...(data.filters.retentionClass ? { class: data.filters.retentionClass } : {}),
              ...(data.filters.status ? { status: data.filters.status } : {}),
              ...(data.filters.q ? { q: data.filters.q } : {}),
              cursor: data.nextCursor,
            }).toString()}`}
          >
            {m.archive_more()}
          </Button>
        </div>
      {/if}
    {/if}
  </section>

  {#if data.manage}
    <section class="flex flex-col gap-6" data-testid="archive-admin">
      <div class="flex flex-col gap-1">
        <Heading level={2}>{m.archive_admin_title()}</Heading>
        <Text as="p" tone="muted">{m.archive_admin_intro()}</Text>
      </div>

      <div class="flex flex-col gap-3 rounded-lg border p-4">
        <div class="flex flex-wrap items-center justify-between gap-3">
          <Heading level={3}>{m.archive_holds_title()}</Heading>
          <Button variant="outline" onclick={() => (holdOpen = true)} data-testid="archive-hold-open">{m.archive_hold_open()}</Button>
        </div>
        <Text as="p" tone="muted">{m.archive_holds_intro()}</Text>
        {#if (data.holds ?? []).length === 0}
          <Text tone="muted">{m.archive_holds_none()}</Text>
        {:else}
          <div class="flex flex-col gap-2">
            {#each data.holds ?? [] as hold (hold.id)}
              <Item.Root variant="outline" data-testid="archive-hold">
                <Item.Content>
                  <Item.Title>
                    {hold.fiscalYear !== null
                      ? m.archive_hold_year({ year: String(hold.fiscalYear) })
                      : m.archive_hold_documents({ count: String(hold.documentIds?.length ?? 0) })}
                    · {holdReasonLabel(hold.reason)}
                  </Item.Title>
                  <Item.Description>
                    {m.archive_hold_since({ when: formatMoment(hold.createdAt), who: hold.createdBy.name })}{hold.note ? ` · ${hold.note}` : ''}
                  </Item.Description>
                </Item.Content>
                <Item.Actions>
                  <form method="POST" action="?/release" use:enhance class="flex flex-wrap items-center gap-2">
                    <input type="hidden" name="holdId" value={hold.id} />
                    <Input name="reason" required placeholder={m.archive_release_reason()} aria-label={m.archive_release_reason()} />
                    <Button type="submit" variant="outline">{m.archive_release()}</Button>
                  </form>
                </Item.Actions>
              </Item.Root>
            {/each}
          </div>
        {/if}
        {#if errorText(outcomeOf('release'))}<Text as="p" tone="destructive">{errorText(outcomeOf('release'))}</Text>{/if}
        {#if errorText(outcomeOf('hold'))}<Text as="p" tone="destructive">{errorText(outcomeOf('hold'))}</Text>{/if}
      </div>

      <form
        method="POST"
        action="?/settings"
        use:enhance
        bind:this={settingsForm}
        class="flex flex-col gap-3 rounded-lg border p-4"
      >
        <Heading level={3}>{m.archive_settings_title()}</Heading>
        <Field.Field orientation="horizontal">
          <Switch
            id="archive-financial"
            name="financialInstitution"
            bind:checked={financialInstitution}
            onCheckedChange={() => void tick().then(() => settingsForm?.requestSubmit())}
          />
          <Field.Content>
            <Field.Label for="archive-financial">{m.archive_settings_financial()}</Field.Label>
            <Field.Description>{m.archive_settings_financial_hint()}</Field.Description>
          </Field.Content>
        </Field.Field>
        {#if errorText(outcomeOf('settings'))}<Text as="p" tone="destructive">{errorText(outcomeOf('settings'))}</Text>{/if}
      </form>

      <form
        method="POST"
        action="?/verify"
        use:enhance={() => {
          verifying = true
          return async ({ update }) => {
            await update()
            verifying = false
          }
        }}
        class="flex flex-col gap-3 rounded-lg border p-4"
      >
        <div class="flex flex-wrap items-center justify-between gap-3">
          <Heading level={3}>{m.archive_verify_title()}</Heading>
          <Button type="submit" variant="outline" disabled={verifying} data-testid="archive-verify">
            {verifying ? m.archive_verifying() : m.archive_verify()}
          </Button>
        </div>
        <Text as="p" tone="muted">{m.archive_verify_intro()}</Text>
        {#if verify}
          <div class="flex flex-col gap-2" data-testid="archive-verify-result">
            <div class="flex flex-wrap items-center gap-2">
              <Badge variant="outline" dot={verify.ledger.ok ? 'on' : 'bad'}>
                {verify.ledger.ok
                  ? m.archive_verify_chain_ok({ count: String(verify.ledger.count) })
                  : m.archive_verify_chain_bad({ seq: String(verify.ledger.firstBadSeq ?? '?') })}
              </Badge>
              <Badge variant="outline" dot={verify.blobs.ok ? 'on' : 'bad'}>
                {verify.blobs.ok
                  ? m.archive_verify_files_ok({ count: String(verify.blobs.checked) })
                  : m.archive_verify_files_bad({ count: String(verify.blobs.bad.length) })}
              </Badge>
              <Text size="small" tone="muted">{formatMoment(verify.at)}</Text>
            </div>
            {#if !verify.ledger.ok && verify.ledger.reason}<Text as="p" tone="destructive">{verify.ledger.reason}</Text>{/if}
            {#each verify.blobs.bad as bad (bad.sha256)}
              <Text as="p" size="mono" tone="destructive">{bad.sha256.slice(0, 12)} · {bad.reason}</Text>
            {/each}
          </div>
        {/if}
        {#if errorText(outcomeOf('verify'))}<Text as="p" tone="destructive">{errorText(outcomeOf('verify'))}</Text>{/if}
      </form>
    </section>
  {/if}
</div>
</PageFrame>

<Dialog.Root bind:open={uploadOpen}>
  <Dialog.Content>
    <Dialog.Header>
      <Dialog.Title>{m.archive_upload_title()}</Dialog.Title>
      <Dialog.Description>{m.archive_upload_intro()}</Dialog.Description>
    </Dialog.Header>
    <form
      method="POST"
      action="?/put"
      enctype="multipart/form-data"
      class="@container flex flex-col gap-4"
      use:enhance={() => {
        uploading = true
        return async ({ result, update }) => {
          uploading = false
          await update({ reset: result.type === 'success' })
        }
      }}
      data-testid="archive-upload-form"
    >
      <Field.Field>
        <Field.Label for="archive-file">{m.archive_field_file()}</Field.Label>
        <Input id="archive-file" name="file" type="file" required />
      </Field.Field>
      <Field.Field>
        <Field.Label for="archive-class">{m.archive_field_class()}</Field.Label>
        <Select.Root type="single" name="retentionClass" bind:value={putClass}>
          <Select.Trigger id="archive-class">
            {classLabel(putClass)} · {m.archive_years({ years: String(yearsOf(putClass, data.law.classes[putClass as keyof typeof data.law.classes]?.years ?? 0)) })}
          </Select.Trigger>
          <Select.Content>
            {#each classes as [c, law] (c)}
              <Select.Item value={c} label={classLabel(c)}>
                <div class="flex min-w-0 flex-col gap-0.5">
                  <Text>{classLabel(c)} · {m.archive_years({ years: String(yearsOf(c, law.years)) })}</Text>
                  <Text size="small" tone="muted">{classHint(c)} ({law.basis})</Text>
                </div>
              </Select.Item>
            {/each}
          </Select.Content>
        </Select.Root>
        <Field.Description>{m.archive_field_class_hint()}</Field.Description>
      </Field.Field>
      <Field.Field>
        <Field.Label for="archive-type">{m.archive_field_type()}</Field.Label>
        <Select.Root type="single" name="docType" bind:value={putType}>
          <Select.Trigger id="archive-type">{docTypeLabel(putType)}</Select.Trigger>
          <Select.Content>
            {#each data.docTypes as t (t)}
              <Select.Item value={t} label={docTypeLabel(t)}>{docTypeLabel(t)}</Select.Item>
            {/each}
          </Select.Content>
        </Select.Root>
      </Field.Field>
      <div class="grid gap-4 @sm:grid-cols-2">
        <Field.Field>
          <Field.Label for="archive-date">{m.archive_field_date()}</Field.Label>
          <Input id="archive-date" name="documentDate" type="date" />
        </Field.Field>
        <Field.Field>
          <Field.Label for="archive-number">{m.archive_field_number()}</Field.Label>
          <Input id="archive-number" name="number" />
        </Field.Field>
      </div>
      <Field.Field>
        <Field.Label for="archive-counterparty">{m.archive_field_counterparty()}</Field.Label>
        <Input id="archive-counterparty" name="counterparty" />
      </Field.Field>
      {#if errorText(putOutcome)}
        <Text as="p" tone="destructive" data-testid="archive-upload-error">{errorText(putOutcome)}</Text>
      {:else if putOutcome?.put}
        <Text as="p" tone="success" data-testid="archive-upload-done">
          {putOutcome.put.existing
            ? m.archive_upload_existing({ number: putOutcome.put.number })
            : m.archive_upload_done({ number: putOutcome.put.number, until: formatDay(putOutcome.put.retainUntil) })}
        </Text>
      {/if}
      <Dialog.Footer>
        <Button type="button" variant="outline" onclick={() => (uploadOpen = false)}>{m.archive_close()}</Button>
        <Button type="submit" variant="accent" disabled={uploading}>{uploading ? m.archive_uploading() : m.archive_upload_submit()}</Button>
      </Dialog.Footer>
    </form>
  </Dialog.Content>
</Dialog.Root>

{#if data.manage}
  <Dialog.Root bind:open={holdOpen}>
    <Dialog.Content>
      <Dialog.Header>
        <Dialog.Title>{m.archive_hold_title()}</Dialog.Title>
        <Dialog.Description>{m.archive_hold_intro()}</Dialog.Description>
      </Dialog.Header>
      <form
        method="POST"
        action="?/hold"
        class="flex flex-col gap-4"
        use:enhance={() =>
          async ({ result, update }) => {
            await update()
            if (result.type === 'success') holdOpen = false
          }}
      >
        <Field.Field>
          <Field.Label for="hold-year">{m.archive_hold_field_year()}</Field.Label>
          <Input id="hold-year" name="fiscalYear" type="number" min="1990" max="2999" required value={String(new Date().getFullYear() - 1)} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="hold-reason">{m.archive_hold_field_reason()}</Field.Label>
          <Select.Root type="single" name="reason" bind:value={holdReason}>
            <Select.Trigger id="hold-reason">{holdReasonLabel(holdReason)}</Select.Trigger>
            <Select.Content>
              {#each data.holdReasons as r (r)}
                <Select.Item value={r} label={holdReasonLabel(r)}>{holdReasonLabel(r)}</Select.Item>
              {/each}
            </Select.Content>
          </Select.Root>
        </Field.Field>
        <Field.Field>
          <Field.Label for="hold-note">{m.archive_hold_field_note()}</Field.Label>
          <Textarea id="hold-note" name="note" />
        </Field.Field>
        <Dialog.Footer>
          <Button type="button" variant="outline" onclick={() => (holdOpen = false)}>{m.archive_close()}</Button>
          <Button type="submit">{m.archive_hold_submit()}</Button>
        </Dialog.Footer>
      </form>
    </Dialog.Content>
  </Dialog.Root>
{/if}
