<script lang="ts">
  import { Badge, Button, Dialog, docTitle, enhance, Field, Heading, Input, Item, PageFrame, resolve, Select, Table, Text, Textarea, type PageProps } from 'eigen-sdk/official/ui'
  import DetailHeader from '../../../../../components/detail-header.svelte'
  import {
    classLabel,
    docTypeLabel,
    eventKindLabel,
    formatDay,
    formatMoment,
    formatSize,
    holdReasonLabel,
  } from '../../../../../archive/labels'
  import { m } from '../../../../../ui/words'
  import type { actions, load } from './+page.server'

  /**
   * One archived document: the original file (previewed when the browser can show it), what is known
   * about it, how long it is kept and why, and everything that ever happened to it. The owner and
   * admins correct its details or void it; the file itself never changes.
   */
  let { data, form }: PageProps<typeof load, typeof actions> = $props()

  const doc = $derived(data.detail.document)
  const meta = $derived(data.detail.metadata)
  const law = $derived(data.law.classes[doc.retentionClass])
  const fileUrl = $derived(resolve(`/api/m/business-ledger/archive/${doc.id}`))
  const preview = $derived(
    doc.mime === 'application/pdf' ? 'pdf' : /^image\/(png|jpeg|gif|webp)$/.test(doc.mime) ? 'image' : null,
  )
  const activeHolds = $derived(data.detail.holds.filter((h) => h.releasedAt === null))

  type Outcome = { action?: string; kind?: 'plan' | 'denied' | 'error'; error?: string }
  const out = $derived((form ?? null) as Outcome | null)
  const errorOf = (action: string) => {
    if (out?.action !== action || !out.error) return null
    if (out.kind === 'plan') return m.archive_plan_refusal()
    if (out.kind === 'denied') return m.archive_denied()
    if (out.error === 'missing_reason') return m.archive_missing_reason()
    if (out.error === 'missing_class') return m.archive_missing_class()
    return out.error
  }

  let amendOpen = $state(false)
  let voidOpen = $state(false)
  let amendType = $state<string>(data.detail.metadata.docType)
  let amendClass = $state<string>(data.detail.document.retentionClass)

  function closeOnSuccess(close: () => void) {
    return () =>
      async ({ result, update }: { result: { type: string }; update: () => Promise<void> }) => {
        await update()
        if (result.type === 'success') close()
      }
  }
</script>

<svelte:head>
  <title>{docTitle(doc.number, m.archive_title())}</title>
</svelte:head>

{#snippet lead()}
  <div class="flex items-center gap-2">
    {#if doc.status === 'voided'}
      <Badge variant="muted" dot="off">{m.archive_status_voided()}</Badge>
    {:else}
      <Badge variant="outline" dot="on">{m.archive_status_active()}</Badge>
    {/if}
    {#if activeHolds.length > 0}<Badge variant="outline" dot="wait">{m.archive_held()}</Badge>{/if}
  </div>
{/snippet}
{#snippet headActions()}
  {#if data.manage && doc.status === 'active'}
    <Button variant="outline" onclick={() => (amendOpen = true)} data-testid="archive-amend-open">{m.archive_amend()}</Button>
    <Button variant="destructive" onclick={() => (voidOpen = true)} data-testid="archive-void-open">{m.archive_void()}</Button>
  {/if}
{/snippet}

<PageFrame testid="archive-document">
<DetailHeader title={doc.number} description={`${doc.filename} · ${formatSize(doc.size)}`} back={{ href: '/m/business-ledger/archive', label: m.archive_back() }} {lead} actions={headActions} />
<div class="@container mt-6 flex min-w-0 flex-col gap-8">
  {#if doc.status === 'voided' && doc.voidReason}
    <Text as="p" tone="muted">{m.archive_voided_because({ reason: doc.voidReason })}</Text>
  {/if}

  <div class="grid gap-6 @4xl:grid-cols-2">
    <section class="flex min-w-0 flex-col gap-3 rounded-lg border p-4">
      <div class="flex flex-wrap items-center justify-between gap-3">
        <Heading level={3}>{m.archive_original()}</Heading>
        <Button variant="outline" href={fileUrl} download={doc.filename}>{m.archive_download()}</Button>
      </div>
      {#if preview === 'pdf'}
        <iframe title={doc.filename} src={fileUrl} class="h-[32rem] w-full rounded-md border"></iframe>
      {:else if preview === 'image'}
        <img src={fileUrl} alt={doc.filename} class="max-h-[32rem] w-full rounded-md border object-contain" />
      {:else}
        <Text as="p" tone="muted">{m.archive_no_preview()}</Text>
      {/if}
      <div class="break-all"><Text size="mono" tone="muted">SHA-256 {doc.originalSha256}</Text></div>
    </section>

    <section class="flex min-w-0 flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.archive_details()}</Heading>
      <dl class="grid grid-cols-[auto_1fr] gap-x-4 gap-y-2">
        <Text as="dt" tone="muted">{m.archive_col_type()}</Text>
        <Text as="dd">{docTypeLabel(meta.docType)}</Text>
        <Text as="dt" tone="muted">{m.archive_col_counterparty()}</Text>
        <Text as="dd">{meta.counterparty?.name ?? '—'}</Text>
        <Text as="dt" tone="muted">{m.archive_col_date()}</Text>
        <Text as="dd">{formatDay(meta.documentDate ?? null)}</Text>
        <Text as="dt" tone="muted">{m.archive_field_number()}</Text>
        <Text as="dd">{meta.number ?? '—'}</Text>
        <Text as="dt" tone="muted">{m.archive_received()}</Text>
        <Text as="dd">{formatMoment(doc.receivedAt)}</Text>
        <Text as="dt" tone="muted">{m.archive_filed_by()}</Text>
        <Text as="dd">{doc.createdBy.name}</Text>
      </dl>
      <div class="flex flex-col gap-2 rounded-md border p-4">
        <div class="flex flex-wrap items-center gap-2">
          <Badge variant="secondary">{classLabel(doc.retentionClass)}</Badge>
          <Text>{m.archive_kept_until({ until: formatDay(doc.retainUntil) })}</Text>
        </div>
        {#if law}
          <Text as="p" size="small" tone="muted">{m.archive_law_line({ years: String(doc.retentionClass === 'voucher' && data.law.financialInstitution ? 10 : law.years), basis: law.basis })}</Text>
        {/if}
      </div>
    </section>
  </div>

  {#if data.detail.holds.length > 0}
    <section class="flex min-w-0 flex-col gap-3">
      <Heading level={3}>{m.archive_holds_title()}</Heading>
      {#each data.detail.holds as hold (hold.id)}
        <Item.Root variant="outline">
          <Item.Content>
            <Item.Title>
              {hold.fiscalYear !== null
                ? m.archive_hold_year({ year: String(hold.fiscalYear) })
                : m.archive_hold_documents({ count: String(hold.documentIds?.length ?? 0) })}
              · {holdReasonLabel(hold.reason)}
            </Item.Title>
            <Item.Description>
              {hold.releasedAt
                ? m.archive_hold_released({ when: formatMoment(hold.releasedAt), reason: hold.releaseReason ?? '' })
                : m.archive_hold_since({ when: formatMoment(hold.createdAt), who: hold.createdBy.name })}
            </Item.Description>
          </Item.Content>
        </Item.Root>
      {/each}
    </section>
  {/if}

  {#if data.detail.renditions.length > 0 || data.detail.links.length > 0}
    <section class="flex min-w-0 flex-col gap-3">
      <Heading level={3}>{m.archive_renditions()}</Heading>
      {#each data.detail.renditions as r (r.id)}
        <Item.Root variant="outline">
          <Item.Content>
            <Item.Title>{r.filename}</Item.Title>
            <Item.Description>{r.kind} · {formatMoment(r.createdAt)} · {r.actor.name}</Item.Description>
          </Item.Content>
          <Item.Actions>
            <Button variant="outline" size="xs" href={`${fileUrl}?rendition=${encodeURIComponent(r.id)}`}>{m.archive_open()}</Button>
          </Item.Actions>
        </Item.Root>
      {/each}
      {#each data.detail.links as l (l.id)}
        <Item.Root variant="outline">
          <Item.Content>
            <Item.Title>{l.relation}</Item.Title>
            <Item.Description>{l.toRef} · {formatMoment(l.at)}</Item.Description>
          </Item.Content>
        </Item.Root>
      {/each}
    </section>
  {/if}

  <section class="flex min-w-0 flex-col gap-3">
    <Heading level={3}>{m.archive_versions()}</Heading>
    <Table.Root>
      <Table.Header>
        <Table.Row>
          <Table.Head>{m.archive_version()}</Table.Head>
          <Table.Head>{m.archive_when()}</Table.Head>
          <Table.Head>{m.archive_who()}</Table.Head>
          <Table.Head>{m.archive_col_class()}</Table.Head>
          <Table.Head>{m.archive_why()}</Table.Head>
        </Table.Row>
      </Table.Header>
      <Table.Body>
        {#each data.history.versions as v (v.version)}
          <Table.Row>
            <Table.Cell>{v.version}</Table.Cell>
            <Table.Cell>{formatMoment(v.at)}</Table.Cell>
            <Table.Cell>{v.actor.name}</Table.Cell>
            <Table.Cell>{classLabel(v.retentionClass)}</Table.Cell>
            <Table.Cell>{v.reason}</Table.Cell>
          </Table.Row>
        {/each}
      </Table.Body>
    </Table.Root>
  </section>

  <section class="flex min-w-0 flex-col gap-3">
    <div class="flex flex-col gap-1">
      <Heading level={3}>{m.archive_chain()}</Heading>
      <Text as="p" tone="muted">{m.archive_chain_intro()}</Text>
    </div>
    <Table.Root>
      <Table.Header>
        <Table.Row>
          <Table.Head>#</Table.Head>
          <Table.Head>{m.archive_what()}</Table.Head>
          <Table.Head>{m.archive_when()}</Table.Head>
          <Table.Head>{m.archive_who()}</Table.Head>
          <Table.Head>{m.archive_hash()}</Table.Head>
        </Table.Row>
      </Table.Header>
      <Table.Body>
        {#each data.history.events as e (e.seq)}
          <Table.Row>
            <Table.Cell>{e.seq}</Table.Cell>
            <Table.Cell>{eventKindLabel(e.kind)}</Table.Cell>
            <Table.Cell>{formatMoment(e.at)}</Table.Cell>
            <Table.Cell>{e.actor.name}</Table.Cell>
            <Table.Cell><Text size="mono" tone="muted">{e.hash.slice(0, 12)}</Text></Table.Cell>
          </Table.Row>
        {/each}
      </Table.Body>
    </Table.Root>
  </section>
</div>
</PageFrame>

{#if data.manage}
  <Dialog.Root bind:open={amendOpen}>
    <Dialog.Content>
      <Dialog.Header>
        <Dialog.Title>{m.archive_amend_title()}</Dialog.Title>
        <Dialog.Description>{m.archive_amend_intro()}</Dialog.Description>
      </Dialog.Header>
      <form method="POST" action="?/amend" class="@container flex flex-col gap-4" use:enhance={closeOnSuccess(() => (amendOpen = false))}>
        <Field.Field>
          <Field.Label for="amend-type">{m.archive_field_type()}</Field.Label>
          <Select.Root type="single" name="docType" bind:value={amendType}>
            <Select.Trigger id="amend-type">{docTypeLabel(amendType)}</Select.Trigger>
            <Select.Content>
              {#each data.docTypes as t (t)}
                <Select.Item value={t} label={docTypeLabel(t)}>{docTypeLabel(t)}</Select.Item>
              {/each}
            </Select.Content>
          </Select.Root>
        </Field.Field>
        <Field.Field>
          <Field.Label for="amend-class">{m.archive_field_class()}</Field.Label>
          <Select.Root type="single" name="retentionClass" bind:value={amendClass}>
            <Select.Trigger id="amend-class">{classLabel(amendClass)}</Select.Trigger>
            <Select.Content>
              {#each data.classes as c (c)}
                <Select.Item value={c} label={classLabel(c)}>{classLabel(c)} · {m.archive_years({ years: String(c === 'voucher' && data.law.financialInstitution ? 10 : data.law.classes[c].years) })}</Select.Item>
              {/each}
            </Select.Content>
          </Select.Root>
          <Field.Description>{m.archive_amend_class_hint()}</Field.Description>
        </Field.Field>
        <div class="grid gap-4 @sm:grid-cols-2">
          <Field.Field>
            <Field.Label for="amend-date">{m.archive_field_date()}</Field.Label>
            <Input id="amend-date" name="documentDate" type="date" value={meta.documentDate ?? ''} />
          </Field.Field>
          <Field.Field>
            <Field.Label for="amend-number">{m.archive_field_number()}</Field.Label>
            <Input id="amend-number" name="number" value={meta.number ?? ''} />
          </Field.Field>
        </div>
        <Field.Field>
          <Field.Label for="amend-counterparty">{m.archive_field_counterparty()}</Field.Label>
          <Input id="amend-counterparty" name="counterparty" value={meta.counterparty?.name ?? ''} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="amend-reason">{m.archive_field_reason()}</Field.Label>
          <Textarea id="amend-reason" name="reason" required />
        </Field.Field>
        {#if errorOf('amend')}<Text as="p" tone="destructive" data-testid="archive-amend-error">{errorOf('amend')}</Text>{/if}
        <Dialog.Footer>
          <Button type="button" variant="outline" onclick={() => (amendOpen = false)}>{m.archive_close()}</Button>
          <Button type="submit">{m.archive_amend_submit()}</Button>
        </Dialog.Footer>
      </form>
    </Dialog.Content>
  </Dialog.Root>

  <Dialog.Root bind:open={voidOpen}>
    <Dialog.Content>
      <Dialog.Header>
        <Dialog.Title>{m.archive_void_title()}</Dialog.Title>
        <Dialog.Description>{m.archive_void_intro()}</Dialog.Description>
      </Dialog.Header>
      <form method="POST" action="?/void" class="flex flex-col gap-4" use:enhance={closeOnSuccess(() => (voidOpen = false))}>
        <Field.Field>
          <Field.Label for="void-reason">{m.archive_field_reason()}</Field.Label>
          <Textarea id="void-reason" name="reason" required />
        </Field.Field>
        {#if errorOf('void')}<Text as="p" tone="destructive">{errorOf('void')}</Text>{/if}
        <Dialog.Footer>
          <Button type="button" variant="outline" onclick={() => (voidOpen = false)}>{m.archive_close()}</Button>
          <Button type="submit" variant="destructive">{m.archive_void_submit()}</Button>
        </Dialog.Footer>
      </form>
    </Dialog.Content>
  </Dialog.Root>
{/if}
