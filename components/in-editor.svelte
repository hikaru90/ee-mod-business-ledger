<script lang="ts">
  import { Button, Dialog, enhance, Field, Heading, Input, Text } from 'eigen-sdk/official/ui'
  import Plus from '@lucide/svelte/icons/plus'
  import Trash2 from '@lucide/svelte/icons/trash-2'
  import type { Snippet } from 'svelte'
  import { blocks, checkIn, differs } from '../invoices/checks'
  import { CATEGORY, IN_TREATMENT, money } from '../invoices/labels'
  import { divRound, fromCents, toCents, toScaled } from '../invoices/money'
  import { CATEGORIES, IN_TREATMENTS, type Category, type InDraft, type InTreatment, type InvoiceDetail, type Party } from '../invoices/types'
  import { m } from '../ui/words'
  import ChoiceSelect from './choice-select.svelte'
  import DecimalInput from './decimal-input.svelte'
  import Findings from './findings.svelte'
  import { outcomeText, type Outcome } from './outcome'
  import PartyFields from './party-fields.svelte'
  import Proposal from './proposal.svelte'

  /** A received invoice before it is recorded: what was read, for a person to compare with the file next to it. */
  let { detail, today, outcome, more }: { detail: InvoiceDetail; today: string; outcome: Outcome | null; more?: Snippet } = $props()

  const NOBODY: Party = { name: '', street: '', postcode: '', city: '', country: 'DE' }
  // the editor owns its copy
  // svelte-ignore state_referenced_locally
  const first = $state.snapshot(detail.in!) as InDraft
  let draft = $state<InDraft & { supplier: Party }>({ ...first, supplier: first.supplier ?? { ...NOBODY } })
  let busy = $state<string | null>(null)
  let recordOpen = $state(false)

  const complete = $derived(draft.amounts.every((a) => a.rate && a.net && a.tax && a.gross))
  const invoice = $derived({ ...draft, supplier: draft.supplier.name.trim() ? draft.supplier : null, number: draft.number?.trim() || null })
  const json = $derived(JSON.stringify(invoice))
  let savedAs = $state(JSON.stringify(first))
  const dirty = $derived(json !== savedAs)
  const gross = $derived(fromCents(draft.amounts.reduce((s, a) => s + (a.gross ? toCents(a.gross) : 0n), 0n)))
  const grossText = $derived(/^[A-Z]{3}$/.test(draft.currency) ? money(gross, draft.currency) : gross)
  /** What only the server knows (another invoice with this number, the e-invoice's own problems) comes with the page. */
  const findings = $derived([
    ...checkIn(
      { ...invoice, amounts: invoice.amounts.filter((a) => a.rate && a.net && a.tax && a.gross) },
      {
        today,
        duplicateOf: detail.findings.find((f) => f.code === 'possible_duplicate')?.params?.number ?? null,
        eInvoice: detail.readFrom === 'e_invoice',
        readProblems: detail.findings.filter((f) => f.code === 'e_invoice_problem').map((f) => f.params!.problem!),
      },
    ),
    ...detail.findings.filter((f) => f.code === 'suggestions_unavailable'),
    ...differs({ treatment: draft.treatment, category: draft.category }, detail.suggestions),
  ])
  const treatments = IN_TREATMENTS.map((t) => ({ value: t, label: IN_TREATMENT[t].label(), hint: IN_TREATMENT[t].hint() }))
  const categories = CATEGORIES.map((c) => ({ value: c, label: CATEGORY[c]() }))

  const DAYS = [
    { key: 'issueDate', label: m.invoices_field_issue_date() },
    { key: 'dueDate', label: m.invoices_field_due() },
    { key: 'serviceFrom', label: m.invoices_field_service_from() },
    { key: 'serviceTo', label: m.invoices_field_service_to() },
  ] as const

  /** Rate and total typed: net and VAT follow, unless the person already put them in. */
  function complement(a: InDraft['amounts'][number]) {
    if (!a.rate || !a.gross || a.net || a.tax) return
    const g = toCents(a.gross)
    const net = divRound(g * 10_000n, 10_000n + toScaled(a.rate, 2))
    a.net = fromCents(net)
    a.tax = fromCents(g - net)
  }

  const submit =
    (which: string) =>
    () => {
      busy = which
      const sent = json
      return async ({ result, update }: { result: { type: string }; update: (o?: { reset?: boolean }) => Promise<void> }) => {
        await update({ reset: false })
        busy = null
        if (result.type === 'success') savedAs = sent
        recordOpen = false
      }
    }
</script>

<div class="@container flex min-w-0 flex-col gap-6" data-testid="invoice-review">
  <Text as="p" tone="muted">
    {detail.readFrom === 'e_invoice' ? m.invoices_read_e_invoice() : detail.findings.some((f) => f.code === 'suggestions_unavailable') ? m.invoices_read_no_ai() : detail.readFrom === 'pdf_text' ? m.invoices_read_pdf_text() : m.invoices_read_none()}
  </Text>

  <section class="flex flex-col gap-4 rounded-lg border p-4">
    <Field.Field>
      <Field.Label for="category">{m.invoices_section_category()}</Field.Label>
      <ChoiceSelect id="category" bind:value={draft.category} options={categories} testid="invoice-category" />
    </Field.Field>
    {#if detail.suggestions.category}
      <Proposal suggestion={detail.suggestions.category} word={(c) => CATEGORY[c as Category]()} value={draft.category} onuse={(c) => (draft.category = c as Category)} testid="proposal-category" />
    {/if}
    <Field.Field>
      <Field.Label for="in-treatment">{m.invoices_field_treatment()}</Field.Label>
      <ChoiceSelect id="in-treatment" bind:value={draft.treatment} options={treatments} testid="invoice-treatment" />
      {#if draft.treatment}<Field.Description>{IN_TREATMENT[draft.treatment].hint()}</Field.Description>{/if}
    </Field.Field>
    {#if detail.suggestions.treatment}
      <Proposal suggestion={detail.suggestions.treatment} word={(c) => IN_TREATMENT[c as InTreatment].label()} value={draft.treatment} onuse={(c) => (draft.treatment = c as InTreatment)} testid="proposal-treatment" />
    {/if}
  </section>

  <section class="flex flex-col gap-4 rounded-lg border p-4">
    <Heading level={3}>{m.invoices_section_amounts()}</Heading>
    <Text as="p" size="small" tone="muted">{m.invoices_amounts_hint()}</Text>
    {#each draft.amounts as a, n (n)}
      <div class="grid grid-cols-2 items-end gap-3 @md:grid-cols-[0.8fr_1fr_1fr_1fr_auto]" data-testid="invoice-amount">
        <Field.Field>
          <Field.Label for="a-rate-{n}">{m.invoices_field_rate()}</Field.Label>
          <DecimalInput id="a-rate-{n}" bind:value={a.rate} onchange={() => complement(a)} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="a-gross-{n}">{m.invoices_field_gross()}</Field.Label>
          <DecimalInput id="a-gross-{n}" bind:value={a.gross} onchange={() => complement(a)} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="a-net-{n}">{m.invoices_field_net()}</Field.Label>
          <DecimalInput id="a-net-{n}" bind:value={a.net} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="a-tax-{n}">{m.invoices_field_tax()}</Field.Label>
          <DecimalInput id="a-tax-{n}" bind:value={a.tax} />
        </Field.Field>
        <div class="flex h-8 items-center justify-end">
          <Button type="button" variant="ghost" size="icon" aria-label={m.invoices_amount_remove()} onclick={() => draft.amounts.splice(n, 1)}><Trash2 /></Button>
        </div>
      </div>
    {/each}
    <div class="flex items-center">
      <Button type="button" variant="outline" onclick={() => draft.amounts.push({ rate: draft.amounts.length ? '' : '19.00', net: '', tax: '', gross: '' })} data-testid="invoice-add-amount"><Plus />{m.invoices_amount_add()}</Button>
    </div>
  </section>

  <section class="flex flex-col gap-4 rounded-lg border p-4">
    <Heading level={3}>{m.invoices_details()}</Heading>
    <div class="grid gap-4 @md:grid-cols-2">
      <Field.Field>
        <Field.Label for="number">{m.invoices_field_number()}</Field.Label>
        <Input id="number" value={draft.number ?? ''} oninput={(e) => (draft.number = e.currentTarget.value)} autocomplete="off" />
      </Field.Field>
      <Field.Field>
        <Field.Label for="currency">{m.invoices_field_currency()}</Field.Label>
        <Input id="currency" value={draft.currency} maxlength={3} oninput={(e) => (draft.currency = e.currentTarget.value.toUpperCase())} autocomplete="off" />
      </Field.Field>
      {#each DAYS as { key, label } (key)}
        <Field.Field>
          <Field.Label for={key}>{label}</Field.Label>
          <Input id={key} type="date" value={draft[key] ?? ''} oninput={(e) => (draft[key] = e.currentTarget.value || null)} />
        </Field.Field>
      {/each}
    </div>
  </section>

  <section class="flex flex-col gap-4 rounded-lg border p-4">
    <Heading level={3}>{m.invoices_section_supplier()}</Heading>
    <PartyFields bind:party={draft.supplier} prefix="supplier" />
  </section>

  <Findings {findings} />

  <div class="flex flex-col gap-3">
    {#if outcomeText(outcome)}<Text as="p" tone="destructive" data-testid="invoice-error">{outcomeText(outcome)}</Text>{/if}
    <div class="flex flex-wrap items-center gap-2">
      <Button variant="accent" disabled={!complete || blocks(findings) || busy !== null} onclick={() => (recordOpen = true)} data-testid="invoice-record">{m.invoices_record()}</Button>
      <form method="POST" action="?/saveRecord" use:enhance={submit('save')}>
        <input type="hidden" name="invoice" value={json} />
        <Button type="submit" variant="outline" disabled={!complete || !dirty || busy !== null} data-testid="invoice-save">
          {busy === 'save' ? m.invoices_saving() : dirty ? m.invoices_save() : m.invoices_saved()}
        </Button>
      </form>
      {@render more?.()}
    </div>
  </div>
</div>

<Dialog.Root bind:open={recordOpen}>
  <Dialog.Content>
    <Dialog.Header>
      <Dialog.Title>{m.invoices_record_title()}</Dialog.Title>
      <Dialog.Description>{m.invoices_record_body()}</Dialog.Description>
    </Dialog.Header>
    <dl class="grid grid-cols-[auto_1fr] gap-x-4 gap-y-2 rounded-md border p-4">
      <Text as="dt" tone="muted">{m.invoices_col_supplier()}</Text>
      <Text as="dd" class="text-right">{draft.supplier.name}</Text>
      <Text as="dt" tone="muted">{m.invoices_section_category()}</Text>
      <Text as="dd" class="text-right">{draft.category ? CATEGORY[draft.category]() : ''}</Text>
      <Text as="dt" tone="muted">{m.invoices_field_treatment()}</Text>
      <Text as="dd" class="text-right">{draft.treatment ? IN_TREATMENT[draft.treatment].label() : ''}</Text>
      <Text as="dt" tone="muted">{m.invoices_total_gross()}</Text>
      <Text as="dd" class="text-right font-medium tabular-nums">{grossText}</Text>
    </dl>
    <Text as="p" size="small" tone="muted">{m.invoices_finish_you_decide()}</Text>
    <form method="POST" action="?/record" use:enhance={submit('record')}>
      <input type="hidden" name="invoice" value={json} />
      <Dialog.Footer>
        <Button type="button" variant="outline" onclick={() => (recordOpen = false)}>{m.invoices_close()}</Button>
        <Button type="submit" variant="accent" disabled={busy !== null} data-testid="invoice-record-confirm">{busy === 'record' ? m.invoices_saving() : m.invoices_record()}</Button>
      </Dialog.Footer>
    </form>
  </Dialog.Content>
</Dialog.Root>
