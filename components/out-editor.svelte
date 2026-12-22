<script lang="ts">
  import { Button, Dialog, enhance, Field, Heading, Input, Text, Textarea } from 'eigen-sdk/official/ui'
  import type { Snippet } from 'svelte'
  import Plus from '@lucide/svelte/icons/plus'
  import Trash2 from '@lucide/svelte/icons/trash-2'
  import { blocks, checkOut, differs } from '../invoices/checks'
  import { money, OUT_TREATMENT, percent, UNIT } from '../invoices/labels'
  import { fromCents, lineNet, totalsOf } from '../invoices/money'
  import { OUT_TREATMENTS, UNITS, type InvoiceSettings, type OutDraft, type OutTreatment, type Suggestions } from '../invoices/types'
  import { m } from '../ui/words'
  import ChoiceSelect from './choice-select.svelte'
  import DecimalInput from './decimal-input.svelte'
  import Findings from './findings.svelte'
  import { outcomeText, type Outcome } from './outcome'
  import PartyFields from './party-fields.svelte'
  import Proposal from './proposal.svelte'

  /**
   * An invoice we send, while it is a draft. Totals and checks run as you type, with the same code the
   * server uses when the invoice is finished.
   */
  let {
    initial,
    settings,
    today,
    suggestions = {},
    saved = false,
    outcome,
    previewHref,
    more,
  }: { initial: OutDraft; settings: InvoiceSettings; today: string; suggestions?: Suggestions; saved?: boolean; outcome: Outcome | null; previewHref?: string; more?: Snippet } = $props()

  // the editor owns its copy; saving does not reset what is being typed

  // svelte-ignore state_referenced_locally
  let draft = $state<OutDraft>($state.snapshot(initial) as OutDraft)
  // svelte-ignore state_referenced_locally
  let savedAs = $state(saved ? JSON.stringify(initial) : '')
  let busy = $state<string | null>(null)
  let finishOpen = $state(false)

  const json = $derived(JSON.stringify(draft))
  const dirty = $derived(json !== savedAs)
  const ready = $derived(draft.customer.name.trim() !== '' && draft.lines.every((l) => l.description.trim() !== '' && l.quantity !== '' && l.unitPrice !== '') && Boolean(draft.issueDate && draft.serviceFrom && draft.serviceTo))
  /** For the live totals an empty number counts as nothing; it cannot be saved like that (`ready`). */
  const counted = $derived({ ...draft, lines: draft.lines.map((l) => ({ ...l, quantity: l.quantity || '0', unitPrice: l.unitPrice || '0' })) })
  const totals = $derived(totalsOf(counted.lines))
  const findings = $derived([...checkOut(counted, settings, today), ...differs({ treatment: draft.treatment }, suggestions)])
  const RATES = ['19.00', '7.00', '0.00']
  const rates = RATES.map((r) => ({ value: r, label: percent(r) }))
  const units = UNITS.map((u) => ({ value: u, label: UNIT[u]() }))
  const treatments = OUT_TREATMENTS.map((t) => ({ value: t, label: OUT_TREATMENT[t].label(), hint: OUT_TREATMENT[t].hint() }))

  /** The rates follow the case the person picked: none without German VAT, 19 % when it comes back. */
  function pickTreatment(t: OutTreatment) {
    draft.treatment = t
    for (const l of draft.lines) {
      if (t !== 'standard') l.vatRate = '0.00'
      else if (l.vatRate === '0.00') l.vatRate = '19.00'
    }
  }
  const addLine = () => draft.lines.push({ description: '', quantity: '1', unit: 'HUR', unitPrice: '', vatRate: draft.treatment === 'standard' ? '19.00' : '0.00' })

  const submit =
    (which: string) =>
    () => {
      busy = which
      const sent = json
      return async ({ result, update }: { result: { type: string }; update: (o?: { reset?: boolean }) => Promise<void> }) => {
        await update({ reset: false })
        busy = null
        if (result.type === 'success') savedAs = sent
        finishOpen = false
      }
    }
</script>

<div class="grid gap-6 @4xl:grid-cols-[minmax(0,1fr)_20rem]" data-testid="invoice-editor">
  <div class="flex min-w-0 flex-col gap-6">
    <section class="@container flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_section_customer()}</Heading>
      <PartyFields bind:party={draft.customer} prefix="customer" reference />
    </section>

    <section class="@container flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_section_dates()}</Heading>
      <div class="grid gap-4 @sm:grid-cols-2 @2xl:grid-cols-4">
        <Field.Field>
          <Field.Label for="issue">{m.invoices_field_issue_date()}</Field.Label>
          <Input id="issue" type="date" bind:value={draft.issueDate} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="from">{m.invoices_field_service_from()}</Field.Label>
          <Input id="from" type="date" bind:value={draft.serviceFrom} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="to">{m.invoices_field_service_to()}</Field.Label>
          <Input id="to" type="date" bind:value={draft.serviceTo} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="due">{m.invoices_field_due()}</Field.Label>
          <Input id="due" type="date" value={draft.dueDate ?? ''} oninput={(e) => (draft.dueDate = e.currentTarget.value || null)} />
        </Field.Field>
      </div>
    </section>

    <section class="@container flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_section_lines()}</Heading>
      {#each draft.lines as line, n (n)}
        <div class="flex flex-col gap-3 border-b pb-4" data-testid="invoice-line">
          <Field.Field>
            <Field.Label for="line-{n}">{m.invoices_field_description()}</Field.Label>
            <Textarea id="line-{n}" rows={2} bind:value={line.description} />
          </Field.Field>
          <div class="grid grid-cols-2 items-end gap-3 @lg:grid-cols-[1fr_1.4fr_1.2fr_0.9fr_1.2fr_auto]">
            <Field.Field>
              <Field.Label for="qty-{n}">{m.invoices_field_quantity()}</Field.Label>
              <DecimalInput id="qty-{n}" bind:value={line.quantity} decimals={4} pad={0} />
            </Field.Field>
            <Field.Field>
              <Field.Label for="unit-{n}">{m.invoices_field_unit()}</Field.Label>
              <ChoiceSelect id="unit-{n}" bind:value={line.unit} options={units} />
            </Field.Field>
            <Field.Field>
              <Field.Label for="price-{n}">{m.invoices_field_price()}</Field.Label>
              <DecimalInput id="price-{n}" bind:value={line.unitPrice} decimals={4} pad={2} />
            </Field.Field>
            <Field.Field>
              <Field.Label for="rate-{n}">{m.invoices_field_rate()}</Field.Label>
              <ChoiceSelect id="rate-{n}" bind:value={line.vatRate} options={rates} />
            </Field.Field>
            <div class="flex h-8 items-center justify-end">
              <Text class="tabular-nums">{money(fromCents(lineNet({ quantity: line.quantity || '0', unitPrice: line.unitPrice || '0' })))}</Text>
            </div>
            <div class="flex h-8 items-center justify-end">
              <Button type="button" variant="ghost" size="icon" aria-label={m.invoices_line_remove()} onclick={() => draft.lines.splice(n, 1)}><Trash2 /></Button>
            </div>
          </div>
        </div>
      {/each}
      <div class="flex items-center">
        <Button type="button" variant="outline" onclick={addLine} data-testid="invoice-add-line"><Plus />{m.invoices_line_add()}</Button>
      </div>
    </section>

    <section class="@container flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_section_text()}</Heading>
      <Field.Field>
        <Field.Label for="intro">{m.invoices_field_intro()}</Field.Label>
        <Textarea id="intro" rows={2} value={draft.intro ?? ''} oninput={(e) => (draft.intro = e.currentTarget.value || undefined)} />
      </Field.Field>
      <Field.Field>
        <Field.Label for="note">{m.invoices_field_note()}</Field.Label>
        <Textarea id="note" rows={2} value={draft.note ?? ''} oninput={(e) => (draft.note = e.currentTarget.value || undefined)} />
      </Field.Field>
      <Field.Field>
        <Field.Label for="language">{m.invoices_field_language()}</Field.Label>
        <ChoiceSelect id="language" bind:value={draft.language} options={[{ value: 'de', label: m.invoices_language_de() }, { value: 'en', label: m.invoices_language_en() }]} />
      </Field.Field>
    </section>
  </div>

  <div class="flex min-w-0 flex-col gap-6">
    <section class="flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_section_vat()}</Heading>
      <Field.Field>
        <Field.Label for="treatment">{m.invoices_field_treatment()}</Field.Label>
        <ChoiceSelect id="treatment" value={draft.treatment} options={treatments} onpick={pickTreatment} testid="invoice-treatment" />
        <Field.Description>{OUT_TREATMENT[draft.treatment].hint()}</Field.Description>
      </Field.Field>
      {#if suggestions.treatment}
        <Proposal suggestion={suggestions.treatment} word={(c) => OUT_TREATMENT[c as OutTreatment].label()} value={draft.treatment} onuse={(c) => pickTreatment(c as OutTreatment)} testid="proposal-treatment" />
      {/if}
      {#if draft.treatment === 'exempt'}
        <Field.Field>
          <Field.Label for="exemption">{m.invoices_field_exemption()}</Field.Label>
          <Textarea id="exemption" rows={2} value={draft.exemptionNote ?? ''} oninput={(e) => (draft.exemptionNote = e.currentTarget.value || undefined)} />
        </Field.Field>
      {/if}
      <dl class="grid grid-cols-[1fr_auto] gap-x-4 gap-y-2 border-t pt-4" data-testid="invoice-totals">
        <Text as="dt" tone="muted">{m.invoices_total_net()}</Text>
        <Text as="dd" class="text-right tabular-nums">{money(totals.net)}</Text>
        {#each totals.byRate.filter((r) => r.rate !== '0.00') as r (r.rate)}
          <Text as="dt" tone="muted">{m.invoices_total_vat({ rate: percent(r.rate) })}</Text>
          <Text as="dd" class="text-right tabular-nums">{money(r.tax)}</Text>
        {/each}
        <Text as="dt" class="font-medium">{m.invoices_total_gross()}</Text>
        <Text as="dd" class="text-right font-medium tabular-nums">{money(totals.gross)}</Text>
      </dl>
    </section>

    <Findings {findings} />

    <div class="flex flex-col gap-3">
      {#if outcomeText(outcome)}<Text as="p" tone="destructive" data-testid="invoice-error">{outcomeText(outcome)}</Text>{/if}
      {#if saved}
        <Button variant="accent" class="w-full" disabled={!ready || blocks(findings) || busy !== null} onclick={() => (finishOpen = true)} data-testid="invoice-finish">{m.invoices_finish()}</Button>
      {/if}
      <form method="POST" action={saved ? '?/save' : '?/create'} use:enhance={submit('save')}>
        <input type="hidden" name="invoice" value={json} />
        <Button type="submit" variant={saved ? 'outline' : 'accent'} class="w-full" disabled={!ready || !dirty || busy !== null} data-testid="invoice-save">
          {busy === 'save' ? m.invoices_saving() : saved && !dirty ? m.invoices_saved() : m.invoices_save()}
        </Button>
      </form>
      {#if previewHref}
        <Button variant="outline" class="w-full" href={dirty ? undefined : previewHref} disabled={dirty} target="_blank" rel="noopener noreferrer">{m.invoices_preview()}</Button>
      {/if}
      {@render more?.()}
    </div>
  </div>
</div>

<Dialog.Root bind:open={finishOpen}>
  <Dialog.Content>
    <Dialog.Header>
      <Dialog.Title>{m.invoices_finish_title()}</Dialog.Title>
      <Dialog.Description>{m.invoices_finish_body()}</Dialog.Description>
    </Dialog.Header>
    <dl class="grid grid-cols-[auto_1fr] gap-x-4 gap-y-2 rounded-md border p-4">
      <Text as="dt" tone="muted">{m.invoices_col_customer()}</Text>
      <Text as="dd" class="text-right">{draft.customer.name}</Text>
      <Text as="dt" tone="muted">{m.invoices_field_treatment()}</Text>
      <Text as="dd" class="text-right">{OUT_TREATMENT[draft.treatment].label()}</Text>
      <Text as="dt" tone="muted">{m.invoices_total_gross()}</Text>
      <Text as="dd" class="text-right font-medium tabular-nums">{money(totals.gross)}</Text>
    </dl>
    <Text as="p" size="small" tone="muted">{m.invoices_finish_you_decide()}</Text>
    <form method="POST" action="?/finish" use:enhance={submit('finish')}>
      <input type="hidden" name="invoice" value={json} />
      <Dialog.Footer>
        <Button type="button" variant="outline" onclick={() => (finishOpen = false)}>{m.invoices_close()}</Button>
        <Button type="submit" variant="accent" disabled={busy !== null} data-testid="invoice-finish-confirm">{busy === 'finish' ? m.invoices_saving() : m.invoices_finish()}</Button>
      </Dialog.Footer>
    </form>
  </Dialog.Content>
</Dialog.Root>
