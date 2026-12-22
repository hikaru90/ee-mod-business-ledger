<script lang="ts">
  import { Badge, Button, Dialog, docTitle, enhance, Field, Heading, Input, Item, PageFrame, type PageProps, resolve, Text, Textarea } from 'eigen-sdk/official/ui'
  import ChoiceSelect from '../../../../../components/choice-select.svelte'
  import DecimalInput from '../../../../../components/decimal-input.svelte'
  import DetailHeader from '../../../../../components/detail-header.svelte'
  import InEditor from '../../../../../components/in-editor.svelte'
  import OutEditor from '../../../../../components/out-editor.svelte'
  import { outcomeText, type Outcome } from '../../../../../components/outcome'
  import { ACCOUNT, CATEGORY, eventLabel, formatDay, IN_TREATMENT, money, OUT_TREATMENT, percent, stateOf } from '../../../../../invoices/labels'
  import { PAYMENT_ACCOUNTS, type PaymentAccount } from '../../../../../invoices/types'
  import { formatMoment } from '../../../../../archive/labels'
  import { m } from '../../../../../ui/words'
  import type { actions, load } from './+page.server'

  /**
   * One invoice. A draft is edited (sent) or checked next to its file (received); a finished or
   * recorded one is read: its file, its values, its payments, and everything that happened to it.
   */
  let { data, form }: PageProps<typeof load, typeof actions> = $props()
  const invoice = $derived(data.invoice)
  const isIn = $derived(invoice.direction === 'in')
  const draft = $derived(invoice.status === 'draft')
  const shown = $derived(stateOf(invoice))
  const fileUrl = $derived(resolve(`/api/m/business-ledger/invoice/${invoice.id}`))
  const ext = $derived(invoice.filename?.split('.').pop()?.toLowerCase() ?? '')
  const preview = $derived(ext === 'pdf' ? 'pdf' : ['png', 'jpg', 'jpeg'].includes(ext) ? 'image' : null)
  const outcome = $derived((form ?? null) as Outcome | null)
  const errorOf = (action: string) => (outcome?.action === action ? outcomeText(outcome) : null)
  const editorOutcome = $derived(outcome && ['save', 'finish', 'saveRecord', 'record', 'suggest'].includes(outcome.action ?? '') ? outcome : null)
  const title = $derived(invoice.number ?? invoice.counterparty ?? (isIn ? invoice.filename : null) ?? m.invoices_no_number())

  let dialog = $state<'pay' | 'unpay' | 'cancel' | 'discard' | null>(null)
  let busy = $state(false)
  let amount = $state('')
  let account = $state<PaymentAccount | null>('bank')
  let unpayId = $state('')
  const accounts = PAYMENT_ACCOUNTS.map((a) => ({ value: a, label: ACCOUNT[a]() }))
  function openPay() {
    amount = invoice.open
    dialog = 'pay'
  }
  const submit = () => {
    busy = true
    return async ({ result, update }: { result: { type: string }; update: (o?: { reset?: boolean }) => Promise<void> }) => {
      await update({ reset: false })
      busy = false
      if (result.type !== 'failure') dialog = null
    }
  }
</script>

<svelte:head><title>{docTitle(title, m.invoices_title())}</title></svelte:head>

{#snippet draftActions()}
  <form method="POST" action="?/suggest" use:enhance={submit}>
    <Button type="submit" variant="outline" class={isIn ? '' : 'w-full'} disabled={busy} data-testid="invoice-suggest">{busy ? m.invoices_proposal_asking() : m.invoices_proposal_ask()}</Button>
  </form>
  <Button variant="ghost" class={isIn ? '' : 'w-full'} onclick={() => (dialog = 'discard')} data-testid="invoice-discard">{m.invoices_discard()}</Button>
{/snippet}

{#snippet filePane(tall: boolean)}
  <section class="flex min-w-0 flex-col gap-3 rounded-lg border p-4">
    <div class="flex flex-wrap items-center justify-between gap-3">
      <Heading level={3}>{m.invoices_section_file()}</Heading>
      <div class="flex items-center gap-2">
        {#if invoice.archiveDocumentId}
          <Button variant="ghost" href={resolve(`/m/business-ledger/archive/${invoice.archiveDocumentId}`)}>{m.invoices_archive_open()}</Button>
        {:else if !draft}
          <Text size="small" tone="muted">{m.invoices_archive_pending()}</Text>
        {/if}
        <Button variant="outline" href={fileUrl} download={invoice.filename ?? undefined}>{m.invoices_download()}</Button>
      </div>
    </div>
    {#if preview === 'pdf'}
      <iframe title={invoice.filename ?? title} src={fileUrl} class="{tall ? 'h-[70dvh]' : 'h-[44rem]'} w-full rounded-md border"></iframe>
    {:else if preview === 'image'}
      <img src={fileUrl} alt={invoice.filename ?? title} class="max-h-[70dvh] w-full rounded-md border object-contain" />
    {:else}
      <Text as="p" tone="muted">{m.invoices_no_preview()}</Text>
    {/if}
  </section>
{/snippet}

{#snippet lead()}
  <div class="flex items-center gap-2">
    <Badge variant="outline" dot={shown.dot}>{shown.label}</Badge>
    {#if invoice.kind === 'cancellation'}<Badge variant="muted">{m.invoices_cancellation()}</Badge>{/if}
  </div>
{/snippet}
{#snippet headActions()}
  {#if !draft}
    {#if invoice.status === 'final' && invoice.kind === 'invoice'}
      <Button variant="ghost" onclick={() => (dialog = 'cancel')} data-testid="invoice-cancel">{isIn ? m.invoices_correct() : m.invoices_cancel()}</Button>
    {/if}
    <form method="POST" action="?/filed" use:enhance={submit}>
      <input type="hidden" name="filed" value={invoice.filedAt ? 'no' : 'yes'} />
      <Button type="submit" variant="outline" disabled={busy} data-testid="invoice-filed">{invoice.filedAt ? m.invoices_file_unmark() : m.invoices_file_mark()}</Button>
    </form>
    {#if invoice.status === 'final' && invoice.open !== '0.00'}
      <Button variant="accent" onclick={openPay} data-testid="invoice-pay">{m.invoices_pay()}</Button>
    {/if}
  {/if}
{/snippet}

<PageFrame testid="invoice-page">
<DetailHeader {title} description={invoice.number ? invoice.counterparty : null} back={{ href: `/m/business-ledger/invoices?tab=${invoice.direction}`, label: m.invoices_back() }} {lead} actions={headActions} />
<div class="@container mt-6 flex min-w-0 flex-col gap-6">
  {#if errorOf('filed')}<Text as="p" tone="destructive">{errorOf('filed')}</Text>{/if}

  {#if draft && invoice.out}
    <OutEditor initial={invoice.out} settings={data.settings} today={data.today} suggestions={invoice.suggestions} saved outcome={editorOutcome} previewHref={fileUrl} more={draftActions} />
  {:else if draft}
    <div class="grid items-start gap-6 @4xl:grid-cols-2">
      <div class="min-w-0 @4xl:sticky @4xl:top-4">{@render filePane(true)}</div>
      {#key invoice.readFrom}
        <InEditor detail={invoice} today={data.today} outcome={editorOutcome} more={draftActions} />
      {/key}
    </div>
  {:else}
    {#if invoice.cancelledById || invoice.cancelsId}
      <div class="flex flex-wrap items-center justify-between gap-3 rounded-lg border p-4">
        <Text>{invoice.cancelledById ? m.invoices_cancelled_by() : m.invoices_cancels()}</Text>
        <Button variant="outline" href={resolve(`/m/business-ledger/invoices/${(invoice.cancelledById ?? invoice.cancelsId)!}`)}>{m.invoices_open_it()}</Button>
      </div>
    {/if}
    <div class="grid items-start gap-6 @4xl:grid-cols-2">
      {@render filePane(false)}
      <div class="flex min-w-0 flex-col gap-6">
        <section class="flex flex-col gap-4 rounded-lg border p-4" data-testid="invoice-values">
          <Heading level={3}>{m.invoices_details()}</Heading>
          <dl class="grid grid-cols-[auto_1fr] gap-x-4 gap-y-2">
            <Text as="dt" tone="muted">{m.invoices_field_issue_date()}</Text>
            <Text as="dd" class="text-right">{formatDay(invoice.issueDate)}</Text>
            <Text as="dt" tone="muted">{m.invoices_field_due()}</Text>
            <Text as="dd" class="text-right">{formatDay(invoice.dueDate)}</Text>
            <Text as="dt" tone="muted">{m.invoices_field_treatment()}</Text>
            <Text as="dd" class="text-right">{invoice.out ? OUT_TREATMENT[invoice.out.treatment].label() : invoice.in?.treatment ? IN_TREATMENT[invoice.in.treatment].label() : '—'}</Text>
            {#if invoice.category}
              <Text as="dt" tone="muted">{m.invoices_section_category()}</Text>
              <Text as="dd" class="text-right">{CATEGORY[invoice.category]()}</Text>
            {/if}
            {#if invoice.filedAt}
              <Text as="dt" tone="muted">{m.invoices_state_filed()}</Text>
              <Text as="dd" class="text-right">{formatMoment(invoice.filedAt)}</Text>
            {/if}
          </dl>
          <dl class="grid grid-cols-[1fr_auto] gap-x-4 gap-y-2 border-t pt-4">
            <Text as="dt" tone="muted">{m.invoices_total_net()}</Text>
            <Text as="dd" class="text-right tabular-nums">{money(invoice.net, invoice.currency)}</Text>
            {#each invoice.byRate.filter((r) => r.rate !== '0.00') as r (r.rate)}
              <Text as="dt" tone="muted">{m.invoices_total_vat({ rate: percent(r.rate) })}</Text>
              <Text as="dd" class="text-right tabular-nums">{money(r.tax, invoice.currency)}</Text>
            {/each}
            <Text as="dt" class="font-medium">{m.invoices_total_gross()}</Text>
            <Text as="dd" class="text-right font-medium tabular-nums">{money(invoice.gross, invoice.currency)}</Text>
            {#if invoice.open !== '0.00'}
              <Text as="dt" tone="muted">{m.invoices_col_open()}</Text>
              <Text as="dd" class="text-right tabular-nums">{money(invoice.open, invoice.currency)}</Text>
            {/if}
          </dl>
        </section>

        <section class="flex flex-col gap-3 rounded-lg border p-4" data-testid="invoice-payments">
          <Heading level={3}>{m.invoices_payments()}</Heading>
          {#each invoice.payments as p (p.id)}
            <Item.Root variant="outline" data-testid="invoice-payment">
              <Item.Content>
                <Item.Title>{money(p.amount, invoice.currency)}</Item.Title>
                <Item.Description>{formatDay(p.paidOn)} · {ACCOUNT[p.account]()} · {p.createdBy.name}{p.note ? ` · ${p.note}` : ''}</Item.Description>
              </Item.Content>
              <Item.Actions>
                {#if p.reversesId}
                  <Badge variant="muted">{m.invoices_pay_reversal()}</Badge>
                {:else if p.reversed}
                  <Badge variant="muted" dot="off">{m.invoices_pay_undone()}</Badge>
                {:else}
                  <Button variant="outline" size="xs" onclick={() => ((unpayId = p.id), (dialog = 'unpay'))} data-testid="invoice-unpay">{m.invoices_pay_undo()}</Button>
                {/if}
              </Item.Actions>
            </Item.Root>
          {:else}
            <Text tone="muted">{m.invoices_payments_none()}</Text>
          {/each}
        </section>

        <section class="flex flex-col gap-3 rounded-lg border p-4" data-testid="invoice-history">
          <Heading level={3}>{m.invoices_history()}</Heading>
          <dl class="grid grid-cols-[1fr_auto] gap-x-4 gap-y-2">
            {#each invoice.history as h, n (n)}
              <Text as="dt">{eventLabel(h.kind, h.payload)}</Text>
              <Text as="dd" size="small" tone="muted" class="text-right">{h.actor.name} · {formatMoment(h.at)}</Text>
            {/each}
          </dl>
        </section>
      </div>
    </div>
  {/if}
</div>
</PageFrame>

<Dialog.Root bind:open={() => dialog === 'pay', (v) => (dialog = v ? 'pay' : null)}>
  <Dialog.Content>
    <Dialog.Header>
      <Dialog.Title>{m.invoices_pay_title()}</Dialog.Title>
      <Dialog.Description>{m.invoices_pay_body()}</Dialog.Description>
    </Dialog.Header>
    <form method="POST" action="?/pay" class="@container flex flex-col gap-4" use:enhance={submit}>
      <div class="grid gap-4 @sm:grid-cols-2">
        <Field.Field>
          <Field.Label for="pay-day">{m.invoices_pay_day()}</Field.Label>
          <Input id="pay-day" name="paidOn" type="date" required max={data.today} value={data.today} />
        </Field.Field>
        <Field.Field>
          <Field.Label for="pay-amount">{m.invoices_pay_amount()}</Field.Label>
          <DecimalInput id="pay-amount" bind:value={amount} />
          <input type="hidden" name="amount" value={amount} />
        </Field.Field>
      </div>
      <Field.Field>
        <Field.Label for="pay-account">{m.invoices_pay_account()}</Field.Label>
        <ChoiceSelect id="pay-account" bind:value={account} options={accounts} />
        <input type="hidden" name="account" value={account} />
      </Field.Field>
      <Field.Field>
        <Field.Label for="pay-note">{m.invoices_pay_note()}</Field.Label>
        <Input id="pay-note" name="note" autocomplete="off" />
      </Field.Field>
      {#if errorOf('pay')}<Text as="p" tone="destructive">{errorOf('pay')}</Text>{/if}
      <Dialog.Footer>
        <Button type="button" variant="outline" onclick={() => (dialog = null)}>{m.invoices_close()}</Button>
        <Button type="submit" variant="accent" disabled={busy || amount === ''} data-testid="invoice-pay-confirm">{m.invoices_pay_submit()}</Button>
      </Dialog.Footer>
    </form>
  </Dialog.Content>
</Dialog.Root>

{#snippet reasonDialog(id: 'unpay' | 'cancel' | 'discard', action: string, heading: string, body: string, confirm: string)}
  <Dialog.Root bind:open={() => dialog === id, (v) => (dialog = v ? id : null)}>
    <Dialog.Content>
      <Dialog.Header>
        <Dialog.Title>{heading}</Dialog.Title>
        <Dialog.Description>{body}</Dialog.Description>
      </Dialog.Header>
      <form method="POST" {action} class="flex flex-col gap-4" use:enhance={submit}>
        <input type="hidden" name="paymentId" value={unpayId} />
        <input type="hidden" name="tab" value={invoice.direction} />
        <Field.Field>
          <Field.Label for="{id}-reason">{m.invoices_reason()}</Field.Label>
          <Textarea id="{id}-reason" name="reason" required rows={2} />
        </Field.Field>
        {#if errorOf(id)}<Text as="p" tone="destructive">{errorOf(id)}</Text>{/if}
        <Dialog.Footer>
          <Button type="button" variant="outline" onclick={() => (dialog = null)}>{m.invoices_close()}</Button>
          <Button type="submit" variant="destructive" disabled={busy} data-testid="invoice-{id}-confirm">{confirm}</Button>
        </Dialog.Footer>
      </form>
    </Dialog.Content>
  </Dialog.Root>
{/snippet}
{@render reasonDialog('unpay', '?/unpay', m.invoices_pay_undo_title(), m.invoices_pay_undo_body(), m.invoices_pay_undo())}
{@render reasonDialog('discard', '?/discard', m.invoices_discard_title(), isIn ? m.invoices_discard_body_in() : m.invoices_discard_body_out(), m.invoices_discard())}
{@render reasonDialog('cancel', '?/cancel', isIn ? m.invoices_correct_title() : m.invoices_cancel_title(), isIn ? m.invoices_correct_body() : m.invoices_cancel_body(), isIn ? m.invoices_correct() : m.invoices_cancel())}
