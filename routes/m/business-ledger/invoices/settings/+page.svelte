<script lang="ts">
  import { Button, docTitle, enhance, Field, Heading, Input, PageFrame, type PageProps, Switch, Text, Textarea } from 'eigen-sdk/official/ui'
  import ChoiceSelect from '../../../../../components/choice-select.svelte'
  import DetailHeader from '../../../../../components/detail-header.svelte'
  import { outcomeText, type Outcome } from '../../../../../components/outcome'
  import { countries } from '../../../../../invoices/labels'
  import { m } from '../../../../../ui/words'
  import type { actions, load } from './+page.server'

  let { data, form }: PageProps<typeof load, typeof actions> = $props()
  const outcome = $derived((form ?? null) as Outcome | null)
  // the form owns what is typed until it is saved
  // svelte-ignore state_referenced_locally
  const seller = data.settings.seller
  let country = $state<string | null>(seller?.country ?? 'DE')
  // svelte-ignore state_referenced_locally
  let small = $state(data.settings.smallBusiness)
  // svelte-ignore state_referenced_locally
  let prefix = $state(data.settings.numberPrefix)
  let busy = $state(false)
  const options = countries().map((c) => ({ value: c.code, label: c.name }))
  const year = new Date().getFullYear()
</script>

<svelte:head><title>{docTitle(m.invoices_settings_title(), m.invoices_title())}</title></svelte:head>

{#snippet text(name: string, label: string, value: string | undefined, span = '', required = false)}
  <Field.Field class={span}>
    <Field.Label for={name}>{label}</Field.Label>
    <Input id={name} {name} value={value ?? ''} {required} autocomplete="off" />
  </Field.Field>
{/snippet}

<PageFrame testid="invoice-settings">
<DetailHeader title={m.invoices_settings_title()} description={m.invoices_settings_intro()} back={{ href: '/m/business-ledger/invoices', label: m.invoices_back() }} />
<div class="mt-6 flex min-w-0 flex-col gap-6">
  <form
    method="POST"
    action="?/save"
    class="@container flex max-w-3xl flex-col gap-6"
    use:enhance={() => {
      busy = true
      return async ({ update }) => {
        await update({ reset: false })
        busy = false
      }
    }}
  >
    <section class="flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_settings_company()}</Heading>
      <div class="grid gap-4 @md:grid-cols-6">
        {@render text('name', m.invoices_field_name(), seller?.name, '@md:col-span-6', true)}
        {@render text('street', m.invoices_field_street(), seller?.street, '@md:col-span-6', true)}
        {@render text('postcode', m.invoices_field_postcode(), seller?.postcode, '@md:col-span-2', true)}
        {@render text('city', m.invoices_field_city(), seller?.city, '@md:col-span-4', true)}
        <Field.Field class="@md:col-span-2">
          <Field.Label for="country">{m.invoices_field_country()}</Field.Label>
          <ChoiceSelect id="country" bind:value={country} {options} />
          <input type="hidden" name="country" value={country} />
        </Field.Field>
        {@render text('contactName', m.invoices_settings_contact(), seller?.contactName, '@md:col-span-4')}
        {@render text('email', m.invoices_field_email(), seller?.email, '@md:col-span-3')}
        {@render text('phone', m.invoices_settings_phone(), seller?.phone, '@md:col-span-3')}
        <Field.Field class="@md:col-span-6">
          <Field.Label for="registerInfo">{m.invoices_settings_register()}</Field.Label>
          <Textarea id="registerInfo" name="registerInfo" rows={2} value={seller?.registerInfo ?? ''} />
          <Field.Description>{m.invoices_settings_register_hint()}</Field.Description>
        </Field.Field>
      </div>
    </section>
    <section class="flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_settings_tax()}</Heading>
      <div class="grid gap-4 @md:grid-cols-2">
        {@render text('taxNumber', m.invoices_field_tax_number(), seller?.taxNumber)}
        {@render text('vatId', m.invoices_field_vat_id(), seller?.vatId)}
      </div>
      <Field.Field orientation="horizontal">
        <Switch id="smallBusiness" name="smallBusiness" bind:checked={small} />
        <Field.Content>
          <Field.Label for="smallBusiness">{m.invoices_settings_small()}</Field.Label>
          <Field.Description>{m.invoices_settings_small_hint()}</Field.Description>
        </Field.Content>
      </Field.Field>
    </section>
    <section class="flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_settings_bank()}</Heading>
      <div class="grid gap-4 @md:grid-cols-4">
        {@render text('iban', m.invoices_settings_iban(), seller?.iban, '@md:col-span-4')}
        {@render text('bic', m.invoices_settings_bic(), seller?.bic, '@md:col-span-2')}
        {@render text('bankName', m.invoices_settings_bank_name(), seller?.bankName, '@md:col-span-2')}
      </div>
    </section>
    <section class="flex flex-col gap-4 rounded-lg border p-4">
      <Heading level={3}>{m.invoices_settings_numbers()}</Heading>
      <div class="grid gap-4 @md:grid-cols-2">
        <Field.Field>
          <Field.Label for="numberPrefix">{m.invoices_settings_prefix()}</Field.Label>
          <Input id="numberPrefix" name="numberPrefix" bind:value={prefix} maxlength={10} pattern="[A-Z0-9\-]*" autocomplete="off" />
          <Field.Description>{m.invoices_settings_prefix_hint({ example: `${prefix}${year}-0001` })}</Field.Description>
        </Field.Field>
        <Field.Field>
          <Field.Label for="paymentDays">{m.invoices_settings_days()}</Field.Label>
          <Input id="paymentDays" name="paymentDays" type="number" min="0" max="365" required value={String(data.settings.paymentDays)} />
        </Field.Field>
      </div>
    </section>
    <div class="flex flex-wrap items-center gap-3">
      <Button type="submit" variant="accent" disabled={busy} data-testid="invoice-settings-save">{busy ? m.invoices_saving() : m.invoices_settings_save()}</Button>
      {#if outcomeText(outcome)}<Text tone="destructive">{outcomeText(outcome)}</Text>{:else if outcome?.action === 'save'}<Text tone="success">{m.invoices_saved()}</Text>{/if}
    </div>
  </form>
</div>
</PageFrame>
