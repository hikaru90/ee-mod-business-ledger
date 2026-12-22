<script lang="ts">
  import { Field, Input } from 'eigen-sdk/official/ui'
  import { countries } from '../invoices/labels'
  import type { Party } from '../invoices/types'
  import { m } from '../ui/words'
  import ChoiceSelect from './choice-select.svelte'

  /** Name, address and tax ids of the other side of an invoice. */
  let { party = $bindable(), prefix, reference = false }: { party: Party; prefix: string; reference?: boolean } = $props()
  const options = countries().map((c) => ({ value: c.code, label: c.name }))
  /** An optional field that is emptied goes, so "" is never stored as a tax id. */
  const optional = (key: 'vatId' | 'taxNumber' | 'email' | 'reference', v: string) => {
    party[key] = v.trim() === '' ? undefined : v
  }
</script>

<div class="grid gap-4 @md:grid-cols-6">
  <Field.Field class="@md:col-span-6">
    <Field.Label for="{prefix}-name">{m.invoices_field_name()}</Field.Label>
    <Input id="{prefix}-name" bind:value={party.name} autocomplete="off" />
  </Field.Field>
  <Field.Field class="@md:col-span-6">
    <Field.Label for="{prefix}-street">{m.invoices_field_street()}</Field.Label>
    <Input id="{prefix}-street" bind:value={party.street} autocomplete="off" />
  </Field.Field>
  <Field.Field class="@md:col-span-2">
    <Field.Label for="{prefix}-postcode">{m.invoices_field_postcode()}</Field.Label>
    <Input id="{prefix}-postcode" bind:value={party.postcode} autocomplete="off" />
  </Field.Field>
  <Field.Field class="@md:col-span-4">
    <Field.Label for="{prefix}-city">{m.invoices_field_city()}</Field.Label>
    <Input id="{prefix}-city" bind:value={party.city} autocomplete="off" />
  </Field.Field>
  <Field.Field class="@md:col-span-2">
    <Field.Label for="{prefix}-country">{m.invoices_field_country()}</Field.Label>
    <ChoiceSelect id="{prefix}-country" bind:value={party.country} {options} />
  </Field.Field>
  <Field.Field class="@md:col-span-2">
    <Field.Label for="{prefix}-vat">{m.invoices_field_vat_id()}</Field.Label>
    <Input id="{prefix}-vat" value={party.vatId ?? ''} oninput={(e) => optional('vatId', e.currentTarget.value)} autocomplete="off" />
  </Field.Field>
  <Field.Field class="@md:col-span-2">
    <Field.Label for="{prefix}-tax">{m.invoices_field_tax_number()}</Field.Label>
    <Input id="{prefix}-tax" value={party.taxNumber ?? ''} oninput={(e) => optional('taxNumber', e.currentTarget.value)} autocomplete="off" />
  </Field.Field>
  {#if reference}
    <Field.Field class="@md:col-span-3">
      <Field.Label for="{prefix}-email">{m.invoices_field_email()}</Field.Label>
      <Input id="{prefix}-email" type="email" value={party.email ?? ''} oninput={(e) => optional('email', e.currentTarget.value)} autocomplete="off" />
    </Field.Field>
    <Field.Field class="@md:col-span-3">
      <Field.Label for="{prefix}-reference">{m.invoices_field_reference()}</Field.Label>
      <Input id="{prefix}-reference" value={party.reference ?? ''} oninput={(e) => optional('reference', e.currentTarget.value)} autocomplete="off" />
    </Field.Field>
  {/if}
</div>
