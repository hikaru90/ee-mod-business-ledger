<script lang="ts" generics="T extends string">
  import { Select, Text } from 'eigen-sdk/official/ui'
  import { m } from '../ui/words'

  /** One of a closed set, each with its name and, where it needs one, a line saying when it applies. */
  let {
    id,
    value = $bindable(null),
    options,
    onpick,
    testid,
    label,
  }: {
    id?: string
    value?: T | null
    options: readonly { value: T; label: string; hint?: string }[]
    onpick?: (v: T) => void
    testid?: string
    label?: string
  } = $props()
  const current = $derived(options.find((o) => o.value === value) ?? null)
</script>

<Select.Root
  type="single"
  value={value ?? ''}
  onValueChange={(v) => {
    value = v as T
    onpick?.(v as T)
  }}
>
  <Select.Trigger {id} class="w-full" aria-label={label} data-testid={testid} data-placeholder={current ? undefined : ''}>
    <Text truncate>{current?.label ?? m.invoices_choose()}</Text>
  </Select.Trigger>
  <Select.Content class="max-h-80">
    {#each options as o (o.value)}
      <Select.Item value={o.value} label={o.label}>
        {#if o.hint}
          <div class="flex max-w-80 min-w-0 flex-col gap-0.5">
            <Text>{o.label}</Text>
            <Text as="p" size="small" tone="muted" class="whitespace-normal">{o.hint}</Text>
          </div>
        {:else}
          {o.label}
        {/if}
      </Select.Item>
    {/each}
  </Select.Content>
</Select.Root>
