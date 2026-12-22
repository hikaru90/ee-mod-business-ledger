<script lang="ts">
  import { Input, uiLocale } from 'eigen-sdk/official/ui'
  import { shownDecimal, typedDecimal } from '../invoices/input'

  /**
   * A number as people write it ("1.234,50"), kept as the invoices' decimal string. While what stands
   * there is no number, `value` is '' and the field says so.
   */
  let {
    value = $bindable(''),
    decimals = 2,
    pad = decimals,
    onchange,
    ...rest
  }: {
    value?: string
    decimals?: number
    /** Decimals always shown (a price 100,00; a quantity just 10). */
    pad?: number
    onchange?: () => void
    id?: string
    'aria-label'?: string
    'data-testid'?: string
  } = $props()

  /** What is being typed; null while the field shows the stored value. */
  let typing = $state<string | null>(null)
  const text = $derived(typing ?? shownDecimal(value, uiLocale()))
  const bad = $derived(typing !== null && typing.trim() !== '' && value === '')

  function type(raw: string) {
    typing = raw
    value = typedDecimal(raw, uiLocale(), decimals, pad) ?? ''
  }
  function done() {
    if (typing === null) return
    if (value !== '') typing = null
    onchange?.()
  }
</script>

<Input
  {...rest}
  inputmode="decimal"
  autocomplete="off"
  class="text-right tabular-nums"
  value={text}
  aria-invalid={bad || undefined}
  oninput={(e) => type(e.currentTarget.value)}
  onblur={done}
/>
