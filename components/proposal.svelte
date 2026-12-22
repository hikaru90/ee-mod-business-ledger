<script lang="ts">
  import { Button, Text } from 'eigen-sdk/official/ui'
  import type { Suggestion } from '../invoices/types'
  import { m } from '../ui/words'

  /** What Clef proposes for a field, how sure it is and what else was close. Using it is the person's click. */
  let { suggestion, word, value, onuse, testid }: { suggestion: Suggestion; word: (choice: string) => string; value: string | null; onuse: (choice: string) => void; testid?: string } = $props()
  const pct = (p: number) => String(Math.round(p * 100))
  const others = $derived(suggestion.alternatives.map((a) => `${word(a.choice)} (${pct(a.probability)} %)`).join(', '))
</script>

<div class="flex items-center justify-between gap-3" data-testid={testid}>
  <div class="flex min-w-0 flex-col gap-0.5">
    <Text as="p" size="small" tone="muted">{m.invoices_proposal({ choice: word(suggestion.choice), sure: pct(suggestion.confidence ?? 0) })}</Text>
    {#if others}<Text as="p" size="small" tone="muted">{m.invoices_proposal_also({ others })}</Text>{/if}
  </div>
  {#if value !== suggestion.choice}
    <Button type="button" variant="outline" size="xs" onclick={() => onuse(suggestion.choice)}>{m.invoices_proposal_use()}</Button>
  {/if}
</div>
