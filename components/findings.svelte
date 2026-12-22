<script lang="ts">
  import { Badge, Button, Heading, Popover, Text } from 'eigen-sdk/official/ui'
  import { findingText, formatDay } from '../invoices/labels'
  import { LAW, type LawId } from '../invoices/law'
  import type { Finding } from '../invoices/types'
  import { m } from '../ui/words'

  /** What the checks found, what must be fixed first, each with the rule it comes from in its own words. */
  let { findings }: { findings: readonly Finding[] } = $props()
  const GROUPS = [
    { level: 'block', label: m.invoices_must_fix, dot: 'bad' },
    { level: 'warn', label: m.invoices_worth_a_look, dot: 'wait' },
    { level: 'info', label: m.invoices_good_to_know, dot: 'off' },
  ] as const
  const shown = $derived(GROUPS.map((g) => ({ ...g, items: findings.filter((f) => f.level === g.level) })).filter((g) => g.items.length > 0))
</script>

<section class="flex flex-col gap-4 rounded-lg border p-4" data-testid="invoice-findings">
  <Heading level={3}>{m.invoices_section_notes()}</Heading>
  {#each shown as g (g.level)}
    <div class="flex flex-col gap-2">
      <div class="flex items-center"><Badge variant="outline" dot={g.dot}>{g.label()}</Badge></div>
      {#each g.items as f (f.code + JSON.stringify(f.params ?? {}))}
        <div class="flex items-center justify-between gap-3" data-testid="finding-{f.code}">
          <Text as="p" class="min-w-0">{findingText(f)}</Text>
          {#if f.law.length > 0}
            <div class="flex shrink-0 flex-col items-stretch gap-1">
              {#each f.law as id (id)}
                {@const sheet = LAW[id as LawId]}
                <Popover.Root>
                  <Popover.Trigger>
                    {#snippet child({ props })}<Button {...props} type="button" variant="outline" size="xs">{sheet.ref}</Button>{/snippet}
                  </Popover.Trigger>
                  <Popover.Content class="flex w-80 flex-col gap-3">
                    <Heading level={3}>{sheet.ref}</Heading>
                    <Text as="p" lang="de">„{sheet.quote}“</Text>
                    <div class="flex items-center justify-between gap-3">
                      <Text size="small" tone="muted">{m.invoices_law_read_on({ when: formatDay(sheet.readOn) })}</Text>
                      <Button variant="outline" size="xs" href={sheet.url} target="_blank" rel="noopener noreferrer">{m.invoices_law_open()}</Button>
                    </div>
                  </Popover.Content>
                </Popover.Root>
              {/each}
            </div>
          {/if}
        </div>
      {/each}
    </div>
  {:else}
    <div class="flex items-center"><Badge variant="outline" dot="on">{m.invoices_nothing_to_fix()}</Badge></div>
  {/each}
</section>
