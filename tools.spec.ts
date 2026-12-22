import type { ToolContext } from 'eigen-sdk/official'
import { bindTestHost } from 'eigen-sdk/official/test-kernel'
import { describe, expect, it, vi } from 'vitest'
import { InvoiceError } from './server/types'
import { createInvoiceTools, INVOICE_FILE_INLINE_MAX, INVOICE_TOOL_NAMES, type InvoicesPort } from './tools'

const owner: ToolContext = { principal: { id: 'ana', kind: 'human', roles: ['admin', 'member'] }, requestId: 'r' }
const member: ToolContext = { principal: { id: 'max', kind: 'human', roles: ['member'] }, requestId: 'r' }
const bot: ToolContext = { principal: { id: 'bot', kind: 'agent', roles: ['admin'] }, requestId: 'r' }
const ID = '00000000-0000-4000-8000-000000000001'

function setup(over: Partial<InvoicesPort> = {}) {
  const port = {
    member: vi.fn(async (id: string) => (id === 'ana' ? { name: 'Ana', admin: true } : id === 'max' ? { name: 'Max', admin: false } : null)),
    assertLedger: vi.fn(async () => {}),
    finalize: vi.fn(async () => ({ number: 'RE-2026-0001', archiveDocumentId: ID })),
    record: vi.fn(async () => ({ number: 'H-1' })),
    file: vi.fn(async () => ({ bytes: new Uint8Array([1, 2, 3]), mime: 'application/pdf', filename: 'r.pdf' })),
    ...over,
  } as unknown as InvoicesPort
  const tools = createInvoiceTools({ port })
  return { port, tools, tool: (n: string) => tools.find((t) => t.name === n)! }
}

bindTestHost()

describe('invoice tools', () => {
  it('are the declared ones; every change has its activity line', () => {
    const { tools } = setup()
    expect(tools.map((t) => t.name)).toEqual([...INVOICE_TOOL_NAMES])
    for (const t of tools) if (t.auditClass !== 'read') expect(t.activity, t.name).toBeTypeOf('function')
  })

  it('never let an agent decide a booking, a tax case or a payment: those wait for a person every time', () => {
    const { tools } = setup()
    expect(tools.filter((t) => t.approvalAlways).map((t) => t.name).sort()).toEqual(
      ['invoices.cancel', 'invoices.finalize', 'invoices.payment_add', 'invoices.payment_reverse', 'invoices.record', 'invoices.set_filed'].sort(),
    )
  })

  it('are for the owner and admins, as a person', async () => {
    const { tool } = setup()
    await expect(tool('invoices.file').handler(member, { id: ID })).rejects.toMatchObject({ code: 'permission_denied' })
    await expect(tool('invoices.file').handler(bot, { id: ID })).rejects.toMatchObject({ code: 'no_person' })
    await expect(tool('invoices.file').handler(owner, { id: ID })).resolves.toMatchObject({ filename: 'r.pdf', base64: 'AQID' })
  })

  it('finish with exactly the values the person approved, and refuse without them', async () => {
    const { port, tool } = setup()
    const approved = { customer: 'Kunde AG', gross: '1190.00', treatment: 'standard' }
    await tool('invoices.finalize').handler(owner, { id: ID, ...approved })
    expect(port.finalize).toHaveBeenCalledWith({ id: 'ana', name: 'Ana' }, ID, approved)
    await expect(tool('invoices.finalize').handler(owner, { id: ID })).rejects.toThrow()
    await expect(tool('invoices.record').handler(owner, { id: ID, supplier: 'Host', gross: '1.00', treatment: 'domestic_vat' })).rejects.toThrow()
  })

  it('say why something is refused', async () => {
    const { tool } = setup({ finalize: async () => Promise.reject(new InvoiceError('changed', 'not what was approved', { changed: ['gross'] })) })
    await expect(tool('invoices.finalize').handler(owner, { id: ID, customer: 'K', gross: '1.00', treatment: 'standard' })).rejects.toMatchObject({
      code: 'data_conflict',
      details: { invoice: 'changed', changed: ['gross'] },
    })
    const big = setup({ file: async () => ({ bytes: { byteLength: INVOICE_FILE_INLINE_MAX + 1 } as Uint8Array, mime: 'application/pdf', filename: 'r.pdf' }) })
    await expect(big.tool('invoices.file').handler(owner, { id: ID })).rejects.toMatchObject({ code: 'invalid_input', details: { invoice: 'too_large' } })
  })
})
