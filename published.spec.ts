import { readFileSync } from 'node:fs'
import path from 'node:path'
import { describe, expect, it } from 'vitest'
import { ledgerManifest } from './manifest'
import { shell } from './published/shell'

describe('published/shell.ts', () => {
  const release = JSON.parse(readFileSync(path.join(import.meta.dirname, 'release.json'), 'utf8')) as { id: string; version: string; mounts: { prefix: string; kind: string }[] }

  it('names the page and the api this module mounts (release.json)', () => {
    expect(release.mounts).toEqual([{ prefix: shell.routes.page, kind: 'page' }, ...shell.routes.api.map((prefix) => ({ prefix, kind: 'api' }))])
    expect(shell.icon).toBe('book-open-text')
    expect(shell.events).toEqual({})
  })
  it('the manifest is this release', () => {
    expect([ledgerManifest.id, ledgerManifest.version]).toEqual([release.id, release.version])
    expect(ledgerManifest.description).toBe(shell.blurb)
  })
  it('owns its id and every namespace its tools use (the core refuses to load it otherwise)', () => {
    expect(ledgerManifest.toolNamespaces).toContain(ledgerManifest.id)
    expect(ledgerManifest.tools.filter((name) => !ledgerManifest.toolNamespaces?.includes(name.split('.')[0]!))).toEqual([])
  })
})
