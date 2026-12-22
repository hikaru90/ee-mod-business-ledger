// Is the law still what the app says? Fetches every source of invoices/law.ts and fails when
// a quoted sentence is no longer in it: then read the new text, change the sheet and the checks that
// rely on it. Run by us (yearly law check and before a release), never on a company's box.
const { LAW } = await import('../invoices/law.ts')

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', nbsp: ' ', sect: '§', auml: 'ä', ouml: 'ö', uuml: 'ü', Auml: 'Ä', Ouml: 'Ö', Uuml: 'Ü', szlig: 'ß', bdquo: '„', ldquo: '“', rdquo: '”' }
const plain = (html) =>
  html
    .replace(/<[^>]+>/g, ' ')
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&(\w+);/g, (all, n) => ENTITIES[n] ?? all)
const squash = (s) => s.replace(/\s+/g, '')

const pages = new Map()
let changed = 0
for (const [id, sheet] of Object.entries(LAW)) {
  if (!pages.has(sheet.url)) {
    const res = await fetch(sheet.url, { signal: AbortSignal.timeout(20_000) })
    if (!res.ok) throw new Error(`${sheet.url}: HTTP ${res.status}`)
    pages.set(sheet.url, squash(plain(new TextDecoder('windows-1252').decode(await res.arrayBuffer()))))
  }
  const ok = pages.get(sheet.url).includes(squash(sheet.quote))
  if (!ok) changed++
  console.log(`${ok ? 'ok     ' : 'CHANGED'} ${id} (${sheet.ref}, read ${sheet.readOn})`)
}
if (changed > 0) {
  console.error(`${changed} law sheet(s) no longer match their source.`)
  process.exit(1)
}
