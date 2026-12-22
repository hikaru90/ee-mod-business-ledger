import { DOMParser, type Element } from '@xmldom/xmldom'
import { EInvoiceError } from './errors'

// ── writing ────────────────────────────────────────────────────────────────

/** An element: name, attributes, text or children. Falsy children are left out. */
export type XmlNode = { name: string; attrs: Record<string, string>; content: string | XmlNode[] }
type Child = XmlNode | null | undefined | false | ''

export function el(name: string, content: string | (Child | Child[])[], attrs: Record<string, string> = {}): XmlNode {
  return { name, attrs, content: typeof content === 'string' ? content : content.flat().filter((c): c is XmlNode => Boolean(c)) }
}

const ESC: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }

/** Escapes text; a character XML 1.0 cannot carry is refused, not dropped. */
export function escapeXml(text: string): string {
  const s = text.replace(/\r\n?/g, '\n')
  // eslint-disable-next-line no-control-regex
  const bad = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/.exec(s)
  if (bad || !s.isWellFormed()) throw new EInvoiceError('illegal_character', `"${s.slice(0, 60)}" contains a control character`)
  return s.replace(/[&<>"]/g, (c) => ESC[c]!)
}

export function serialize(node: XmlNode): string {
  const write = (n: XmlNode, pad: string): string => {
    const attrs = Object.entries(n.attrs).map(([k, v]) => ` ${k}="${escapeXml(v)}"`).join('')
    if (typeof n.content === 'string') return `${pad}<${n.name}${attrs}>${escapeXml(n.content)}</${n.name}>\n`
    return `${pad}<${n.name}${attrs}>\n${n.content.map((c) => write(c, `${pad}  `)).join('')}${pad}</${n.name}>\n`
  }
  return `<?xml version="1.0" encoding="UTF-8"?>\n${write(node, '')}`
}

// ── reading ────────────────────────────────────────────────────────────────

/** Attachments inside an XRechnung make it large; beyond this it is no invoice. */
export const MAX_XML_BYTES = 20 * 1024 * 1024

/** The document's text by BOM or declared encoding. */
export function decodeXml(bytes: Uint8Array): string {
  if (bytes.length > MAX_XML_BYTES) throw new EInvoiceError('too_large', `XML of ${bytes.length} bytes`)
  const head = new TextDecoder('latin1').decode(bytes.subarray(0, 200))
  const bom = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : null
  const encoding = bom ?? /^(?:\xEF\xBB\xBF)?<\?xml[^>]*?\sencoding\s*=\s*["']([\w.:-]+)["']/.exec(head)?.[1] ?? 'utf-8'
  try {
    return new TextDecoder(encoding, { fatal: true }).decode(bytes)
  } catch (cause) {
    throw new EInvoiceError('malformed_xml', `not readable as ${encoding}`, { cause })
  }
}

/** Refuses a DOCTYPE anywhere outside comments and CDATA, before a parser sees it: no DTD, no entities. */
function refuseDoctype(xml: string): void {
  let at = 0
  while ((at = xml.indexOf('<!', at)) !== -1) {
    const close = xml.startsWith('<!--', at) ? '-->' : xml.startsWith('<![CDATA[', at) ? ']]>' : null
    if (!close) throw new EInvoiceError('doctype_refused', 'an e-invoice carries no document type or entities')
    const end = xml.indexOf(close, at + 4)
    if (end === -1) throw new EInvoiceError('malformed_xml', `"${xml.slice(at, at + 9)}" is never closed`)
    at = end + close.length
  }
}

/** The root element of well-formed XML; anything else throws. */
export function parseXml(xml: string): Element {
  refuseDoctype(xml)
  const errors: string[] = []
  let root: Element | null
  try {
    root = new DOMParser({
      onError: (level, message) => {
        if (level !== 'warning') errors.push(message)
      },
    }).parseFromString(xml, 'application/xml').documentElement
  } catch (cause) {
    throw new EInvoiceError('malformed_xml', cause instanceof Error ? cause.message : String(cause), { cause })
  }
  if (errors.length > 0 || !root) throw new EInvoiceError('malformed_xml', errors[0] ?? 'empty document')
  return root
}

/** Direct children by namespace and local name. */
export function children(parent: Element | null, ns: string, name: string): Element[] {
  const out: Element[] = []
  for (let n = parent?.firstChild ?? null; n; n = n.nextSibling)
    if (n.nodeType === 1 && (n as Element).namespaceURI === ns && (n as Element).localName === name) out.push(n as Element)
  return out
}

/** Follows first children along a path of [namespace, name] steps. */
export function descend(from: Element | null, ...path: [ns: string, name: string][]): Element | null {
  let at = from
  for (const [ns, name] of path) at = children(at, ns, name)[0] ?? null
  return at
}

export const textOf = (e: Element | null): string => (e?.textContent ?? '').trim()
