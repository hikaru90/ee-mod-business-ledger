/**
 * The sRGB colour profile PDF/A wants as output intent, computed from the published sRGB numbers
 * (IEC 61966-2-1; primaries adapted to D50) as an ICC v2 matrix/curve profile. Computed, not
 * vendored: no third-party profile and no licence to carry.
 */
export function srgbIcc(): Uint8Array {
  const ascii = (s: string) => Buffer.from(s, 'latin1')
  const u32 = (n: number) => { const b = Buffer.alloc(4); b.writeUInt32BE(n); return b }
  const s15 = (n: number) => { const b = Buffer.alloc(4); b.writeInt32BE(Math.round(n * 65536)); return b }
  const xyz = (...v: [number, number, number]) => Buffer.concat([ascii('XYZ '), u32(0), ...v.map(s15)])

  const name = 'sRGB IEC61966-2.1'
  const desc = Buffer.concat([ascii('desc'), u32(0), u32(name.length + 1), ascii(`${name}\0`), Buffer.alloc(4 + 4 + 2 + 1 + 67)])
  const text = Buffer.concat([ascii('text'), u32(0), ascii('No copyright, use freely\0')])
  const POINTS = 1024
  const curve = Buffer.alloc(12 + POINTS * 2)
  curve.write('curv', 0, 'latin1')
  curve.writeUInt32BE(POINTS, 8)
  for (let i = 0; i < POINTS; i++) {
    const v = i / (POINTS - 1)
    curve.writeUInt16BE(Math.round((v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4) * 65535), 12 + i * 2)
  }
  const tags: [string, Buffer][] = [
    ['desc', desc], ['cprt', text], ['wtpt', xyz(0.9642, 1, 0.8249)],
    ['rXYZ', xyz(0.43607, 0.22249, 0.01392)], ['gXYZ', xyz(0.38515, 0.71687, 0.09708)], ['bXYZ', xyz(0.14307, 0.06061, 0.7141)],
    ['rTRC', curve], ['gTRC', curve], ['bTRC', curve],
  ]

  let at = 128 + 4 + tags.length * 12
  const placed = new Map<Buffer, number>()
  const body: Buffer[] = []
  for (const [, data] of tags) {
    if (placed.has(data)) continue
    placed.set(data, at)
    const padded = Buffer.concat([data, Buffer.alloc((4 - (data.length % 4)) % 4)])
    body.push(padded)
    at += padded.length
  }
  const header = Buffer.alloc(128)
  header.writeUInt32BE(at, 0)
  header.writeUInt32BE(0x02100000, 8)
  header.write('mntrRGB XYZ ', 12, 'latin1')
  ;[2026, 1, 1, 0, 0, 0].forEach((n, i) => header.writeUInt16BE(n, 24 + i * 2))
  header.write('acsp', 36, 'latin1')
  s15(0.9642).copy(header, 68)
  s15(1).copy(header, 72)
  s15(0.8249).copy(header, 76)
  return new Uint8Array(Buffer.concat([header, u32(tags.length), ...tags.map(([sig, data]) => Buffer.concat([ascii(sig), u32(placed.get(data)!), u32(data.length)])), ...body]))
}
