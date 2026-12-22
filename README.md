# ee-mod-business-ledger

The Business ledger of [eigenEnterprise](https://github.com/hikaru90/eigen-enterprise), in its own repo:
write invoices, take in the ones you get, track what is paid and what the tax office already has, export
a year. It reaches the core only through the vendored SDK (`vendor/eigen-sdk/`, coreApi 1.21) and ships
as a signed bundle. Apache-2.0.

## Who keeps what

| Kept by | What |
|---|---|
| this module (`mod_business_ledger`) | invoices, payments, the numbering, settings, Clef's proposals |
| the core | the sealed archive (every finished or received file) and the tamper-proof ledger (every change) |

So changing or removing the module can never erase a finished invoice. Both live in the company's one
Postgres database, but a module only reaches its own tables; the archive and the ledger are the core's to
write, so the two cannot change in one transaction. A change therefore writes what the core must keep into the module's outbox together with itself
(`server/outbox.ts`), hands it over right after, and the module's tick tries again whatever is left.
Handing over twice is harmless: the core knows an entry by its id and a file by its bytes.

## Who decides

Code reads and calculates, Clef (the decision model) picks from closed sets, a person approves. No
proposal is ever written into an invoice as its value: how VAT applies and what it was for are chosen by a
person, and finishing, recording, cancelling and payments always wait for one. The law behind every check
is in `invoices/law.ts`, quoted with its source; `npm run law-check` compares each quote with the source.

## Layout

| Path | What |
|---|---|
| `invoices/` | the pure part: types, money, checks, law sheets, labels |
| `server/` | the service, the outbox, reading PDFs and e-invoices, the export; `server/einvoice/` writes and reads EN 16931 (CII) inside PDF/A-3 |
| `tools.ts` | the `invoices.*` registry tools; the pages, the CLI and the agent all go through them |
| `routes/`, `components/`, `ui/` | the pages (`/m/business-ledger`) and downloads (`/api/m/business-ledger`) |
| `archive/` | the shapes and words of the core's archive, as the Archive tab shows it |
| `migrations/` | the module's tables, add-only |

## Commands

`npm ci`, then `npm run gate` (imports, i18n, kit, types, tests). The Postgres specs need `DATABASE_URL`
(a role that may create roles and schemas) and are skipped without it. Re-vendor the SDK from a core
checkout: `node scripts/sdk-vendor.mjs <this repo>`.
