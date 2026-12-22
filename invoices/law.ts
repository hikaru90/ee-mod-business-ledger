/**
 * The law sheets: every rule the invoice checks and proposals rely on, with its source and the day
 * we last read it there. Pages show the sheet next to the decision it bears on, so the person who
 * decides has the rule itself in front of them. We inform; the company decides (§ 2 StBerG).
 *
 * `quote` is the statute's own wording (gesetze-im-internet.de), never a paraphrase;
 * scripts/law-check.mjs fetches each source and fails when a quote is no longer in it.
 * A rate or limit used in code comes from LAW_VALUES, which names its sheet.
 */
export type LawSheet = { ref: string; url: string; readOn: string; quote: string }

const g = (path: string) => `https://www.gesetze-im-internet.de/${path}`
const READ = '2026-12-22'

export const LAW = {
  invoice_contents: {
    ref: '§ 14 Abs. 4 UStG',
    url: g('ustg_1980/__14.html'),
    readOn: READ,
    quote: 'eine fortlaufende Nummer mit einer oder mehreren Zahlenreihen, die zur Identifizierung der Rechnung vom Rechnungsaussteller einmalig vergeben wird (Rechnungsnummer)',
  },
  e_invoice: {
    ref: '§ 14 Abs. 1 UStG',
    url: g('ustg_1980/__14.html'),
    readOn: READ,
    quote: 'Eine elektronische Rechnung ist eine Rechnung, die in einem strukturierten elektronischen Format ausgestellt, übermittelt und empfangen wird und eine elektronische Verarbeitung ermöglicht.',
  },
  e_invoice_transition: {
    ref: '§ 27 Abs. 38 UStG',
    url: g('ustg_1980/__27.html'),
    readOn: READ,
    quote: 'wenn der Gesamtumsatz (§ 19 Absatz 2) des die Rechnung ausstellenden Unternehmers im vorangegangenen Kalenderjahr nicht mehr als 800 000 Euro betragen hat',
  },
  wrong_vat: {
    ref: '§ 14c Abs. 1 UStG',
    url: g('ustg_1980/__14c.html'),
    readOn: READ,
    quote: 'einen höheren Steuerbetrag, als er nach diesem Gesetz für den Umsatz schuldet, gesondert ausgewiesen (unrichtiger Steuerausweis), schuldet er auch den Mehrbetrag',
  },
  unauthorised_vat: {
    ref: '§ 14c Abs. 2 UStG',
    url: g('ustg_1980/__14c.html'),
    readOn: READ,
    quote: 'Wer in einer Rechnung einen Steuerbetrag gesondert ausweist, obwohl er zum gesonderten Ausweis der Steuer nicht berechtigt ist (unberechtigter Steuerausweis), schuldet den ausgewiesenen Betrag.',
  },
  vat_rate: {
    ref: '§ 12 Abs. 1 UStG',
    url: g('ustg_1980/__12.html'),
    readOn: READ,
    quote: 'Die Steuer beträgt für jeden steuerpflichtigen Umsatz 19 Prozent der Bemessungsgrundlage',
  },
  vat_rate_reduced: {
    ref: '§ 12 Abs. 2 UStG',
    url: g('ustg_1980/__12.html'),
    readOn: READ,
    quote: 'Die Steuer ermäßigt sich auf sieben Prozent für die folgenden Umsätze',
  },
  small_business: {
    ref: '§ 19 Abs. 1 UStG',
    url: g('ustg_1980/__19.html'),
    readOn: READ,
    quote: 'im vorangegangenen Kalenderjahr 25 000 Euro nicht überschritten hat und im laufenden Kalenderjahr 100 000 Euro nicht überschreitet',
  },
  small_business_invoice: {
    ref: '§ 34a UStDV',
    url: g('ustdv_1980/__34a.html'),
    readOn: READ,
    quote: 'mit einem Hinweis darauf, dass für die Lieferung oder sonstige Leistung die Steuerbefreiung für Kleinunternehmer gilt (§ 19 des Gesetzes)',
  },
  small_amount: {
    ref: '§ 33 UStDV',
    url: g('ustdv_1980/__33.html'),
    readOn: READ,
    quote: 'Eine Rechnung, deren Gesamtbetrag 250 Euro nicht übersteigt, muss mindestens folgende Angaben enthalten',
  },
  reverse_charge: {
    ref: '§ 13b UStG',
    url: g('ustg_1980/__13b.html'),
    readOn: READ,
    quote: 'schuldet der Leistungsempfänger die Steuer, wenn er ein Unternehmer oder eine juristische Person ist',
  },
  reverse_charge_invoice: {
    ref: '§ 14a Abs. 5 UStG',
    url: g('ustg_1980/__14a.html'),
    readOn: READ,
    quote: 'ist er zur Ausstellung einer Rechnung mit der Angabe „Steuerschuldnerschaft des Leistungsempfängers“ verpflichtet',
  },
  intra_eu_supply: {
    ref: '§ 14a Abs. 3 UStG',
    url: g('ustg_1980/__14a.html'),
    readOn: READ,
    quote: 'In der Rechnung sind auch die Umsatzsteuer-Identifikationsnummer des Unternehmers und die des Leistungsempfängers anzugeben.',
  },
  correction: {
    ref: '§ 31 Abs. 5 UStDV',
    url: g('ustdv_1980/__31.html'),
    readOn: READ,
    quote: 'durch ein Dokument, das spezifisch und eindeutig auf die Rechnung bezogen ist, übermittelt werden',
  },
  unchangeable: {
    ref: '§ 146 Abs. 4 AO',
    url: g('ao_1977/__146.html'),
    readOn: READ,
    quote: 'Eine Buchung oder eine Aufzeichnung darf nicht in einer Weise verändert werden, dass der ursprüngliche Inhalt nicht mehr feststellbar ist.',
  },
} as const satisfies Record<string, LawSheet>

export type LawId = keyof typeof LAW

/** Numbers from the law that code calculates or checks with, each with its sheet. */
export const LAW_VALUES = {
  vatRates: { values: ['19.00', '7.00'], law: 'vat_rate' },
  smallAmountGross: { value: '250.00', law: 'small_amount' },
} as const satisfies Record<string, { law: LawId } & Record<string, unknown>>
