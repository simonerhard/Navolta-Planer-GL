export const colours = [
  { key: '', name: 'Ohne Farbe', symbol: '', hex: '#536d62' },
  { key: 'red', name: 'Rot', symbol: '🔴', hex: '#ac302f', meaning: 'Kritisch / Sofort', category: 'category2' },
  { key: 'orange', name: 'Orange', symbol: '🟠', hex: '#a95013', meaning: 'Entscheidung erforderlich', category: 'category14' },
  { key: 'yellow', name: 'Gelb', symbol: '🟡', hex: '#886409', meaning: 'Rückmeldung ausstehend', category: 'category3' },
  { key: 'blue', name: 'Blau', symbol: '🔵', hex: '#225ca6', meaning: 'In Bearbeitung', category: 'category5' },
  { key: 'green', name: 'Grün', symbol: '🟢', hex: '#267047', meaning: 'Freigegeben', category: 'category4' },
  { key: 'purple', name: 'Violett', symbol: '🟣', hex: '#744aa5', meaning: 'Vertraulich', category: 'category6' }
];

export const taskColours = [
  ['', 'Ohne Farbe', colours[0].hex],
  ...colours.slice(1).map(({category, symbol, name, meaning, hex}) => [category, `${symbol} ${name} · ${meaning}`, hex]),
  ['category1', 'Rosa · bestehende Kennzeichnung', '#a63876']
];

export const presets = [
  ['Akontos', 'orange', '', 'Akontorechnungen, Freigaben und Zahlungseingänge'],
  ['Bestellungen', 'blue', '', 'Materialbestellungen, Liefertermine und Auftragsbestätigungen'],
  ['Aufgaben Simon', 'blue', '', 'Aufgaben in Simons Verantwortung'],
  ['Aufgaben Fitim', 'blue', '', 'Aufgaben in Fitims Verantwortung'],
  ['Dringend & Eskalationen', 'red', '🔴', 'Kritische Themen, sofortige Entscheidungen und Probleme'],
  ['Geschäftsführer-Abstimmung', 'orange', '🤝', 'Themen, die ihr gemeinsam besprecht oder entscheidet'],
  ['Strategie & Unternehmensentwicklung', 'blue', '🎯', 'Unternehmensziele, Wachstum und neue Geschäftsfelder'],
  ['Finanzen & Liquidität', 'orange', '💰', 'Debitoren, Kreditoren, Zahlungsplanung, Budget und Liquidität'],
  ['Projekte & Wirtschaftlichkeit', 'blue', '📊', 'Projektcontrolling, Nachträge, Kosten und Projektrisiken'],
  ['Personal & Organisation', 'purple', '👷', 'Personalplanung, Rekrutierung, Gespräche und Zuständigkeiten'],
  ['Einkauf & Lieferanten', 'blue', '🛒', 'Rahmenverträge, Preisverhandlungen und strategische Beschaffung'],
  ['Verträge & Rechtliches', 'purple', '⚖️', 'Verträge, Versicherungen, rechtliche Themen und Haftung'],
  ['Prozesse & Digitalisierung', 'blue', '⚙️', 'Microsoft 365, Abläufe, Automatisierung und Qualitätsmanagement'],
  ['Geschäftsführungssitzung', 'orange', '📅', 'Traktanden, Sitzungsaufgaben, Beschlüsse und Nachverfolgung'],
  ['Warten auf Rückmeldung', 'yellow', '⏳', 'Offene Entscheidungen, externe Rückmeldungen und Abhängigkeiten']
].map(([name, colour, symbol, description], index) => ({id: `preset:${index}`, name, colour, symbol, description}));

export const nameKey = name => name.trim().replace(/\s+/g, ' ').toLocaleLowerCase('de-CH');
export const bucketColour = key => colours.find(tone => tone.key === key) || colours[0];

export function bucketFromGraph(raw) {
  const match = colours.slice(1).find(tone => raw.name.startsWith(`${tone.symbol} `));
  const name = match ? raw.name.slice(match.symbol.length).trim() : raw.name.trim();
  return {id: raw.id, name, colour: match?.key || '', etag: raw['@odata.etag']};
}

// Planner's bucket resource stores the name, with no separate colour field.
export function plannerBucketName(name, colour) {
  return [bucketColour(colour).symbol, name.trim()].filter(Boolean).join(' ');
}

export function selectableBuckets(saved) {
  const names = new Set(saved.map(bucket => nameKey(bucket.name)));
  return [...saved, ...presets.filter(bucket => !names.has(nameKey(bucket.name)))];
}
