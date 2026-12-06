// Money is stored as integer minor units: CLP = pesos, USD/EUR = cents.
// No floats cross this module's boundary except for display strings.

export const CUR = {
  CLP: { exp: 0, group: '.', decimal: ',', symbol: '$', label: 'Chilean peso' },
  USD: { exp: 2, group: ',', decimal: '.', symbol: '$', label: 'US dollar' },
  EUR: { exp: 2, group: ',', decimal: '.', symbol: '€', label: 'Euro' },
};

export const CURRENCIES = ['CLP', 'USD', 'EUR'];

export const isCurrency = (c) => Object.prototype.hasOwnProperty.call(CUR, c);

export const expOf = (currency) => (CUR[currency] || CUR.CLP).exp;

/** Absolute value → "1.234.567" / "1,234.56" (never signed, never symbol). */
export function formatMinor(minor, currency) {
  const c = CUR[currency] || CUR.CLP;
  const abs = Math.abs(Math.round(Number(minor) || 0));
  let s = String(abs);
  if (c.exp > 0) s = s.padStart(c.exp + 1, '0');
  const int = c.exp > 0 ? s.slice(0, -c.exp) : s;
  const frac = c.exp > 0 ? s.slice(-c.exp) : '';
  const grouped = int.replace(/\B(?=(\d{3})+(?!\d))/g, c.group);
  return grouped + (frac ? c.decimal + frac : '');
}

/** "1234567" (CLP) → "$1.234.567"; negative gets a true minus sign. */
export function money(minor, currency) {
  const c = CUR[currency] || CUR.CLP;
  return (minor < 0 ? '−' : '') + c.symbol + formatMinor(minor, currency);
}

/** Always carries a sign: "+$1.234" / "−$1.234" / "$0". */
export function signed(minor, currency) {
  const c = CUR[currency] || CUR.CLP;
  const sign = minor > 0 ? '+' : minor < 0 ? '−' : '';
  return sign + c.symbol + formatMinor(minor, currency);
}

/** Typed text → integer minor units, or null when there is no number. */
export function parseMinor(input, currency) {
  const c = CUR[currency] || CUR.CLP;
  let s = String(input ?? '').replace(/[^\d.,]/g, '');
  if (!s) return null;
  if (c.exp === 0) {
    const digits = s.replace(/[.,]/g, '');
    return digits ? Number(digits) : null;
  }
  if (!s.includes('.')) {
    // A lone comma followed by 1–2 digits is a decimal comma (some phone keyboards).
    const m = s.match(/^(\d[\d,]*),(\d{1,2})$/);
    if (m) s = m[1].replace(/,/g, '') + '.' + m[2];
  }
  s = s.replace(/,/g, '');
  const v = Number.parseFloat(s);
  return Number.isFinite(v) ? Math.round(v * 10 ** c.exp) : null;
}

/** Keypad text ("12.5" / "12480") → minor units, tolerant of a trailing dot. */
export function rawToMinor(raw, currency) {
  const c = CUR[currency] || CUR.CLP;
  if (!raw) return 0;
  if (c.exp === 0) return Math.round(Number(raw) || 0);
  const [int, frac = ''] = String(raw).split('.');
  const padded = (frac + '0'.repeat(c.exp)).slice(0, c.exp);
  return Math.round(Number((int || '0') + padded) || 0);
}

/** Minor units → keypad text ("12.50" / "12480"). */
export function minorToRaw(minor, currency) {
  const c = CUR[currency] || CUR.CLP;
  const abs = Math.abs(Math.round(minor));
  if (c.exp === 0) return String(abs);
  const s = String(abs).padStart(c.exp + 1, '0');
  return s.slice(0, -c.exp) + '.' + s.slice(-c.exp);
}

/** Keypad text → display text with grouping but no symbol ("12.480"). */
export function groupRaw(raw, currency) {
  const c = CUR[currency] || CUR.CLP;
  if (!raw) return '';
  const [int, frac] = String(raw).split('.');
  const grouped = (int || '0').replace(/\B(?=(\d{3})+(?!\d))/g, c.group);
  return raw.includes('.') ? grouped + c.decimal + (frac || '') : grouped;
}

/** Integer math helper: sum of entries in minor units. */
export const sum = (list, pick) => list.reduce((acc, x) => acc + (pick(x) || 0), 0);

/** Decimal number (from an old backup or an export) → minor units. */
export function toMinor(amount, currency) {
  return Math.round((Number(amount) || 0) * 10 ** expOf(currency));
}

/** Minor units → decimal number, for spreadsheets only. */
export function fromMinor(minor, currency) {
  return (Number(minor) || 0) / 10 ** expOf(currency);
}
