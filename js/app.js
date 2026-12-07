// Expense Tracker v2 — app controller, views and sheets.
// Storage: IndexedDB (js/db.js). Money: integer minor units (js/money.js).

import * as money from './money.js';
import * as db from './db.js';
import * as backup from './backup.js';
import { buildXlsx } from './xlsx.js';

const APP_VERSION = 'v2.1';
const BUILD = '20261206';

/* ============================== helpers ============================== */

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad2 = (n) => String(n).padStart(2, '0');
const clone = (v) => JSON.parse(JSON.stringify(v));

const ICONS = {
  filter: '<path d="M4 5h16l-6.2 7.4V19l-3.6-1.8v-4.8z"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  back: '<path d="M15 5l-7 7 7 7"/>',
  chev: '<path d="M9 5l7 7-7 7"/>',
  grip: '<path d="M9 6.5h.01M9 12h.01M9 17.5h.01M15 6.5h.01M15 12h.01M15 17.5h.01"/>',
  star: '<path d="M12 4.6l2.3 4.7 5.2.75-3.75 3.65.9 5.15L12 16.4l-4.65 2.45.9-5.15L4.5 10.05l5.2-.75z"/>',
  bksp: '<path d="M9 6h9.5a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H9l-5.2-6z"/><path d="M13.5 10l4 4M17.5 10l-4 4"/>',
  close: '<path d="M6 6l12 12M18 6L6 18"/>',
  check: '<path d="M5 12.5l4.5 4.5L19 7"/>',
  arrow: '<path d="M5 12h14M13 6l6 6-6 6"/>',
  wallet: '<rect x="3.5" y="6.5" width="17" height="12" rx="2.5"/><path d="M16 12.5h2"/>',
  tag: '<path d="M4 4h7l9 9-7 7-9-9z"/><circle cx="8.2" cy="8.2" r="1.3"/>',
  caret: '<path d="M6 9.5l6 6 6-6"/>',
};
const icon = (n, cls = '') => `<svg class="ico ${cls}" viewBox="0 0 24 24" aria-hidden="true">${ICONS[n]}</svg>`;

/* ---------- colours for category / account chips ---------- */
/** HSL (h in degrees, s/l in 0–1) → #rrggbb. */
function hslToHex(h, s, l) {
  const a = s * Math.min(l, 1 - l);
  const f = (n) => {
    const k = (n + h / 30) % 12;
    const c = l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1));
    return Math.round(255 * c).toString(16).padStart(2, '0');
  };
  return '#' + f(0) + f(8) + f(4);
}

/** 24 muted hues, evenly spaced — the quick picks in the colour sheet. */
const CHIP_COLORS = Array.from({ length: 24 }, (_, i) => hslToHex(i * 15, 0.42, 0.45));

const isHexColor = (v) => /^#[0-9a-f]{6}$/i.test(String(v || ''));
const fallbackColor = (id) => CHIP_COLORS[(Math.max(1, Number(id) || 1) - 1) % CHIP_COLORS.length];
const categoryColor = (id) => {
  const c = (categoryOf(id) || {}).color;
  return isHexColor(c) ? c : fallbackColor(id);
};
const accountColor = (id) => {
  const c = (accountOf(id) || {}).color;
  return isHexColor(c) ? c : fallbackColor(id);
};

/** A random preset colour, skipping the ones already in use. */
function randomChipColor(taken) {
  const used = new Set((taken || []).filter(isHexColor).map((c) => c.toLowerCase()));
  const free = CHIP_COLORS.filter((c) => !used.has(c.toLowerCase()));
  const pool = free.length ? free : CHIP_COLORS;
  return pool[Math.floor(Math.random() * pool.length)];
}
const colorOf = categoryColor;

/* ============================== themes ============================== */
/* Muted palettes; the money colours stay put so amounts never clash. */
const THEMES = {
  paper: {
    name: 'Paper',
    light: {
      bg: '#f7f5f0', page: '#e9e5db', surface: '#fffdf9', surface2: '#efebe2', key: '#f3efe7', daybar: '#ffffff',
      ink: '#1a1713', ink2: '#6e675b', ink3: '#8c8272', hair: '#e7e2d6',
      accent: '#2f5a4c', 'accent-ink': '#fffdf9', 'accent-soft': '#e6eeea',
      bar: '#c0b6a0', 'bar-in': '#8dbfa4',
    },
    dark: {
      bg: '#141310', page: '#0b0a08', surface: '#1c1a16', surface2: '#272420', key: '#241f1a', daybar: '#2b2722',
      ink: '#f4f0e7', ink2: '#a9a093', ink3: '#8b8377', hair: '#2d2923',
      accent: '#93c3b1', 'accent-ink': '#0e2019', 'accent-soft': '#1e2b26',
      bar: '#4c463a', 'bar-in': '#356656',
    },
  },
  slate: {
    name: 'Slate',
    light: {
      bg: '#f3f5f7', page: '#e4e8ed', surface: '#ffffff', surface2: '#e8edf2', key: '#eef2f6', daybar: '#ffffff',
      ink: '#182028', ink2: '#5d6b7a', ink3: '#8494a3', hair: '#dce2e9',
      accent: '#3f5b73', 'accent-ink': '#ffffff', 'accent-soft': '#e3eaf1',
      bar: '#b9c4cf', 'bar-in': '#93b7ad',
    },
    dark: {
      bg: '#0f1418', page: '#080b0e', surface: '#171d23', surface2: '#222a32', key: '#1d242b', daybar: '#262f38',
      ink: '#e9eef3', ink2: '#9aa8b6', ink3: '#71818f', hair: '#28313a',
      accent: '#8fb0c7', 'accent-ink': '#0b1218', 'accent-soft': '#1b252d',
      bar: '#3f4a56', 'bar-in': '#2f5a52',
    },
  },
  sand: {
    name: 'Sand',
    light: {
      bg: '#f8f4ec', page: '#ece5d7', surface: '#fffdf7', surface2: '#f1ead9', key: '#f5efdf', daybar: '#ffffff',
      ink: '#241d14', ink2: '#6f6353', ink3: '#93866f', hair: '#e9dfcc',
      accent: '#7a5c33', 'accent-ink': '#fffdf7', 'accent-soft': '#f0e8d8',
      bar: '#c9b998', 'bar-in': '#a8bf94',
    },
    dark: {
      bg: '#171310', page: '#0d0a08', surface: '#1f1a15', surface2: '#2a231b', key: '#241d16', daybar: '#2e261c',
      ink: '#f3ece0', ink2: '#b3a691', ink3: '#8a7d68', hair: '#322a20',
      accent: '#c9a877', 'accent-ink': '#1a1309', 'accent-soft': '#2a2218',
      bar: '#4f4534', 'bar-in': '#3d5741',
    },
  },
  sage: {
    name: 'Sage',
    light: {
      bg: '#f4f6f1', page: '#e6e9e0', surface: '#fdfefb', surface2: '#e9ede2', key: '#eef1e7', daybar: '#ffffff',
      ink: '#1a2117', ink2: '#616c59', ink3: '#8a937e', hair: '#dee4d6',
      accent: '#4c6b4a', 'accent-ink': '#ffffff', 'accent-soft': '#e5ecdf',
      bar: '#bfc9b1', 'bar-in': '#8fb79a',
    },
    dark: {
      bg: '#11150f', page: '#0a0d08', surface: '#191f16', surface2: '#232b1f', key: '#1d2419', daybar: '#28311f',
      ink: '#eef2e8', ink2: '#a3ad97', ink3: '#7c8770', hair: '#29321f',
      accent: '#9dbf94', 'accent-ink': '#0d150a', 'accent-soft': '#1f2a19',
      bar: '#414c37', 'bar-in': '#35583b',
    },
  },
  clay: {
    name: 'Clay',
    light: {
      bg: '#f9f4f1', page: '#ece2dc', surface: '#fffdfb', surface2: '#f2e8e2', key: '#f6ede8', daybar: '#ffffff',
      ink: '#241a17', ink2: '#6f5d56', ink3: '#97837b', hair: '#e9dbd3',
      accent: '#7c4f43', 'accent-ink': '#fffdfb', 'accent-soft': '#f1e4de',
      bar: '#ccb5a8', 'bar-in': '#a9bfa4',
    },
    dark: {
      bg: '#171210', page: '#0d0908', surface: '#201917', surface2: '#2b2220', key: '#241c19', daybar: '#2f2521',
      ink: '#f5ebe6', ink2: '#b5a49c', ink3: '#8c7a72', hair: '#332824',
      accent: '#c98f7c', 'accent-ink': '#1a0f0b', 'accent-soft': '#2b211d',
      bar: '#4f413b', 'bar-in': '#3f5a42',
    },
  },
  ink: {
    name: 'Ink',
    light: {
      bg: '#f2f2f2', page: '#e2e2e2', surface: '#ffffff', surface2: '#e9e9e9', key: '#f0f0f0', daybar: '#ffffff',
      ink: '#111111', ink2: '#5a5a5a', ink3: '#8a8a8a', hair: '#dedede',
      accent: '#2b2b2b', 'accent-ink': '#ffffff', 'accent-soft': '#ececec',
      bar: '#bdbdbd', 'bar-in': '#a8bfa4',
    },
    dark: {
      bg: '#0d0d0d', page: '#050505', surface: '#161616', surface2: '#202020', key: '#1a1a1a', daybar: '#242424',
      ink: '#f2f2f2', ink2: '#a0a0a0', ink3: '#757575', hair: '#262626',
      accent: '#d0d0d0', 'accent-ink': '#0a0a0a', 'accent-soft': '#1d1d1d',
      bar: '#3d3d3d', 'bar-in': '#35543a',
    },
  },
  moss: {
    name: 'Moss',
    light: {
      bg: '#f2f4ed', page: '#e4e7db', surface: '#fbfcf7', surface2: '#eaeee1', key: '#eff2e7', daybar: '#ffffff',
      ink: '#1d2418', ink2: '#5f6b54', ink3: '#87917a', hair: '#dde3d1',
      accent: '#55663f', 'accent-ink': '#fbfcf7', 'accent-soft': '#e6ecdb',
      bar: '#bfc9ac', 'bar-in': '#92b48f',
    },
    dark: {
      bg: '#12160f', page: '#0a0d08', surface: '#1a1f17', surface2: '#242b20', key: '#1e2419', daybar: '#293020',
      ink: '#eef2e6', ink2: '#a5ae98', ink3: '#7e8771', hair: '#2a3320',
      accent: '#a3bd8a', 'accent-ink': '#101508', 'accent-soft': '#202818',
      bar: '#414a34', 'bar-in': '#35573a',
    },
  },
  plum: {
    name: 'Plum',
    light: {
      bg: '#f5f3f6', page: '#e8e4ea', surface: '#fdfbfe', surface2: '#ede8f0', key: '#f2eef4', daybar: '#ffffff',
      ink: '#241f27', ink2: '#665d6d', ink3: '#8e8497', hair: '#e3dce8',
      accent: '#6b5170', 'accent-ink': '#fdfbfe', 'accent-soft': '#eee6f0',
      bar: '#c6b9cc', 'bar-in': '#a5bfa2',
    },
    dark: {
      bg: '#141117', page: '#0b090e', surface: '#1c1820', surface2: '#262129', key: '#211c25', daybar: '#2b2530',
      ink: '#f2ecf5', ink2: '#ada4b6', ink3: '#847b8f', hair: '#2e2836',
      accent: '#b79bc0', 'accent-ink': '#150f18', 'accent-soft': '#241e2a',
      bar: '#443c4c', 'bar-in': '#3b5540',
    },
  },
  ocean: {
    name: 'Ocean',
    light: {
      bg: '#eef3f4', page: '#dfe7e9', surface: '#fbfdfd', surface2: '#e5edee', key: '#ebf1f2', daybar: '#ffffff',
      ink: '#16232a', ink2: '#5a6f77', ink3: '#83969d', hair: '#d7e2e4',
      accent: '#35636b', 'accent-ink': '#fbfdfd', 'accent-soft': '#e0ebec',
      bar: '#b3c6c9', 'bar-in': '#8fb5a8',
    },
    dark: {
      bg: '#0d1416', page: '#060a0b', surface: '#151d20', surface2: '#1f292d', key: '#1a2326', daybar: '#232d31',
      ink: '#e7f0f1', ink2: '#98aab0', ink3: '#6f8188', hair: '#243036',
      accent: '#84b4bb', 'accent-ink': '#081215', 'accent-soft': '#182427',
      bar: '#3a484d', 'bar-in': '#2f534c',
    },
  },
  copper: {
    name: 'Copper',
    light: {
      bg: '#f7f0ea', page: '#eadfd6', surface: '#fffbf8', surface2: '#f1e7df', key: '#f5ece5', daybar: '#ffffff',
      ink: '#241a14', ink2: '#6d5a4e', ink3: '#968174', hair: '#e8d9cd',
      accent: '#8a5a3c', 'accent-ink': '#fffbf8', 'accent-soft': '#f2e4da',
      bar: '#ccb5a3', 'bar-in': '#a3bb97',
    },
    dark: {
      bg: '#17110d', page: '#0d0906', surface: '#201813', surface2: '#2b211a', key: '#241b15', daybar: '#2f241c',
      ink: '#f5ebe2', ink2: '#b5a294', ink3: '#8c7868', hair: '#332821',
      accent: '#cf9c78', 'accent-ink': '#1a110a', 'accent-soft': '#2b211a',
      bar: '#4f4033', 'bar-in': '#3f5740',
    },
  },
  rose: {
    name: 'Rose',
    light: {
      bg: '#f9f1f0', page: '#ece0de', surface: '#fffbfa', surface2: '#f2e6e4', key: '#f6ecea', daybar: '#ffffff',
      ink: '#251a1a', ink2: '#6f5a59', ink3: '#98817f', hair: '#ead9d6',
      accent: '#8c5a5f', 'accent-ink': '#fffbfa', 'accent-soft': '#f2e3e3',
      bar: '#cdb5b2', 'bar-in': '#a7bca0',
    },
    dark: {
      bg: '#17100f', page: '#0d0808', surface: '#201816', surface2: '#2b211f', key: '#241a18', daybar: '#2f2421',
      ink: '#f5eae8', ink2: '#b5a19f', ink3: '#8c7775', hair: '#332724',
      accent: '#cf8f8f', 'accent-ink': '#1a0d0c', 'accent-soft': '#2b201e',
      bar: '#4f403c', 'bar-in': '#3f5640',
    },
  },
  mist: {
    name: 'Mist',
    light: {
      bg: '#f2f5f7', page: '#e4e9ed', surface: '#fdfeff', surface2: '#e8eef2', key: '#eef3f6', daybar: '#ffffff',
      ink: '#1a2229', ink2: '#5c6b76', ink3: '#8595a0', hair: '#dae2e9',
      accent: '#46657a', 'accent-ink': '#fdfeff', 'accent-soft': '#e3ebf1',
      bar: '#b9c6d0', 'bar-in': '#94b8ae',
    },
    dark: {
      bg: '#0f1418', page: '#080b0e', surface: '#171e23', surface2: '#212a31', key: '#1c242b', daybar: '#252f36',
      ink: '#e9eff4', ink2: '#9aa9b5', ink3: '#71818d', hair: '#27313a',
      accent: '#8db0c9', 'accent-ink': '#0a1218', 'accent-soft': '#1a252d',
      bar: '#3e4a55', 'bar-in': '#2f5a52',
    },
  },
};

/* money stays consistent across themes so red/green never fights them */
const MONEY_LIGHT = { pos: '#2e6b4f', 'pos-soft': '#e8f1ea', neg: '#a8463a', 'neg-soft': '#f8e9e5' };
const MONEY_DARK = { pos: '#7cc49a', 'pos-soft': '#17281f', neg: '#e39a8a', 'neg-soft': '#2e1d19' };

/* Cards sit just above the page: a hairline edge and a quiet shadow. */
const CARD_SHADOW = {
  light: '0 1px 2px rgba(30,25,18,.04), 0 5px 14px rgba(30,25,18,.045)',
  dark: '0 1px 2px rgba(0,0,0,.35), 0 6px 18px rgba(0,0,0,.3)',
};

const darkQuery = window.matchMedia('(prefers-color-scheme: dark)');
/* auto follows the system; light/dark override it */
const isDark = () => S.scheme === 'dark' || (S.scheme === 'auto' && darkQuery.matches);

function applyTheme() {
  const set = THEMES[S.theme][isDark() ? 'dark' : 'light'];
  const moneySet = isDark() ? MONEY_DARK : MONEY_LIGHT;
  const root = document.documentElement;
  Object.keys(set).forEach((k) => root.style.setProperty('--' + k, set[k]));
  Object.keys(moneySet).forEach((k) => root.style.setProperty('--' + k, moneySet[k]));
  root.style.setProperty('--card-shadow', isDark() ? CARD_SHADOW.dark : CARD_SHADOW.light);
  root.style.colorScheme = isDark() ? 'dark' : 'light';
}
darkQuery.addEventListener('change', () => { if (S.scheme === 'auto') { applyTheme(); render(); } });

/* ---------- coloured chips ---------- */
function hexToRgb(hex) {
  const h = String(hex).replace('#', '');
  const n = h.length === 3 ? h.split('').map((c) => c + c).join('') : h;
  return [parseInt(n.slice(0, 2), 16), parseInt(n.slice(2, 4), 16), parseInt(n.slice(4, 6), 16)];
}
function mix(hex, target, amount) {
  const a = hexToRgb(hex);
  const b = hexToRgb(target);
  const c = a.map((v, i) => Math.round(v + (b[i] - v) * amount));
  return '#' + c.map((v) => v.toString(16).padStart(2, '0')).join('');
}
const luminance = (hex) => {
  const [r, g, b] = hexToRgb(hex);
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255;
};
/** Tinted chip: readable on both themes, tinted with the item's colour. */
function chipVars(hex, subtle) {
  const base = isDark() ? mix(hex, '#ffffff', 0.3) : mix(hex, '#000000', 0.35);
  const rgb = hexToRgb(base).join(', ');
  const alpha = isDark() ? (subtle ? 0.18 : 0.26) : (subtle ? 0.12 : 0.2);
  return `--chip:${base};--chip-bg:rgba(${rgb},${alpha})`;
}
/** A selected chip is a solid pill with white text — darken the colour until white reads. */
function chipOn(hex) {
  let t = 0.18;
  let base = mix(hex, '#000000', t);
  while (t < 0.86 && luminance(base) > 0.40) {
    t += 0.07;
    base = mix(hex, '#000000', t);
  }
  return `--chip:${base};--chip-bg:${base};--chip-ink:#ffffff`;
}

/** Repaint a chip in place — class alone is not enough, the colours are inline vars. */
function paintChip(el, hex, on) {
  el.classList.toggle('on', on);
  el.setAttribute('style', on ? chipOn(hex) : chipVars(hex));
}

/* ---------- dates ---------- */

const TODAY = (() => { const d = new Date(); d.setHours(0, 0, 0, 0); return d; })();
const ymd = (d) => d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
const shiftDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const addMonths = (d, n) => new Date(d.getFullYear(), d.getMonth() + n, 1);
const addYears = (d, n) => new Date(d.getFullYear() + n, 0, 1);
const timeNow = () => { const d = new Date(); return pad2(d.getHours()) + ':' + pad2(d.getMinutes()); };
const nowLocal = () => {
  const d = new Date();
  d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 16);
};
const shortDate = (d) => d.toLocaleDateString('en-US', { day: 'numeric', month: 'short' });

function startOfWeek(d) {
  const x = new Date(d);
  const dow = (x.getDay() + 6) % 7;
  x.setDate(x.getDate() - dow);
  x.setHours(0, 0, 0, 0);
  return x;
}
function isoWeek(d) {
  const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const dayNum = (t.getUTCDay() + 6) % 7;
  t.setUTCDate(t.getUTCDate() - dayNum + 3);
  const firstThursday = new Date(Date.UTC(t.getUTCFullYear(), 0, 4));
  const fDayNum = (firstThursday.getUTCDay() + 6) % 7;
  firstThursday.setUTCDate(firstThursday.getUTCDate() - fDayNum + 3);
  return 1 + Math.round((t - firstThursday) / (7 * 864e5));
}
function isoWeekYear(d) {
  const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const dayNum = (t.getUTCDay() + 6) % 7;
  t.setUTCDate(t.getUTCDate() - dayNum + 3);
  return t.getUTCFullYear();
}
function dayLabel(key) {
  if (key === ymd(TODAY)) return 'Today';
  if (key === ymd(shiftDays(TODAY, -1))) return 'Yesterday';
  const [y, m, d] = key.split('-').map(Number);
  return new Date(y, m - 1, d).toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric' });
}
const entryDay = (e) => e.dt.slice(0, 10);

/* ---------- state ---------- */

const S = {
  view: 'ledger',
  theme: 'paper',
  scheme: 'auto',
  entries: [],
  accounts: [],
  categories: [],
  settings: {},
  filter: { accounts: new Set(), categories: new Set() },
  limit: 50,
  statMode: 'month',
  statAnchor: TODAY,
  statAccountId: null,
  catKind: 'expense',
};

let app, scroller, view, fab, sheetEl, backdrop, snackEl, restoreInput;
let snackTimer, closeTimer;
let currentEntry = null;

/* ---------- selectors ---------- */

const accountOf = (id) => S.accounts.find((a) => a.id === id) || null;
const categoryOf = (id) => S.categories.find((c) => c.id === id) || null;
const accountName = (id) => (accountOf(id) || {}).name || '—';
const accountCurrency = (id) => (accountOf(id) || { currency: 'CLP' }).currency;
const categoryName = (id) => (categoryOf(id) || {}).name || null;
const currencyOf = (e) => accountCurrency(e.accountId);
const sym = (c) => (money.CUR[c] || money.CUR.CLP).symbol;
const fmt = (minor, c) => money.formatMinor(minor, c);
const defaultAccountId = () => {
  const id = S.settings.defaultAccountId;
  return accountOf(id) ? id : (S.accounts[0] ? S.accounts[0].id : null);
};

function signedAmount(e) {
  const c = currencyOf(e);
  return (e.type === 'income' ? '+' : '−') + sym(c) + fmt(e.amountMinor, c);
}

function balanceOf(account) {
  let v = 0;
  for (const e of S.entries) {
    if (e.accountId !== account.id) continue;
    v += e.type === 'income' ? e.amountMinor : -e.amountMinor;
  }
  return v;
}

function matches(e) {
  if (S.filter.accounts.size && !S.filter.accounts.has(e.accountId)) return false;
  if (S.filter.categories.size && (!e.categoryId || !S.filter.categories.has(e.categoryId))) return false;
  return true;
}

function totalsOf(list) {
  const by = new Map();
  for (const e of list) {
    if (e.transferId) continue;
    const c = currencyOf(e);
    const o = by.get(c) || { in: 0, out: 0 };
    if (e.type === 'income') o.in += e.amountMinor; else o.out += e.amountMinor;
    by.set(c, o);
  }
  const primary = by.has('CLP') ? 'CLP' : (by.size ? Array.from(by.keys())[0] : 'CLP');
  return { by, primary };
}

/* ============================== storage ============================== */

async function load() {
  const [entries, accounts, categories, settings] = await Promise.all(
    ['entries', 'accounts', 'categories', 'settings'].map((n) => db.getAll(n)),
  );
  entries.sort((a, b) => (a.dt < b.dt ? 1 : a.dt > b.dt ? -1 : b.id - a.id));
  accounts.sort((a, b) => (a.pos - b.pos) || (a.id - b.id));
  categories.sort((a, b) => (a.kind === b.kind
    ? (a.pos - b.pos) || a.name.localeCompare(b.name)
    : (a.kind < b.kind ? -1 : 1)));
  S.entries = entries;
  S.accounts = accounts;
  S.categories = categories;
  S.settings = Object.fromEntries(settings.map((s) => [s.key, s.value]));
  if (!accountOf(S.settings.defaultAccountId)) S.settings.defaultAccountId = accounts[0] ? accounts[0].id : null;
  if (S.settings.theme && THEMES[S.settings.theme]) S.theme = S.settings.theme;
  if (['auto', 'light', 'dark'].includes(S.settings.scheme)) S.scheme = S.settings.scheme;
  if (!S.statAccountId || !accountOf(S.statAccountId)) S.statAccountId = defaultAccountId();
  S.filter.accounts.forEach((id) => { if (!accountOf(id)) S.filter.accounts.delete(id); });
  S.filter.categories.forEach((id) => { if (!categoryOf(id)) S.filter.categories.delete(id); });
}

const DEFAULT_CATEGORIES = [
  ['Groceries', 'expense'], ['Restaurants', 'expense'], ['Coffee', 'expense'], ['Transport', 'expense'],
  ['Home', 'expense'], ['Health', 'expense'], ['Subscriptions', 'expense'], ['Shopping', 'expense'],
  ['Fun', 'expense'], ['Gifts', 'expense'], ['Other', 'expense'],
  ['Salary', 'income'], ['Freelance', 'income'], ['Interest', 'income'], ['Refunds', 'income'],
];

async function seedIfNeeded() {
  const settings = await db.getAll('settings');
  if (settings.some((s) => s.key === 'seeded')) return;
  await db.write(['accounts', 'categories', 'settings'], (s) => {
    const r = s.accounts.add({ name: 'Cash', currency: 'CLP', pos: 0, color: CHIP_COLORS[0] });
    r.onsuccess = () => s.settings.put({ key: 'defaultAccountId', value: r.result });
    DEFAULT_CATEGORIES.forEach(([name, kind], i) => s.categories.add({
      name,
      kind,
      pos: i,
      color: hslToHex((i * 360) / DEFAULT_CATEGORIES.length, 0.42, 0.45),
    }));
    s.settings.put({ key: 'seeded', value: true });
  });
}

async function setSetting(key, value) {
  S.settings[key] = value;
  await db.write('settings', (s) => s.put({ key, value }));
}

function snapshot() {
  return {
    entries: clone(S.entries),
    accounts: clone(S.accounts),
    categories: clone(S.categories),
    settings: Object.entries(S.settings).map(([key, value]) => ({ key, value })),
  };
}

/** Run a mutation, reload, re-render, and offer undo. */
async function mutate(message, fn) {
  const snap = snapshot();
  await fn();
  await load();
  render();
  if (message) snack(message, 'Undo', async () => { await db.replaceAll(snap); await load(); render(); });
}

/* ============================== render ============================== */

function render() {
  applyTheme();
  const v = S.view;
  let html;
  if (v === 'ledger') html = tplLedger();
  else if (v === 'balances') html = tplBalances();
  else if (v === 'stats') html = tplStats();
  else if (v === 'settings') html = tplSettings();
  else if (v === 'theme') html = tplTheme();
  else if (v === 'accounts') html = tplAccounts();
  else if (v === 'categories') html = tplCategories();
  else html = tplData();

  view.innerHTML = html;
  const tab = ['balances', 'stats'].includes(v) ? v : (v === 'ledger' ? 'ledger' : 'settings');
  $$('.tab').forEach((b) => b.classList.toggle('on', b.dataset.tab === tab));
  fab.hidden = v !== 'ledger';

  if (v === 'accounts') initSort($('#accountList'), 'account');
  if (v === 'categories') initSort($('#categoryList'), 'category');
}

/* ============================== ledger ============================== */

function entryRow(e) {
  const c = currencyOf(e);
  let title;
  let label;
  let chipColor;
  let showChip = true;
  if (e.transferId) {
    const other = S.entries.find((x) => x.transferId === e.transferId && x.id !== e.id);
    title = (e.type === 'expense' ? 'To ' : 'From ') + (other ? accountName(other.accountId) : '—');
    label = 'Transfer';
    chipColor = '#7a7f8c';
  } else {
    label = categoryName(e.categoryId) || 'Uncategorized';
    chipColor = categoryColor(e.categoryId);
    if (e.description) title = e.description;
    else { title = label; showChip = false; }
  }
  return `<button class="trow" data-act="open" data-id="${e.id}" data-dt="${e.dt}">
    <span class="tmain">
      <span class="ttitle">${esc(title)}</span>
      <span class="tsub">
        ${showChip ? `<span class="cat" style="${chipVars(chipColor)}">${esc(label)}</span>` : ''}
        <span class="acct" style="${chipVars(accountColor(e.accountId), true)}">${esc(accountName(e.accountId))}</span>
      </span>
    </span>
    <span class="tside">
      <span class="tval ${e.type === 'income' ? 'pos' : 'neg'}">${signedAmount(e)}</span>
      <span class="tcur">${c}</span>
    </span>
  </button>`;
}

function tplLedger() {
  const list = S.entries.filter(matches);
  const shown = list.slice(0, S.limit);
  const groups = [];
  let last = null;
  for (const e of shown) {
    const k = entryDay(e);
    if (k !== last) { groups.push({ k, items: [] }); last = k; }
    groups[groups.length - 1].items.push(e);
  }
  const nA = S.filter.accounts.size;
  const nC = S.filter.categories.size;
  const any = nA + nC > 0;

  const body = groups.length
    ? groups.map((g) => `
        <h2 class="sect daylabel">${dayLabel(g.k)}</h2>
        <div class="card list daycard">${g.items.map(entryRow).join('')}</div>`).join('')
    : `<div class="empty">${any ? 'No entries match these filters.' : 'No entries yet. Tap + to record your first one.'}</div>`;

  const hasMore = list.length > shown.length;

  return `
  <div class="screenhead"><h1>Ledger</h1></div>
  <div class="tools">
    <button class="chip filterpill ${nA ? 'on' : ''}" data-act="filter-accounts">
      ${icon('wallet', 's')}<span>Accounts${nA ? ' · ' + nA : ''}</span>${icon('caret', 'caret')}
    </button>
    <button class="chip filterpill ${nC ? 'on' : ''}" data-act="filter-categories">
      ${icon('tag', 's')}<span>Categories${nC ? ' · ' + nC : ''}</span>${icon('caret', 'caret')}
    </button>
    ${any ? '<button class="chip" data-act="clear-filters">Clear</button>' : ''}
  </div>
  ${body}
  ${hasMore ? `<div class="moreinfo">Showing ${shown.length} of ${list.length} entries</div>
    <button class="more" data-act="more">Show ${Math.min(50, list.length - shown.length)} more</button>` : ''}`;
}

/* ============================== stats ============================== */

function periodRange() {
  const a = S.statAnchor;
  if (S.statMode === 'week') {
    const s = startOfWeek(a);
    return { s, e: shiftDays(s, 6) };
  }
  if (S.statMode === 'month') {
    return { s: new Date(a.getFullYear(), a.getMonth(), 1), e: new Date(a.getFullYear(), a.getMonth() + 1, 0) };
  }
  return { s: new Date(a.getFullYear(), 0, 1), e: new Date(a.getFullYear(), 11, 31) };
}
function periodTitle() {
  if (S.statMode === 'week') return { main: 'Week ' + isoWeek(S.statAnchor), year: String(isoWeekYear(S.statAnchor)) };
  if (S.statMode === 'month') {
    return { main: S.statAnchor.toLocaleDateString('en-US', { month: 'long' }), year: String(S.statAnchor.getFullYear()) };
  }
  return { main: String(S.statAnchor.getFullYear()), year: '' };
}
function periodRangeLabel() {
  const { s, e } = periodRange();
  if (S.statMode === 'week') {
    return shortDate(s) + ' – ' + shortDate(e) + (s.getFullYear() !== e.getFullYear() ? ' ' + e.getFullYear() : '');
  }
  if (S.statMode === 'month') return '1 – ' + e.getDate() + ' ' + s.toLocaleDateString('en-US', { month: 'long' });
  return 'January – December';
}
function shiftPeriod(dir) {
  if (S.statMode === 'week') S.statAnchor = shiftDays(S.statAnchor, 7 * dir);
  else if (S.statMode === 'month') S.statAnchor = addMonths(S.statAnchor, dir);
  else S.statAnchor = addYears(S.statAnchor, dir);
}
const canGoNext = () => periodRange().e < TODAY;

function tplStats() {
  const { s, e } = periodRange();
  const from = ymd(s);
  const to = ymd(e);
  const acc = accountOf(S.statAccountId) || S.accounts[0];
  if (!acc) return '<div class="screenhead"><h1>Stats</h1></div><div class="empty">Add an account to see statistics.</div>';
  const cur = acc.currency;

  const inPeriod = S.entries.filter((x) => !x.transferId && x.accountId === acc.id
    && entryDay(x) >= from && entryDay(x) <= to);

  let inc = 0;
  let out = 0;
  const byCat = new Map();
  const incCat = new Map();
  for (const x of inPeriod) {
    if (x.type === 'income') { inc += x.amountMinor; incCat.set(x.categoryId, (incCat.get(x.categoryId) || 0) + x.amountMinor); continue; }
    out += x.amountMinor;
    byCat.set(x.categoryId, (byCat.get(x.categoryId) || 0) + x.amountMinor);
  }
  const net = inc - out;

  const slices = Array.from(byCat.entries())
    .sort((p, q) => q[1] - p[1])
    .map(([id, v]) => ({ id, v, name: categoryName(id) || 'Uncategorized', color: colorOf(id) }));

  let donut = '<div class="empty" style="padding:26px 8px">No spending in this period.</div>';
  if (slices.length) {
    let acc2 = 0;
    const stops = slices.map((sl) => {
      const start = (acc2 / out) * 100;
      acc2 += sl.v;
      const end = (acc2 / out) * 100;
      return `${sl.color} ${start.toFixed(2)}% ${end.toFixed(2)}%`;
    }).join(', ');
    donut = `<div class="donut-wrap">
        <div class="donut" style="background:conic-gradient(${stops})"></div>
        <div class="dh"><div class="dh-k">Spent</div><div class="dh-v neg">${money.money(out, cur)}</div></div>
      </div>
      <div class="legend">
        ${slices.map((sl) => `<div class="lg">
          <span class="sw" style="background:${sl.color}"></span>
          <span class="lgn">${esc(sl.name)}</span>
          <span class="lgp">${Math.round((sl.v / out) * 100)}%</span>
          <span class="lgv neg">${money.money(sl.v, cur)}</span>
        </div>`).join('')}
      </div>`;
  }

  const maxInc = Math.max(1, ...Array.from(incCat.values()));
  const t = periodTitle();

  return `
  <div class="screenhead"><h1>Stats</h1></div>
  <div class="seg" style="margin-bottom:2px">
    <button class="${S.statMode === 'week' ? 'on' : ''}" data-act="stat-mode" data-mode="week">Week</button>
    <button class="${S.statMode === 'month' ? 'on' : ''}" data-act="stat-mode" data-mode="month">Month</button>
    <button class="${S.statMode === 'year' ? 'on' : ''}" data-act="stat-mode" data-mode="year">Year</button>
  </div>

  <div class="chips" style="margin-top:12px">
    ${S.accounts.map((x) => {
      const on = x.id === S.statAccountId;
      return `<button class="chip colored ${on ? 'on' : ''}" style="${on ? chipOn(accountColor(x.id)) : chipVars(accountColor(x.id))}" data-act="stat-account" data-id="${x.id}">${esc(x.name)} · ${x.currency}</button>`;
    }).join('')}
  </div>

  <section class="card" style="margin-top:12px">
    <div class="cardhead">
      <button class="navbtn" data-act="period-prev" aria-label="Previous period">${icon('back')}</button>
      <div class="cardtitle">${t.main}${t.year ? `<span class="y">${t.year}</span>` : ''}</div>
      <button class="navbtn" data-act="period-next" aria-label="Next period" ${canGoNext() ? '' : 'disabled'}>${icon('chev')}</button>
    </div>
    <div class="range">${periodRangeLabel()}</div>
    <div class="sumgrid">
      <div class="sumcol"><span class="k">In</span><span class="v pos">+${money.money(inc, cur)}</span></div>
      <div class="sumcol"><span class="k">Out</span><span class="v neg">−${money.money(out, cur)}</span></div>
      <div class="sumcol r"><span class="k">Net</span><span class="v ${net > 0 ? 'pos' : net < 0 ? 'neg' : ''}">${money.signed(net, cur)}</span></div>
    </div>
  </section>

  <h2 class="sect">Spending · ${cur}</h2>
  <div class="card">${donut}</div>

  <h2 class="sect">Income · ${cur}</h2>
  <div class="card">
    ${incCat.size ? Array.from(incCat.entries()).sort((p, q) => q[1] - p[1]).map(([id, v]) => `
      <div class="brow">
        <div class="btop"><span class="bname">${esc(categoryName(id) || 'Uncategorized')}</span><span class="bamt pos">${money.money(v, cur)}</span></div>
        <div class="btrack"><div class="bfill" style="width:${Math.max(2.5, (v / maxInc) * 100).toFixed(1)}%"></div></div>
      </div>`).join('') : '<div class="empty" style="padding:22px 8px">No income in this period.</div>'}
  </div>

  <p class="fine">Transfers between accounts are not counted as income or spending.</p>`;
}

/* ============================== balances ============================== */

function tplBalances() {
  const groups = [];
  for (const c of money.CURRENCIES) {
    const list = S.accounts.filter((a) => a.currency === c);
    if (!list.length) continue;
    const total = list.reduce((sum, a) => sum + balanceOf(a), 0);
    groups.push({ c, list, total });
  }
  return `
  <div class="screenhead"><h1>Balances</h1></div>
  ${groups.map((g) => `
    <h2 class="sect">${g.c}</h2>
    <div class="card list">
      ${g.list.map((a) => {
        const v = balanceOf(a);
        return `<div class="balrow"><span class="balname">${esc(a.name)}</span><span class="balamt ${v < 0 ? 'neg' : 'pos'}">${money.money(v, g.c)}</span></div>`;
      }).join('')}
      <div class="balrow total"><span class="balname">Total ${g.c}</span><span class="balamt ${g.total < 0 ? 'neg' : 'pos'}">${money.money(g.total, g.c)}</span></div>
    </div>`).join('')}
  <p class="fine">Balances include every entry on this device, transfers and opening balances alike.</p>`;
}

/* ============================== settings ============================== */

function tplSettings() {
  return `
  <div class="screenhead"><h1>Settings</h1></div>
  <div class="card list">
    <button class="lrow" data-act="go" data-view="theme"><span>Theme</span><span class="lv">${THEMES[S.theme].name} · ${S.scheme === 'auto' ? 'Auto' : S.scheme === 'dark' ? 'Dark' : 'Light'}</span>${icon('chev', 'chev')}</button>
    <button class="lrow" data-act="go" data-view="accounts"><span>Accounts</span><span class="lv">${S.accounts.length}</span>${icon('chev', 'chev')}</button>
    <button class="lrow" data-act="go" data-view="categories"><span>Categories</span><span class="lv">${S.categories.length}</span>${icon('chev', 'chev')}</button>
    <button class="lrow" data-act="go" data-view="data"><span>Data &amp; backup</span><span class="lv">${lastBackupLabel()}</span>${icon('chev', 'chev')}</button>
  </div>
  <p class="fine" style="text-align:center;margin-top:28px;line-height:1.6">
    Expense Tracker ${APP_VERSION} · ${BUILD}<br>
    Offline app · data stays on this device
  </p>`;
}

function tplTheme() {
  const mode = isDark() ? 'dark' : 'light';
  return `
  <header class="subhead">
    <button class="navbtn" data-act="back" aria-label="Back">${icon('back')}</button>
    <h1>Theme</h1><span class="spacer"></span>
  </header>

  <div class="seg" style="margin-bottom:14px">
    <button class="${S.scheme === 'auto' ? 'on' : ''}" data-act="scheme" data-scheme="auto">Auto</button>
    <button class="${S.scheme === 'light' ? 'on' : ''}" data-act="scheme" data-scheme="light">Light</button>
    <button class="${S.scheme === 'dark' ? 'on' : ''}" data-act="scheme" data-scheme="dark">Dark</button>
  </div>

  <p class="fine" style="margin:0 2px 14px;line-height:1.5">Auto follows your system setting. Muted palettes, chosen so they never fight the red and green amounts.</p>

  <div class="card list">
    ${Object.keys(THEMES).map((id) => {
      const t = THEMES[id][mode];
      return `<button class="theme-row ${S.theme === id ? 'on' : ''}" data-act="set-theme" data-id="${id}">
        <span class="theme-name">${THEMES[id].name}</span>
        <span class="theme-swatch" style="background:${t.bg};border-color:${t.hair}">
          <span class="dot" style="background:${t.surface};border-color:${t.hair}"></span>
          <span class="dot" style="background:${t.ink}"></span>
          <span class="dot" style="background:${t.accent}"></span>
        </span>
        <span class="theme-check">${S.theme === id ? icon('check') : ''}</span>
      </button>`;
    }).join('')}
  </div>`;
}

function lastBackupLabel() {
  const lb = S.settings.lastBackup;
  if (!lb || !lb.at) return 'never';
  const [d, t] = String(lb.at).split('T');
  const [y, m, da] = d.split('-').map(Number);
  return new Date(y, m - 1, da).toLocaleDateString('en-US', { day: 'numeric', month: 'short' });
}

function tplAccounts() {
  return `
  <header class="subhead">
    <button class="navbtn" data-act="back" aria-label="Back">${icon('back')}</button>
    <h1>Accounts</h1><span class="spacer"></span>
  </header>
  <div class="card list" id="accountList">
    ${S.accounts.map((a) => {
      const b = balanceOf(a);
      return `<div class="drow" data-id="${a.id}">
        <button class="grip" aria-label="Reorder ${esc(a.name)}">${icon('grip')}</button>
        <button class="dmain" data-act="edit-account" data-id="${a.id}">
          <div class="dname"><span class="sw" style="background:${accountColor(a.id)}"></span>${esc(a.name)}</div>
          <div class="dsub">${a.currency} · <span class="${b < 0 ? 'neg' : 'pos'}">${money.money(b, a.currency)}</span></div>
        </button>
        <button class="star ${a.id === S.settings.defaultAccountId ? 'on' : ''}" data-act="star-account" data-id="${a.id}" aria-label="Make default">${icon('star')}</button>
      </div>`;
    }).join('')}
  </div>
  <p class="fine">Drag the handle to reorder. The starred account is the default in new entries and Stats.</p>
  <button class="lrow addbtn" data-act="add-account">${icon('plus')}Add account</button>`;
}

function tplCategories() {
  const kind = S.catKind;
  const list = S.categories.filter((c) => c.kind === kind);
  const count = (id) => S.entries.filter((e) => e.categoryId === id).length;
  return `
  <header class="subhead">
    <button class="navbtn" data-act="back" aria-label="Back">${icon('back')}</button>
    <h1>Categories</h1><span class="spacer"></span>
  </header>
  <div class="seg two" style="margin-bottom:12px">
    <button class="${kind === 'expense' ? 'on' : ''}" data-act="category-kind" data-kind="expense">Expense</button>
    <button class="${kind === 'income' ? 'on' : ''}" data-act="category-kind" data-kind="income">Income</button>
  </div>
  <div class="card list" id="categoryList">
    ${list.map((c) => `
      <div class="drow" data-id="${c.id}">
        <button class="grip" aria-label="Reorder ${esc(c.name)}">${icon('grip')}</button>
        <button class="dmain" data-act="edit-category" data-id="${c.id}">
          <div class="dname"><span class="sw" style="background:${categoryColor(c.id)}"></span>${esc(c.name)}</div>
          <div class="dsub">${count(c.id)} ${count(c.id) === 1 ? 'entry' : 'entries'}</div>
        </button>
        ${icon('chev', 'chev')}
      </div>`).join('')}
  </div>
  <p class="fine">Drag to reorder. Tap a category to rename it or merge it into another.</p>
  <button class="lrow addbtn" data-act="add-category">${icon('plus')}Add category</button>`;
}

function tplData() {
  const lb = S.settings.lastBackup;
  return `
  <header class="subhead">
    <button class="navbtn" data-act="back" aria-label="Back">${icon('back')}</button>
    <h1>Data</h1><span class="spacer"></span>
  </header>
  <div class="card list">
    <button class="lrow" data-act="export-xlsx"><span>Export to Excel</span>${icon('chev', 'chev')}</button>
    <button class="lrow" data-act="export-csv"><span>Export as CSV</span>${icon('chev', 'chev')}</button>
    <button class="lrow" data-act="backup"><span>Save a full backup</span>${icon('chev', 'chev')}</button>
    <button class="lrow" data-act="restore"><span>Restore from a backup</span>${icon('chev', 'chev')}</button>
  </div>
  <p class="fine">${lb && lb.at
    ? `Last backup: ${String(lb.at).replace('T', ' ')} · ${lb.entries} ${lb.entries === 1 ? 'entry' : 'entries'}.`
    : 'No backup saved from this device yet.'}</p>
  <p class="fine">Backups include your accounts and categories. Restoring from the old app&rsquo;s backup is supported once.</p>`;
}

/* ============================== sheet plumbing ============================== */

function openSheet(html) {
  clearTimeout(closeTimer);
  sheetEl.innerHTML = html;
  sheetEl.hidden = false;
  backdrop.hidden = false;
  scroller.style.overflow = 'hidden';
  requestAnimationFrame(() => {
    app.classList.add('sheetopen');
    const auto = sheetEl.querySelector('[data-autofocus]');
    if (auto) auto.focus({ preventScroll: true });
    else sheetEl.focus({ preventScroll: true });
  });
}
function closeSheet() {
  app.classList.remove('sheetopen');
  scroller.style.overflow = '';
  clearTimeout(closeTimer);
  closeTimer = setTimeout(() => {
    sheetEl.hidden = true;
    backdrop.hidden = true;
    sheetEl.innerHTML = '';
    currentEntry = null;
  }, 300);
}

function confirmSheet({ title, body, confirmLabel = 'Confirm', danger = false }) {
  return new Promise((resolve) => {
    let done = false;
    const finish = (v) => {
      if (done) return;
      done = true;
      closeSheet();
      resolve(v);
    };
    openSheet(`
      <div class="grab"></div>
      <div class="shead"><h2>${esc(title)}</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
      <p class="fine" style="margin:0 2px 6px;font-size:13px;line-height:1.5">${body}</p>
      <div class="btnrow">
        <button class="btn ghost" id="cfNo">Cancel</button>
        <button class="btn ${danger ? 'ghost danger' : 'primary'}" id="cfYes">${esc(confirmLabel)}</button>
      </div>`);
    $('#cfNo', sheetEl).onclick = () => finish(false);
    $('#cfYes', sheetEl).onclick = () => finish(true);
    $('.xbtn', sheetEl).onclick = () => finish(false);
  });
}

/* ============================== entry sheet ============================== */

function blankEntry(id) {
  const acc = defaultAccountId();
  return {
    id: null,
    type: 'expense',
    accountId: acc,
    categoryId: null,
    raw: '',
    date: ymd(TODAY),
    time: timeNow(),
    description: '',
    transferId: null,
    fromLegId: null,
    toLegId: null,
    fromAccountId: acc,
    toAccountId: (S.accounts.find((a) => a.id !== acc) || S.accounts[0] || {}).id || null,
    fromRaw: '',
    toRaw: '',
    active: 'from',
    toTouched: false,
  };
}

function entryStateFrom(id) {
  const st = blankEntry();
  const e = S.entries.find((x) => x.id === id);
  if (!e) return st;
  const c = currencyOf(e);
  Object.assign(st, {
    id: e.id,
    type: e.type,
    accountId: e.accountId,
    categoryId: e.categoryId,
    raw: money.minorToRaw(e.amountMinor, c),
    date: e.dt.slice(0, 10),
    time: e.dt.slice(11, 16),
    description: e.description || '',
    transferId: e.transferId || null,
  });
  if (e.transferId) {
    const other = S.entries.find((x) => x.transferId === e.transferId && x.id !== e.id);
    const from = e.type === 'expense' ? e : other;
    const to = e.type === 'expense' ? other : e;
    Object.assign(st, {
      type: 'transfer',
      fromLegId: from.id,
      toLegId: to.id,
      fromAccountId: from.accountId,
      toAccountId: to.accountId,
      fromRaw: money.minorToRaw(from.amountMinor, currencyOf(from)),
      toRaw: money.minorToRaw(to.amountMinor, currencyOf(to)),
    });
  }
  return st;
}

const activeCurrency = (st) => accountCurrency(st.type === 'transfer'
  ? (st.active === 'from' ? st.fromAccountId : st.toAccountId)
  : st.accountId);

function entryValid(st) {
  if (st.type === 'transfer') {
    return st.fromAccountId !== st.toAccountId
      && money.rawToMinor(st.fromRaw, accountCurrency(st.fromAccountId)) > 0
      && money.rawToMinor(st.toRaw, accountCurrency(st.toAccountId)) > 0;
  }
  return money.rawToMinor(st.raw, accountCurrency(st.accountId)) > 0 && !!st.categoryId;
}

const dtLabel = (date, time) => {
  const [y, m, d] = String(date).split('-').map(Number);
  const label = new Date(y, m - 1, d).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  return label + ' · ' + time;
};

/** Typed text → digits (and at most one decimal separator for USD/EUR). */
function rawFromInput(text, currency) {
  const c = money.CUR[currency] || money.CUR.CLP;
  let s = String(text || '').replace(/[^\d.,]/g, '');
  if (c.exp === 0) return s.replace(/[.,]/g, '').slice(0, 9);
  s = s.replace(/,/g, '.');
  const first = s.indexOf('.');
  if (first >= 0) s = s.slice(0, first + 1) + s.slice(first + 1).replace(/\./g, '');
  const parts = s.split('.');
  const int = (parts[0] || '').slice(0, 9);
  const frac = parts.length > 1 ? parts[1].slice(0, c.exp) : null;
  return int + (frac !== null ? '.' + frac : '');
}

/** The amount input sizes itself to its content (tabular digits). */
function fitAmount(el) {
  el.style.width = Math.max(2, (el.value || '').length) + 'ch';
}

function entryHTML(st) {
  const isTr = st.type === 'transfer';
  const cur = activeCurrency(st);
  const c = money.CUR[cur] || money.CUR.CLP;
  const title = st.id ? (isTr ? 'Edit transfer' : 'Edit entry') : (isTr ? 'New transfer' : 'New entry');
  const color = st.type === 'income' ? 'pos' : 'neg';
  const inputMode = (currency) => ((money.CUR[currency] || money.CUR.CLP).exp > 0 ? 'decimal' : 'numeric');

  const amountBlock = isTr
    ? `<div class="tamts">
         <label class="tamt">
           <span class="tk">From amount</span>
           <input class="tinput neg" id="fromAmt" type="text" autocomplete="off" placeholder="0" data-autofocus
                  inputmode="${inputMode(accountCurrency(st.fromAccountId))}" value="${money.groupRaw(st.fromRaw, accountCurrency(st.fromAccountId))}" aria-label="From amount">
           <span class="tc">${accountCurrency(st.fromAccountId)}</span>
         </label>
         <label class="tamt">
           <span class="tk">To amount</span>
           <input class="tinput pos" id="toAmt" type="text" autocomplete="off" placeholder="0"
                  inputmode="${inputMode(accountCurrency(st.toAccountId))}" value="${money.groupRaw(st.toRaw, accountCurrency(st.toAccountId))}" aria-label="To amount">
           <span class="tc">${accountCurrency(st.toAccountId)}</span>
         </label>
       </div>`
    : `<div class="amtrow">
         <span class="asym ${color}" id="asym">${c.symbol}</span>
         <input class="abig num ${color}" id="amountIn" type="text" autocomplete="off" placeholder="0" data-autofocus
                inputmode="${inputMode(cur)}" value="${money.groupRaw(st.raw, cur)}" aria-label="Amount">
         <span class="acur" id="acur">${cur}</span>
       </div>`;

  const accountChips = isTr ? '' : `<div class="grp"><span class="k">Account</span>
      <div class="chips">
        ${S.accounts.map((a) => {
          const on = st.accountId === a.id;
          return `<button class="chip colored ${on ? 'on' : ''}" style="${on ? chipOn(accountColor(a.id)) : chipVars(accountColor(a.id))}" data-acct="${a.id}">${esc(a.name)} · ${a.currency}</button>`;
        }).join('')}
      </div>
    </div>`;

  const route = isTr
    ? `<div class="route">
         <button class="rbox" data-pick="from">
           <span class="rk">From</span>
           <span class="rn">${esc(accountName(st.fromAccountId))}</span>
           <span class="rc">${accountCurrency(st.fromAccountId)}</span>
         </button>
         <span class="rarrow">${icon('arrow')}</span>
         <button class="rbox" data-pick="to">
           <span class="rk">To</span>
           <span class="rn">${esc(accountName(st.toAccountId))}</span>
           <span class="rc">${accountCurrency(st.toAccountId)}</span>
         </button>
       </div>`
    : '';

  const catChips = isTr ? '' : `<div class="grp"><span class="k">Category</span>
      <div class="chips">
        ${S.categories.filter((x) => x.kind === st.type).map((x) => {
          const on = st.categoryId === x.id;
          return `<button class="chip colored ${on ? 'on' : ''}" style="${on ? chipOn(categoryColor(x.id)) : chipVars(categoryColor(x.id))}" data-cat="${x.id}">${esc(x.name)}</button>`;
        }).join('')}
      </div>
    </div>`;

  const lockSingle = !!(st.id && st.transferId);
  const lockTransfer = !!(st.id && !st.transferId);
  const noTransfer = S.accounts.length < 2;

  return `
  <div class="grab"></div>
  <div class="shead"><h2>${title}</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
  <div class="seg">
    <button data-type="expense" class="${st.type === 'expense' ? 'on' : ''}" ${lockSingle ? 'disabled' : ''}>Expense</button>
    <button data-type="income" class="${st.type === 'income' ? 'on' : ''}" ${lockSingle ? 'disabled' : ''}>Income</button>
    <button data-type="transfer" class="${st.type === 'transfer' ? 'on' : ''}" ${lockTransfer || noTransfer ? 'disabled' : ''}>Transfer</button>
  </div>
  ${route}
  ${amountBlock}
  ${accountChips}
  ${catChips}
  <div class="meta">
    ${isTr ? '' : `<div class="mrow"><span class="mlabel">Description</span><input type="text" id="descIn" value="${esc(st.description)}" placeholder="Optional" maxlength="120"></div>`}
    <div class="mrow mrowdate">
      <span class="mlabel">Date &amp; time</span>
      <span class="mval" id="dtLabel">${dtLabel(st.date, st.time)}</span>
      <input type="datetime-local" id="dtIn" value="${st.date}T${st.time}" aria-label="Date and time">
    </div>
  </div>
  <button class="btn primary" id="saveBtn" ${entryValid(st) ? '' : 'disabled'}>Save</button>
  ${st.id ? `<button class="btn ghost danger" id="delBtn">Delete ${isTr ? 'transfer' : 'entry'}</button>` : ''}`;
}

function openEntry(arg, initialType) {
  const st = (arg && typeof arg === 'object') ? arg : entryStateFrom(arg);
  if (initialType) st.type = initialType;
  currentEntry = st;

  const redraw = () => {
    const y = sheetEl.scrollTop;
    sheetEl.innerHTML = entryHTML(st);
    wire();
    sync();
    sheetEl.scrollTop = y;
  };

  /** The currency changed under the amount field: symbol, code, keyboard, text. */
  const applyCurrency = () => {
    const cur = activeCurrency(st);
    const c = money.CUR[cur] || money.CUR.CLP;
    const sym = $('#asym', sheetEl);
    if (sym) sym.textContent = c.symbol;
    const code = $('#acur', sheetEl);
    if (code) code.textContent = cur;
    const inp = $('#amountIn', sheetEl);
    if (inp) {
      inp.setAttribute('inputmode', c.exp > 0 ? 'decimal' : 'numeric');
      inp.value = money.groupRaw(st.raw, cur);
      fitAmount(inp);
    }
  };

  const sync = () => {
    const b = $('#saveBtn', sheetEl);
    if (b) b.disabled = !entryValid(st);
    const s = $('#asym', sheetEl);
    if (s) s.className = 'asym ' + (st.type === 'income' ? 'pos' : 'neg');
    const a = $('#amountIn', sheetEl);
    if (a) { a.className = 'abig num ' + (st.type === 'income' ? 'pos' : 'neg'); fitAmount(a); }
    const cc = $('#acur', sheetEl);
    if (cc) cc.textContent = activeCurrency(st);
  };

  const wire = () => {
    $$('[data-type]', sheetEl).forEach((b) => b.onclick = () => {
      const t = b.dataset.type;
      if (t === st.type) return;
      if (t === 'transfer') {
        st.fromRaw = st.raw;
        st.fromAccountId = st.accountId;
        st.toAccountId = (S.accounts.find((a) => a.id !== st.accountId) || {}).id;
        st.toTouched = false;
        st.toRaw = accountCurrency(st.fromAccountId) === accountCurrency(st.toAccountId) ? st.fromRaw : '';
        st.active = 'from';
      } else {
        st.raw = st.fromRaw;
      }
      st.type = t;
      redraw();
      const el = st.type === 'transfer' ? $('#fromAmt', sheetEl) : $('#amountIn', sheetEl);
      if (el) el.focus({ preventScroll: true });
    });

    const amountIn = $('#amountIn', sheetEl);
    if (amountIn) {
      amountIn.oninput = () => {
        st.raw = rawFromInput(amountIn.value, accountCurrency(st.accountId));
        amountIn.value = st.raw;
        fitAmount(amountIn);
        sync();
      };
      amountIn.onblur = () => {
        amountIn.value = money.groupRaw(st.raw, accountCurrency(st.accountId));
        fitAmount(amountIn);
      };
    }

    const fromAmt = $('#fromAmt', sheetEl);
    const toAmt = $('#toAmt', sheetEl);
    if (fromAmt) {
      fromAmt.oninput = () => {
        st.fromRaw = rawFromInput(fromAmt.value, accountCurrency(st.fromAccountId));
        fromAmt.value = st.fromRaw;
        if (!st.toTouched && accountCurrency(st.fromAccountId) === accountCurrency(st.toAccountId)) {
          st.toRaw = st.fromRaw;
          if (toAmt) toAmt.value = st.toRaw;
        }
        sync();
      };
      fromAmt.onblur = () => { fromAmt.value = money.groupRaw(st.fromRaw, accountCurrency(st.fromAccountId)); };
    }
    if (toAmt) {
      toAmt.oninput = () => {
        st.toTouched = true;
        st.toRaw = rawFromInput(toAmt.value, accountCurrency(st.toAccountId));
        toAmt.value = st.toRaw;
        sync();
      };
      toAmt.onblur = () => { toAmt.value = money.groupRaw(st.toRaw, accountCurrency(st.toAccountId)); };
    }

    $$('[data-acct]', sheetEl).forEach((b) => b.onclick = () => {
      const next = Number(b.dataset.acct);
      if (accountCurrency(next) !== accountCurrency(st.accountId)) st.raw = '';
      st.accountId = next;
      $$('[data-acct]', sheetEl).forEach((x) => {
        const id = Number(x.dataset.acct);
        paintChip(x, accountColor(id), id === st.accountId);
      });
      applyCurrency();
      sync();
    });

    $$('[data-cat]', sheetEl).forEach((b) => b.onclick = () => {
      st.categoryId = Number(b.dataset.cat);
      $$('[data-cat]', sheetEl).forEach((x) => {
        const id = Number(x.dataset.cat);
        paintChip(x, categoryColor(id), id === st.categoryId);
      });
      sync();
    });

    $$('[data-amt]', sheetEl).forEach((b) => b.onclick = () => { st.active = b.dataset.amt; redraw(); });

    $$('[data-pick]', sheetEl).forEach((b) => b.onclick = () => {      const which = b.dataset.pick;
      openAccountPicker(which === 'from' ? 'From account' : 'To account',
        which === 'from' ? st.fromAccountId : st.toAccountId,
        (id) => {
          if (which === 'from') st.fromAccountId = id; else st.toAccountId = id;
          const same = accountCurrency(st.fromAccountId) === accountCurrency(st.toAccountId);
          if (!same) { st.toRaw = ''; st.toTouched = false; } else if (!st.toTouched) st.toRaw = st.fromRaw;
          if (st.fromAccountId === st.toAccountId) st.toAccountId = (S.accounts.find((a) => a.id !== st.fromAccountId) || {}).id;
          redraw();
        });
    });

    const dtIn = $('#dtIn', sheetEl);
    if (dtIn) dtIn.onchange = () => {
      const v = dtIn.value || '';
      if (v.length >= 16) {
        st.date = v.slice(0, 10);
        st.time = v.slice(11, 16);
        const lbl = $('#dtLabel', sheetEl);
        if (lbl) lbl.textContent = dtLabel(st.date, st.time);
      }
    };
    const descIn = $('#descIn', sheetEl);
    if (descIn) descIn.oninput = () => { st.description = descIn.value; };

    const saveBtn = $('#saveBtn', sheetEl);
    if (saveBtn) saveBtn.onclick = async () => {
      if (!entryValid(st)) return;
      saveBtn.disabled = true;
      try {
        await saveEntry(st);
        closeSheet();
        await load();
        render();
        snack('Saved');
        persistStorage();
      } catch (err) {
        saveBtn.disabled = false;
        snack('Could not save: ' + (err && err.message ? err.message : err));
      }
    };

    const delBtn = $('#delBtn', sheetEl);
    if (delBtn) delBtn.onclick = async () => {
      const id = st.id;
      const isTr = st.type === 'transfer';
      const tid = st.transferId;
      closeSheet();
      await mutate(isTr ? 'Transfer deleted' : 'Entry deleted', async () => {
        if (isTr) {
          const legs = S.entries.filter((x) => x.transferId === tid).map((x) => x.id);
          await db.write('entries', (s) => { legs.forEach((x) => s.delete(x)); });
        } else {
          await db.write('entries', (s) => s.delete(id));
        }
      });
    };
  };

  openSheet(entryHTML(st));
  wire();
  sync();
  const first = st.type === 'transfer' ? $('#fromAmt', sheetEl) : $('#amountIn', sheetEl);
  if (first) {
    first.focus({ preventScroll: true });
    try { const n = first.value.length; first.setSelectionRange(n, n); } catch (_) { /* unsupported */ }
  }
}

async function saveEntry(st) {
  const dt = st.date + 'T' + st.time;
  if (st.type === 'transfer') {
    const fromMinor = money.rawToMinor(st.fromRaw, accountCurrency(st.fromAccountId));
    const toMinor = money.rawToMinor(st.toRaw, accountCurrency(st.toAccountId));
    if (st.fromLegId) {
      const fromLeg = S.entries.find((x) => x.id === st.fromLegId);
      const toLeg = S.entries.find((x) => x.id === st.toLegId);
      await db.write('entries', (s) => {
        s.put(Object.assign({}, fromLeg, { amountMinor: fromMinor, accountId: st.fromAccountId, dt }));
        s.put(Object.assign({}, toLeg, { amountMinor: toMinor, accountId: st.toAccountId, dt }));
      });
    } else {
      const tid = 'tr' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      await db.write('entries', (s) => {
        s.add({ type: 'expense', amountMinor: fromMinor, accountId: st.fromAccountId, categoryId: null, dt, description: '', transferId: tid });
        s.add({ type: 'income', amountMinor: toMinor, accountId: st.toAccountId, categoryId: null, dt, description: '', transferId: tid });
      });
    }
    return;
  }
  const amountMinor = money.rawToMinor(st.raw, accountCurrency(st.accountId));
  const record = {
    type: st.type,
    amountMinor,
    accountId: st.accountId,
    categoryId: st.categoryId,
    dt,
    description: st.description.trim(),
  };
  if (st.id) {
    const existing = S.entries.find((x) => x.id === st.id);
    await db.write('entries', (s) => s.put(Object.assign({}, existing, record)));
  } else {
    await db.write('entries', (s) => s.add(record));
  }
}

/* ============================== account picker ============================== */

function openAccountPicker(title, currentId, onPick) {
  openSheet(`
    <div class="grab"></div>
    <div class="shead"><h2>${esc(title)}</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
    <div class="card list" style="margin:0 -4px">
      ${S.accounts.map((a) => `<button class="lrow" data-pickid="${a.id}">
        <span>${esc(a.name)}<span class="balcur">${a.currency}</span></span>
        <span class="lv">${money.money(balanceOf(a), a.currency)}</span>
        ${a.id === currentId ? icon('check', 'chev') : ''}
      </button>`).join('')}
    </div>`);
  $$('[data-pickid]', sheetEl).forEach((b) => b.onclick = () => onPick(Number(b.dataset.pickid)));
  $('.xbtn', sheetEl).onclick = () => { if (currentEntry) openEntry(currentEntry); else closeSheet(); };
}

/* ============================== filters ============================== */

function openFilterAccounts() {
  const draw = () => {
    const n = S.entries.filter(matches).length;
    sheetEl.innerHTML = `
      <div class="grab"></div>
      <div class="shead"><h2>Accounts</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
      <p class="fine" style="margin:0 2px 12px">Show entries from these accounts only.</p>
      <div class="chips">
        ${S.accounts.map((a) => {
          const on = S.filter.accounts.has(a.id);
          return `<button class="chip colored ${on ? 'on' : ''}" style="${on ? chipOn(accountColor(a.id)) : chipVars(accountColor(a.id))}" data-fa="${a.id}">${esc(a.name)} · ${a.currency}</button>`;
        }).join('')}
      </div>
      <div class="btnrow">
        <button class="btn ghost" id="fClear">Clear</button>
        <button class="btn primary" id="fDone">Show ${n}</button>
      </div>`;
    $$('[data-fa]', sheetEl).forEach((b) => b.onclick = () => {
      const id = Number(b.dataset.fa);
      if (S.filter.accounts.has(id)) S.filter.accounts.delete(id); else S.filter.accounts.add(id);
      draw();
    });
    $('#fClear').onclick = () => { S.filter.accounts.clear(); draw(); };
    $('#fDone').onclick = () => { S.limit = 50; closeSheet(); render(); };
  };
  openSheet('');
  draw();
}

function openFilterCategories() {
  const draw = () => {
    const n = S.entries.filter(matches).length;
    const exp = S.categories.filter((c) => c.kind === 'expense');
    const inc = S.categories.filter((c) => c.kind === 'income');
    sheetEl.innerHTML = `
      <div class="grab"></div>
      <div class="shead"><h2>Categories</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
      <div class="k" style="margin-top:14px">Expense</div>
      <div class="chips" style="margin:10px 0 4px">
        ${exp.map((c) => {
          const on = S.filter.categories.has(c.id);
          return `<button class="chip colored ${on ? 'on' : ''}" style="${on ? chipOn(categoryColor(c.id)) : chipVars(categoryColor(c.id))}" data-fc="${c.id}">${esc(c.name)}</button>`;
        }).join('')}
      </div>
      <div class="k" style="margin-top:18px">Income</div>
      <div class="chips" style="margin:10px 0 4px">
        ${inc.map((c) => {
          const on = S.filter.categories.has(c.id);
          return `<button class="chip colored ${on ? 'on' : ''}" style="${on ? chipOn(categoryColor(c.id)) : chipVars(categoryColor(c.id))}" data-fc="${c.id}">${esc(c.name)}</button>`;
        }).join('')}
      </div>
      <div class="btnrow">
        <button class="btn ghost" id="fClear">Clear</button>
        <button class="btn primary" id="fDone">Show ${n}</button>
      </div>`;
    $$('[data-fc]', sheetEl).forEach((b) => b.onclick = () => {
      const id = Number(b.dataset.fc);
      if (S.filter.categories.has(id)) S.filter.categories.delete(id); else S.filter.categories.add(id);
      draw();
    });
    $('#fClear').onclick = () => { S.filter.categories.clear(); draw(); };
    $('#fDone').onclick = () => { S.limit = 50; closeSheet(); render(); };
  };
  openSheet('');
  draw();
}

/* ============================== category + account sheets ============================== */

function colorPicker(selected) {
  const custom = isHexColor(selected) && !CHIP_COLORS.includes(selected);
  return `<div class="grp" style="margin-top:18px"><span class="k">Colour</span>
    <div class="swatches">
      ${CHIP_COLORS.map((hex) => `<button class="swatch ${hex === selected ? 'on' : ''}" style="background:${hex}" data-color="${hex}" aria-label="Colour ${hex}"></button>`).join('')}
    </div>
    <label class="customrow">
      <span class="ctext">Custom colour${custom ? ' · ' + selected : ''}</span>
      <input type="color" class="colorinput" data-color-native value="${isHexColor(selected) ? selected : '#6b7f5e'}" aria-label="Custom colour">
    </label>
  </div>`;
}

/** Swatch grid + native picker → one setter. */
function wireColorPicker(getColor, setColor) {
  const mark = (hex) => {
    const preset = CHIP_COLORS.includes(hex);
    $$('[data-color]', sheetEl).forEach((x) => x.classList.toggle('on', x.dataset.color === hex));
    const native = $('[data-color-native]', sheetEl);
    if (native) native.value = isHexColor(hex) ? hex : '#6b7f5e';
    const row = $('.customrow', sheetEl);
    if (row) row.classList.toggle('on', !preset);
    const text = $('.ctext', sheetEl);
    if (text) text.textContent = preset ? 'Custom colour' : 'Custom colour · ' + hex;
  };
  $$('[data-color]', sheetEl).forEach((b) => {
    b.onclick = () => { setColor(b.dataset.color); mark(b.dataset.color); };
  });
  const native = $('[data-color-native]', sheetEl);
  if (native) native.oninput = () => { setColor(native.value); mark(native.value); };
  return mark;
}

function openCategory(id) {
  const c = categoryOf(id);
  if (!c) return;
  const original = c.name;
  const used = S.entries.filter((e) => e.categoryId === id).length;
  const others = S.categories.filter((x) => x.kind === c.kind && x.id !== id);

  openSheet(`
    <div class="grab"></div>
    <div class="shead"><h2>Category</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
    <div class="mrow"><span class="mlabel">Name</span><input id="catName" type="text" value="${esc(c.name)}" maxlength="40"></div>
    ${colorPicker(categoryColor(id))}
    <div class="mrow"><span class="mlabel">Entries</span><span class="mv">${used}</span></div>
    <button class="btn ghost" id="mergeBtn" ${others.length ? '' : 'disabled'}>Merge into another category</button>
    <button class="btn ghost danger" id="delCat">Delete category</button>
    <p class="fine">Merging moves every entry to the other category, then removes this one.</p>`);

  const nameInput = $('#catName', sheetEl);
  nameInput.oninput = () => { c.name = nameInput.value; };
  wireColorPicker(() => c.color, (hex) => { c.color = hex; });
  const commit = async () => {
    const name = String(c.name || '').trim();
    const clash = S.categories.some((x) => x.id !== id && x.kind === c.kind && x.name.toLowerCase() === name.toLowerCase());
    if (!name || clash) {
      c.name = original;
      snack(!name ? 'A category needs a name' : 'That name is already used');
      return;
    }
    await db.write('categories', (s) => s.put(Object.assign({}, categoryOf(id), { name, color: c.color })));
    closeSheet();
    await load();
    render();
  };
  $('.xbtn', sheetEl).onclick = commit;

  $('#mergeBtn', sheetEl).onclick = () => {
    openSheet(`
      <div class="grab"></div>
      <div class="shead"><h2>Merge into…</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
      <p class="fine" style="margin:0 2px 12px">${used} ${used === 1 ? 'entry moves' : 'entries move'} into the category you pick.</p>
      <div class="card list" style="margin:0 -4px">
        ${others.map((o) => `<button class="lrow" data-m="${o.id}">
          <span><span class="sw" style="background:${colorOf(o.id)};margin-right:8px"></span>${esc(o.name)}</span>
          <span class="lv">${S.entries.filter((e) => e.categoryId === o.id).length}</span>
        </button>`).join('')}
      </div>`);
    $('.xbtn', sheetEl).onclick = () => closeSheet();
    $$('[data-m]', sheetEl).forEach((b) => b.onclick = async () => {
      const target = Number(b.dataset.m);
      const targetName = categoryName(target);
      closeSheet();
      await mutate(`Merged into ${targetName}`, async () => {
        const used_ = S.entries.filter((e) => e.categoryId === id);
        await db.write(['entries', 'categories'], (s) => {
          used_.forEach((e) => s.entries.put(Object.assign({}, e, { categoryId: target })));
          s.categories.delete(id);
        });
      });
    });
  };

  $('#delCat', sheetEl).onclick = async () => {
    closeSheet();
    await mutate('Category deleted', async () => {
      const used_ = S.entries.filter((e) => e.categoryId === id);
      await db.write(['entries', 'categories'], (s) => {
        used_.forEach((e) => s.entries.put(Object.assign({}, e, { categoryId: null })));
        s.categories.delete(id);
      });
    });
  };
}

function openAccount(id) {
  if (!id) {
    const picked0 = randomChipColor(S.accounts.map((a) => a.color));
    openSheet(`
      <div class="grab"></div>
      <div class="shead"><h2>New account</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
      <div class="mrow"><span class="mlabel">Name</span><input id="acName" type="text" placeholder="Account name" maxlength="30"></div>
      <div class="mrow"><span class="mlabel">Currency</span>
        <select id="acCur" style="text-align:right;flex:1;font-size:16.5px;appearance:none">
          ${money.CURRENCIES.map((c) => `<option value="${c}">${c}</option>`).join('')}
        </select>
      </div>
      ${colorPicker(picked0)}
      <button class="btn primary" id="acSave" disabled>Add account</button>
      <p class="fine">Currency cannot be changed later.</p>`);
    const name = $('#acName', sheetEl);
    const save = $('#acSave', sheetEl);
    let picked = picked0;
    wireColorPicker(() => picked, (hex) => { picked = hex; });
    name.oninput = () => { save.disabled = !name.value.trim(); };
    save.onclick = async () => {
      const value = name.value.trim();
      if (S.accounts.some((a) => a.name.toLowerCase() === value.toLowerCase())) { snack('An account with that name exists'); return; }
      const pos = S.accounts.reduce((m, a) => Math.max(m, a.pos), -1) + 1;
      await db.write('accounts', (s) => s.add({ name: value, currency: $('#acCur', sheetEl).value, pos, color: picked }));
      closeSheet();
      await load();
      render();
      snack('Account added');
    };
    $$('[data-close], .xbtn', sheetEl).forEach((b) => b.onclick = () => { closeSheet(); render(); });
    return;
  }

  const a = accountOf(id);
  if (!a) return;
  const used = S.entries.filter((e) => e.accountId === id).length;
  const bal = balanceOf(a);
  openSheet(`
    <div class="grab"></div>
    <div class="shead"><h2>${esc(a.name)}</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
    <div class="mrow"><span class="mlabel">Name</span><input id="acName" type="text" value="${esc(a.name)}" maxlength="30"></div>
    ${colorPicker(accountColor(id))}
    <div class="mrow"><span class="mlabel">Currency</span><span class="mv">${a.currency}</span></div>
    <div class="mrow"><span class="mlabel">Entries</span><span class="mv">${used}</span></div>
    <div class="mrow"><span class="mlabel">Balance</span><span class="mv ${bal < 0 ? 'neg' : 'pos'}">${money.money(bal, a.currency)}</span></div>
    <button class="btn ghost danger" id="acDel" ${S.accounts.length < 2 || used ? 'disabled' : ''}>Delete account</button>
    <p class="fine">${used ? 'This account has entries, so it cannot be deleted.' : S.accounts.length < 2 ? 'You need at least one account.' : ''}</p>`);

  const nameInput = $('#acName', sheetEl);
  nameInput.oninput = () => { a.name = nameInput.value; };
  wireColorPicker(() => a.color, (hex) => { a.color = hex; });
  $('.xbtn', sheetEl).onclick = async () => {
    const name = String(a.name || '').trim();
    if (!name || S.accounts.some((x) => x.id !== id && x.name.toLowerCase() === name.toLowerCase())) {
      snack('That name is not available');
      await load();
      render();
      return;
    }
    await db.write('accounts', (s) => s.put(Object.assign({}, accountOf(id), { name, color: a.color })));
    closeSheet();
    await load();
    render();
  };

  const del = $('#acDel', sheetEl);
  if (del) del.onclick = async () => {
    closeSheet();
    await mutate('Account deleted', async () => {
      await db.write('accounts', (s) => s.delete(id));
      if (S.settings.defaultAccountId === id) {
        const next = S.accounts.find((x) => x.id !== id);
        await db.write('settings', (s) => s.put({ key: 'defaultAccountId', value: next ? next.id : null }));
      }
    });
  };
}

function openAddCategory() {
  const picked0 = randomChipColor(S.categories.map((c) => c.color));
  openSheet(`
    <div class="grab"></div>
    <div class="shead"><h2>New category</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
    <div class="mrow"><span class="mlabel">Name</span><input id="ncName" type="text" placeholder="Category name" maxlength="40"></div>
    <div class="mrow"><span class="mlabel">Type</span>
      <select id="ncKind" style="text-align:right;flex:1;font-size:16.5px;appearance:none">
        <option value="expense" ${S.catKind === 'expense' ? 'selected' : ''}>Expense</option>
        <option value="income" ${S.catKind === 'income' ? 'selected' : ''}>Income</option>
      </select>
    </div>
    ${colorPicker(picked0)}
    <button class="btn primary" id="ncSave" disabled>Add category</button>`);
  const name = $('#ncName', sheetEl);
  const save = $('#ncSave', sheetEl);
  let picked = picked0;
  wireColorPicker(() => picked, (hex) => { picked = hex; });
  name.oninput = () => { save.disabled = !name.value.trim(); };
  $$('[data-close], .xbtn', sheetEl).forEach((b) => b.onclick = () => { closeSheet(); render(); });
  save.onclick = async () => {
    const value = name.value.trim();
    const kind = $('#ncKind', sheetEl).value;
    if (S.categories.some((c) => c.kind === kind && c.name.toLowerCase() === value.toLowerCase())) {
      snack('That category already exists');
      return;
    }
    const pos = S.categories.filter((c) => c.kind === kind).reduce((m, c) => Math.max(m, c.pos), -1) + 1;
    await db.write('categories', (s) => s.add({ name: value, kind, pos, color: picked }));
    S.catKind = kind;
    closeSheet();
    await load();
    render();
    snack('Category added');
  };
}

/* ============================== drag to reorder ============================== */

function initSort(list, kind) {
  if (!list) return;
  let drag = null;

  list.addEventListener('pointerdown', (ev) => {
    const grip = ev.target.closest('.grip');
    if (!grip) return;
    const row = grip.closest('[data-id]');
    if (!row) return;
    ev.preventDefault();
    drag = { row, startY: ev.clientY, pid: ev.pointerId };
    row.classList.add('dragging');
    try { grip.setPointerCapture(ev.pointerId); } catch (_) { /* ignore */ }
  });

  list.addEventListener('pointermove', (ev) => {
    if (!drag || ev.pointerId !== drag.pid) return;
    drag.row.style.transform = 'translateY(' + (ev.clientY - drag.startY) + 'px)';
    const r = drag.row.getBoundingClientRect();
    const mid = r.top + r.height / 2;
    const sibs = Array.from(list.children).filter((x) => x !== drag.row && x.dataset.id);
    let ref = null;
    for (const s of sibs) {
      const sr = s.getBoundingClientRect();
      if (mid < sr.top + sr.height / 2) { ref = s; break; }
    }
    if (ref !== drag.row.nextElementSibling) {
      const before = drag.row.offsetTop;
      list.insertBefore(drag.row, ref);
      const after = drag.row.offsetTop;
      drag.startY += after - before;
      drag.row.style.transform = 'translateY(' + (ev.clientY - drag.startY) + 'px)';
    }
  });

  const end = async () => {
    if (!drag) return;
    drag.row.style.transform = '';
    drag.row.classList.remove('dragging');
    drag = null;
    const ids = Array.from(list.children).map((x) => Number(x.dataset.id));
    if (kind === 'account') {
      await db.write('accounts', (s) => { ids.forEach((id, i) => { const a = accountOf(id); if (a) s.put(Object.assign({}, a, { pos: i })); }); });
    } else {
      const all = ids.map((id) => categoryOf(id)).filter(Boolean);
      await db.write('categories', (s) => { all.forEach((c, i) => s.put(Object.assign({}, c, { pos: i }))); });
    }
    await load();
    render();
  };
  list.addEventListener('pointerup', end);
  list.addEventListener('pointercancel', end);
}

/* ============================== snack ============================== */

function snack(message, action, fn) {
  snackEl.hidden = false;
  snackEl.innerHTML = `<span>${esc(message)}</span>` + (action ? '<button class="sact">' + esc(action) + '</button>' : '');
  clearTimeout(snackTimer);
  snackTimer = setTimeout(() => { snackEl.hidden = true; }, action ? 6000 : 2400);
  const b = $('.sact', snackEl);
  if (b) b.onclick = () => { snackEl.hidden = true; clearTimeout(snackTimer); if (fn) fn(); };
}

/* ============================== data actions ============================== */

function persistStorage() {
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
}

function saveFile(name, data, mime) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function exportRows() {
  return S.entries.slice().reverse().map((e) => ({
    dt: e.dt,
    type: e.type === 'income' ? 'Income' : 'Expense',
    value: (e.type === 'income' ? 1 : -1) * money.fromMinor(e.amountMinor, currencyOf(e)),
    currency: currencyOf(e),
    category: e.transferId ? 'Transfer' : (categoryName(e.categoryId) || ''),
    account: accountName(e.accountId),
    description: e.transferId ? transferDescription(e) : e.description,
  }));
}

function transferDescription(e) {
  const other = S.entries.find((x) => x.transferId === e.transferId && x.id !== e.id);
  return (e.type === 'expense' ? 'To ' : 'From ') + (other ? accountName(other.accountId) : '');
}

const stamp = () => ymd(TODAY);

function exportCsv() {
  const rows = exportRows();
  if (!rows.length) { snack('There are no entries to export'); return; }
  const q = (v) => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
  const out = [['Date', 'Type', 'Amount', 'Currency', 'Category', 'Account', 'Description']];
  rows.forEach((r) => out.push([
    r.dt.replace('T', ' '),
    r.type,
    r.currency === 'CLP' ? r.value.toFixed(0) : r.value.toFixed(2),
    r.currency, r.category, r.account, r.description,
  ]));
  saveFile(`expenses-${stamp()}.csv`, '\uFEFF' + out.map((r) => r.map(q).join(',')).join('\r\n'), 'text/csv');
}

function exportXlsx() {
  const rows = exportRows();
  if (!rows.length) { snack('There are no entries to export'); return; }
  saveFile(`expenses-${stamp()}.xlsx`, buildXlsx(rows), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

async function doBackup() {
  const at = nowLocal();
  const data = backup.build({
    appVersion: APP_VERSION,
    now: () => at,
    entries: S.entries,
    accounts: S.accounts,
    categories: S.categories,
    settings: S.settings,
  });
  const name = `expenses-backup-${at.replace('T', '-').replace(':', '')}.json`;
  saveFile(name, JSON.stringify(data, null, 2), 'application/json');
  await setSetting('lastBackup', { at, entries: S.entries.length });
  render();
  snack('Backup saved');
}

function restoreProblem(title, items) {
  openSheet(`
    <div class="grab"></div>
    <div class="shead"><h2>${esc(title)}</h2><button class="xbtn" data-close aria-label="Close">${icon('close')}</button></div>
    <pre class="errlist">${esc(items.slice(0, 20).join('\n\n') + (items.length > 20 ? `\n\n…and ${items.length - 20} more` : ''))}</pre>
    <p class="fine">Nothing was changed.</p>
    <button class="btn primary" id="errClose">Close</button>`);
  $('#errClose', sheetEl).onclick = () => closeSheet();
  $('.xbtn', sheetEl).onclick = () => closeSheet();
}

async function importBackup(file) {
  let text;
  try { text = await file.text(); } catch (err) { restoreProblem('Could not read the file', [String(err)]); return; }
  if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
  let data;
  try { data = JSON.parse(text); } catch (err) {
    restoreProblem('This file is not valid JSON', [String(err && err.message ? err.message : err)]);
    return;
  }

  const kind = backup.detect(data);
  if (kind === 'v1') {
    const { errors, warnings } = backup.validateV1(data);
    if (errors.length) { restoreProblem('This old backup has problems', errors); return; }
    const migrated = backup.migrateV1(data);
    const ok = await confirmSheet({
      title: 'Import the old app’s backup?',
      body: `${migrated.entries.length} entries, ${migrated.accounts.length} accounts, ${migrated.categories.length} categories.<br><br>Everything currently on this device will be replaced. This cannot be undone.`,
      confirmLabel: 'Replace my data',
      danger: true,
    });
    if (!ok) return;
    await db.replaceAll(migrated);
    await setSetting('seeded', true);
    await load();
    render();
    snack(`Old backup imported: ${migrated.entries.length} entries`);
    return;
  }

  if (kind !== 'v2') { restoreProblem('Unknown file', ['This does not look like an Expense Tracker backup.']); return; }

  const { errors, warnings } = backup.validateV2(data);
  if (errors.length) { restoreProblem('This backup cannot be restored', errors); return; }

  const ok = await confirmSheet({
    title: 'Replace your data with this backup?',
    body: `${data.counts ? data.counts.entries : data.entries.length} entries, ${data.accounts.length} accounts, ${data.categories.length} categories.<br><br>Everything on this device will be replaced. This cannot be undone.`
      + (warnings.length ? `<br><br>${esc(warnings.slice(0, 3).join(' '))}` : ''),
    confirmLabel: 'Replace my data',
    danger: true,
  });
  if (!ok) return;

  await db.replaceAll({
    accounts: data.accounts,
    categories: data.categories,
    entries: data.entries,
    settings: (data.settings || []).filter((s) => s.key !== 'lastBackup'),
  });
  await setSetting('seeded', true);
  await load();
  render();
  snack(`Restored ${data.entries.length} entries`);
}

/* ============================== events ============================== */

function wire() {
  $('#tabs').addEventListener('click', (e) => {
    const b = e.target.closest('.tab');
    if (!b) return;
    S.view = b.dataset.tab;
    render();
    scroller.scrollTop = 0;
  });

  fab.addEventListener('click', () => openEntry(null));

  view.addEventListener('click', async (e) => {
    const t = e.target.closest('[data-act]');
    if (!t) return;
    const act = t.dataset.act;

    if (act === 'more') { S.limit += 50; render(); return; }
    if (act === 'filter-accounts') { openFilterAccounts(); return; }
    if (act === 'filter-categories') { openFilterCategories(); return; }
    if (act === 'clear-filters') { S.filter.accounts.clear(); S.filter.categories.clear(); S.limit = 50; render(); return; }
    if (act === 'open') { openEntry(Number(t.dataset.id)); return; }
    if (act === 'go') { S.view = t.dataset.view; render(); scroller.scrollTop = 0; return; }
    if (act === 'back') { S.view = 'settings'; render(); scroller.scrollTop = 0; return; }
    if (act === 'set-theme') {
      S.theme = t.dataset.id;
      applyTheme();
      await setSetting('theme', S.theme);
      render();
      return;
    }
    if (act === 'scheme') {
      S.scheme = t.dataset.scheme;
      applyTheme();
      await setSetting('scheme', S.scheme);
      render();
      return;
    }
    if (act === 'stat-mode') { S.statMode = t.dataset.mode; S.statAnchor = TODAY; render(); return; }
    if (act === 'stat-account') { S.statAccountId = Number(t.dataset.id); render(); return; }
    if (act === 'period-prev') { shiftPeriod(-1); render(); return; }
    if (act === 'period-next') { if (canGoNext()) { shiftPeriod(1); render(); } return; }
    if (act === 'category-kind') { S.catKind = t.dataset.kind; render(); return; }
    if (act === 'star-account') {
      await setSetting('defaultAccountId', Number(t.dataset.id));
      S.statAccountId = Number(t.dataset.id);
      render();
      return;
    }
    if (act === 'edit-category') { openCategory(Number(t.dataset.id)); return; }
    if (act === 'edit-account') { openAccount(Number(t.dataset.id)); return; }
    if (act === 'add-account') { openAccount(null); return; }
    if (act === 'add-category') { openAddCategory(); return; }
    if (act === 'export-csv') { exportCsv(); return; }
    if (act === 'export-xlsx') { exportXlsx(); return; }
    if (act === 'backup') { await doBackup(); return; }
    if (act === 'restore') { restoreInput.click(); return; }
  });

  backdrop.addEventListener('click', closeSheet);
  sheetEl.addEventListener('click', (e) => {
    if (e.target.closest('[data-close]') && !e.target.closest('#catName')) closeSheet();
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && app.classList.contains('sheetopen')) closeSheet();
  });
  restoreInput.addEventListener('change', async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = '';
    if (file) await importBackup(file);
  });
}

/* ============================== boot ============================== */

async function boot() {
  app = $('#app');
  scroller = $('#scroller');
  view = $('#view');
  fab = $('#fab');
  sheetEl = $('#sheet');
  backdrop = $('#backdrop');
  snackEl = $('#snack');
  restoreInput = $('#restoreFile');

  wire();

  try {
    await db.open();
    await seedIfNeeded();
    await load();
    applyTheme();
    render();
  } catch (err) {
    view.innerHTML = '<div class="empty">Storage is not available in this browser. Try opening the app outside private browsing.</div>';
    console.error(err);
  }

  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
}

boot();
