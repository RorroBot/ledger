// Backup format, validation, and the one-time migration from the old app.

import { CURRENCIES, isCurrency, toMinor } from './money.js';

export const SCHEMA_VERSION = 2;

const DT_RE = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})$/;
export function validDT(s) {
  const m = DT_RE.exec(typeof s === 'string' ? s : '');
  if (!m) return false;
  const [, y, mo, d, h, mi] = m.map(Number);
  return mo >= 1 && mo <= 12 && h <= 23 && mi <= 59 && d >= 1 && d <= new Date(y, mo, 0).getDate();
}

export function build(state) {
  return {
    app: 'expense-tracker',
    schemaVersion: SCHEMA_VERSION,
    appVersion: state.appVersion,
    exported: state.now(),
    counts: {
      entries: state.entries.length,
      accounts: state.accounts.length,
      categories: state.categories.length,
    },
    accounts: state.accounts,
    categories: state.categories,
    entries: state.entries,
    settings: Object.entries(state.settings).map(([key, value]) => ({ key, value })),
  };
}

export function detect(data) {
  if (!data || typeof data !== 'object') return 'unknown';
  if (Array.isArray(data.entries) || data.schemaVersion === SCHEMA_VERSION) return 'v2';
  if (Array.isArray(data.transactions)) return 'v1';
  return 'unknown';
}

const isObj = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
const show = (v) => (v === undefined ? 'missing' : JSON.stringify(v));

/* ------------------------------------------------------------------ v2 */

export function validateV2(data) {
  const errors = [];
  const warnings = [];

  if (!isObj(data)) return { errors: ['The file does not contain a JSON object.'], warnings };
  if (data.app !== 'expense-tracker') errors.push(`"app" should be "expense-tracker" (found ${show(data.app)}).`);
  if (data.schemaVersion !== SCHEMA_VERSION) errors.push(`"schemaVersion" should be ${SCHEMA_VERSION} (found ${show(data.schemaVersion)}).`);

  const need = (key) => {
    if (Array.isArray(data[key])) return true;
    errors.push(`"${key}" is ${data[key] === undefined ? 'missing' : 'not a list'}.`);
    return false;
  };
  const okAcc = need('accounts');
  const okCat = need('categories');
  const okEnt = need('entries');

  const accIds = new Set();
  if (okAcc) {
    if (!data.accounts.length) errors.push('"accounts" is empty — the app needs at least one.');
    data.accounts.forEach((a, i) => {
      const at = `accounts[${i}]`;
      if (!isObj(a)) { errors.push(`${at} must be an object.`); return; }
      if (!Number.isInteger(a.id) || a.id < 1) errors.push(`${at}: "id" must be a whole number from 1.`);
      else if (accIds.has(a.id)) errors.push(`${at}: id ${a.id} is used twice.`);
      else accIds.add(a.id);
      if (typeof a.name !== 'string' || !a.name.trim()) errors.push(`${at}: "name" must be text.`);
      if (!isCurrency(a.currency)) errors.push(`${at}: "currency" must be one of ${CURRENCIES.join(', ')}.`);
      if (!Number.isFinite(a.pos)) errors.push(`${at}: "pos" must be a number.`);
    });
  }

  const catIds = new Set();
  if (okCat) {
    data.categories.forEach((c, i) => {
      const at = `categories[${i}]`;
      if (!isObj(c)) { errors.push(`${at} must be an object.`); return; }
      if (!Number.isInteger(c.id) || c.id < 1) errors.push(`${at}: "id" must be a whole number from 1.`);
      else if (catIds.has(c.id)) errors.push(`${at}: id ${c.id} is used twice.`);
      else catIds.add(c.id);
      if (typeof c.name !== 'string' || !c.name.trim()) errors.push(`${at}: "name" must be text.`);
      if (c.kind !== 'expense' && c.kind !== 'income') errors.push(`${at}: "kind" must be "expense" or "income".`);
      if (!Number.isFinite(c.pos)) errors.push(`${at}: "pos" must be a number.`);
    });
  }

  if (okEnt) {
    const ids = new Set();
    const transfers = new Map();
    data.entries.forEach((e, i) => {
      const at = `entries[${i}]`;
      if (!isObj(e)) { errors.push(`${at} must be an object.`); return; }
      if (!Number.isInteger(e.id) || e.id < 1) errors.push(`${at}: "id" must be a whole number from 1.`);
      else if (ids.has(e.id)) errors.push(`${at}: id ${e.id} is used twice.`);
      else ids.add(e.id);
      if (e.type !== 'expense' && e.type !== 'income') errors.push(`${at}: "type" must be "expense" or "income".`);
      if (!Number.isInteger(e.amountMinor) || e.amountMinor <= 0) errors.push(`${at}: "amountMinor" must be a whole number above 0.`);
      if (!validDT(e.dt)) errors.push(`${at}: "dt" must look like 2026-12-06T18:30.`);
      if (!Number.isInteger(e.accountId)) errors.push(`${at}: "accountId" must be a whole number.`);
      else if (okAcc && !accIds.has(e.accountId)) errors.push(`${at}: account ${e.accountId} does not exist in this file.`);
      if (e.categoryId !== null && !Number.isInteger(e.categoryId)) errors.push(`${at}: "categoryId" must be a whole number or null.`);
      else if (e.categoryId !== null && okCat && !catIds.has(e.categoryId)) errors.push(`${at}: category ${e.categoryId} does not exist in this file.`);
      if (e.description !== undefined && typeof e.description !== 'string') errors.push(`${at}: "description" must be text.`);
      if (e.transferId !== undefined) {
        if (typeof e.transferId !== 'string' || !e.transferId) errors.push(`${at}: "transferId" must be text.`);
        else {
          if (!transfers.has(e.transferId)) transfers.set(e.transferId, []);
          transfers.get(e.transferId).push(e.type);
        }
      }
    });
    transfers.forEach((types, id) => {
      if (types.length !== 2 || !types.includes('expense') || !types.includes('income')) {
        warnings.push(`Transfer ${id} has ${types.length} leg(s) instead of one expense + one income.`);
      }
    });
  }

  if (data.settings !== undefined && !Array.isArray(data.settings)) errors.push('"settings" must be a list.');

  return { errors, warnings };
}

/* ------------------------------------------------------------------ v1 */

export function validateV1(data) {
  const errors = [];
  const warnings = [];
  if (!isObj(data)) return { errors: ['The file does not contain a JSON object.'], warnings };
  if (data.app !== 'expense-tracker') errors.push('This does not look like an Expense Tracker backup ("app" is not "expense-tracker").');
  if (!Array.isArray(data.accounts)) errors.push('"accounts" is missing.');
  if (!Array.isArray(data.transactions)) errors.push('"transactions" is missing.');
  if (!Array.isArray(data.cats) && !Array.isArray(data.categories)) errors.push('"cats" (categories) is missing.');

  if (Array.isArray(data.accounts)) {
    if (!data.accounts.length) errors.push('"accounts" is empty.');
    data.accounts.forEach((a, i) => {
      if (!isObj(a)) { errors.push(`accounts[${i}] must be an object.`); return; }
      if (!Number.isInteger(a.id)) errors.push(`accounts[${i}]: "id" must be a whole number.`);
      if (typeof a.name !== 'string' || !a.name.trim()) errors.push(`accounts[${i}]: "name" must be text.`);
      if (!isCurrency(a.currency)) errors.push(`accounts[${i}]: "currency" must be CLP, USD or EUR.`);
    });
  }

  if (Array.isArray(data.transactions)) {
    data.transactions.forEach((t, i) => {
      if (!isObj(t)) { errors.push(`transactions[${i}] must be an object.`); return; }
      if (t.type !== 'expense' && t.type !== 'income') errors.push(`transactions[${i}]: "type" must be "expense" or "income".`);
      if (typeof t.amount !== 'number' || !Number.isFinite(t.amount) || t.amount <= 0) errors.push(`transactions[${i}]: "amount" must be a number above 0.`);
      if (!validDT(t.date)) errors.push(`transactions[${i}]: "date" must look like 2026-10-29T07:37.`);
      if (!Number.isInteger(t.accountId)) errors.push(`transactions[${i}]: "accountId" must be a whole number.`);
    });
  }

  if (!Array.isArray(data.cats) && Array.isArray(data.categories)) {
    warnings.push('This backup predates split categories — its one list will be split into expense and income.');
  }
  return { errors, warnings };
}

/* -------------------------------------------------------------- migrate */

const RESERVED = new Set(['transfer', 'opening balance']);

/**
 * Old backup → v2 dataset. Amounts become minor units, category names become ids,
 * and account opening balances become entries.
 */
export function migrateV1(data) {
  const warnings = [];
  const accounts = [];
  const categories = [];
  const entries = [];
  const byName = new Map(); // "kind|name" → id
  let nextCatId = 1;
  let nextEntryId = 1;

  const currencyOf = (accountId) => (accounts.find((a) => a.id === accountId) || { currency: 'CLP' }).currency;

  // accounts (opening balances are emitted as entries below)
  data.accounts.forEach((a, i) => {
    accounts.push({
      id: Number.isInteger(a.id) ? a.id : i + 1,
      name: a.name.trim(),
      currency: isCurrency(a.currency) ? a.currency : 'CLP',
      pos: Number.isFinite(a.pos) ? a.pos : i,
    });
  });

  const addCategory = (name, kind, pos) => {
    const clean = String(name).trim();
    if (!clean || RESERVED.has(clean.toLowerCase())) return null;
    const key = kind + '|' + clean.toLowerCase();
    if (byName.has(key)) return byName.get(key);
    const id = nextCatId++;
    categories.push({ id, name: clean, kind, pos: pos ?? categories.filter((c) => c.kind === kind).length });
    byName.set(key, id);
    return id;
  };

  const oldCats = Array.isArray(data.cats) ? data.cats : [];
  if (oldCats.length) {
    oldCats.forEach((c, i) => addCategory(c.name, c.kind === 'income' ? 'income' : 'expense', c.pos ?? i));
  } else if (Array.isArray(data.categories)) {
    data.categories.forEach((c, i) => {
      const name = c && c.name;
      if (!name) return;
      addCategory(name, String(name).toLowerCase() === 'salary' ? 'income' : 'expense', i);
    });
  }

  const push = (e) => { entries.push(Object.assign({ id: nextEntryId++ }, e)); };

  // opening balances become entries, dated before that account's first entry
  accounts.forEach((a) => {
    const old = data.accounts.find((x) => x.id === a.id);
    const opening = old && Number(old.opening);
    if (!opening) return;
    const own = data.transactions.filter((t) => t.accountId === a.id).map((t) => t.date).sort();
    const dt = own.length ? own[0].slice(0, 16) : new Date().toISOString().slice(0, 16);
    push({
      type: opening > 0 ? 'income' : 'expense',
      amountMinor: toMinor(Math.abs(opening), a.currency),
      accountId: a.id,
      categoryId: null,
      dt,
      description: 'Opening balance',
    });
  });

  data.transactions.forEach((t) => {
    const cur = currencyOf(t.accountId);
    let categoryId = null;
    if (!t.transferId && typeof t.category === 'string' && t.category.trim()) {
      categoryId = addCategory(t.category, t.type === 'income' ? 'income' : 'expense');
    }
    const entry = {
      type: t.type,
      amountMinor: toMinor(t.amount, cur),
      accountId: t.accountId,
      categoryId,
      dt: String(t.date).slice(0, 16),
      description: typeof t.description === 'string' ? t.description : (typeof t.notes === 'string' ? t.notes : ''),
    };
    if (typeof t.transferId === 'string' && t.transferId) entry.transferId = t.transferId;
    push(entry);
  });

  const oldSettings = Object.fromEntries((data.settings || []).map((s) => [s.key, s.value]));
  const defaultAccountId = accounts.some((a) => a.id === oldSettings.defaultAcct)
    ? oldSettings.defaultAcct
    : accounts[0].id;

  if (!entries.length) warnings.push('This backup contains no entries.');

  return {
    accounts,
    categories,
    entries,
    settings: [
      { key: 'defaultAccountId', value: defaultAccountId },
      { key: 'seeded', value: true },
    ],
    warnings,
  };
}
