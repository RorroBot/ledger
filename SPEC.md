# Expense Tracker v2 — build spec

Approved 2026-12-06. Derived from `FEATURE-INVENTORY.md` (old app), the settled mockup
(`mockup.html`), and the decisions below.

## Constraints

- No build step, no dependencies, no network at runtime. Plain ES modules + CSS.
- Served over http(s) (ES modules + service worker require it). Four-file-forever property
  becomes "folder you can copy", not "single html file".
- Data never leaves the device. Export/backup are explicit user actions.
- English UI, `en-US` labels, CLP/USD/EUR formatting (`.`) vs USD/EUR (`,`).

## Decisions

| Topic | Decision |
|---|---|
| Amount storage | **Integer minor units** (`amountMinor`): CLP = pesos, USD/EUR = cents. No floats in storage or maths. |
| Stats scope | **Per account**, defaulting to the starred account. |
| Date-range filter | **Not in v1.** |
| Entry sheet footer | Save pinned as a sticky footer; content scrolls. |
| Identity | "Expenses" / "Expense Tracker", existing icons, `v2.0`. |
| Backup | New JSON with `schemaVersion: 2` and a counts block. |
| Opening balances | Real entries, not account fields. |
| Week numbers | ISO 8601, Monday start. |

## Data model (IndexedDB `expenses-v2`, version 1)

`accounts` — `{ id, name, currency, pos, color? }`
  - `currency` ∈ CLP | USD | EUR, immutable after creation.
  - `pos` orders accounts in pickers.
  - `color` is a `#rrggbb` hex from the account's colour picker (24 presets + custom); a new account gets a random unused preset.

`categories` — `{ id, name, kind, pos, color? }`
  - `kind` ∈ `expense` | `income`. Names unique per kind, case-insensitive.
  - `color` is a `#rrggbb` hex from the category's colour picker (24 presets + custom); a new category gets a random unused preset.

`entries` — `{ id, type, amountMinor, accountId, categoryId|null, dt, description, transferId? }`
  - `type` ∈ `expense` | `income`; always positive `amountMinor` (type carries the sign).
  - `dt` = local `YYYY-MM-DDTHH:MM` (no timezone — it is a wall-clock record).
  - `categoryId` null for transfer legs (they display as "Transfer").
  - Transfers: two entries sharing `transferId` (one expense, one income), with independent
    `amountMinor` so cross-currency transfers are exact.

`settings` — `{ key, value }`: `defaultAccountId`, `lastBackup`, `seeded`, `theme`, `scheme`.
  - `theme` is one of the twelve palette ids (default `paper`).
  - `scheme` is `auto` | `light` | `dark` (default `auto`, which follows the OS).

Indexes: `entries.dt`, `entries.accountId`. All entries are loaded into memory on boot
(200–5,000 is trivial); pagination is a render limit, not a query limit.

## Views

**Ledger** — newest first, grouped into one card per local day.
  - Day label: small uppercase section heading (`TODAY`, `FRI, DEC 4`), like the currency
    headings on Balances. No daily totals.
  - Each day is a card; rows inside it are separated by hairlines.
  - Row: description (or category name) + signed coloured amount on the first line, category
    and account chips on the second, currency code under the amount. Time is used for sorting
    only and is never shown.
  - Filters: Accounts and Categories pills, each with an icon and a caret, opening its own
    sheet; a global `Clear` chip appears in the toolbar when anything is filtered. Pills are
    bold only while selected.
  - 50 per page, `Showing N of M entries` + `Show N more`.
  - FAB opens the entry sheet.

**Stats** — Week / Month / Year segmented control (ISO weeks, Monday start), coloured account
  chip row (defaults to the starred account), period card with In/Out/Net, expense donut with a
  category legend, income bars. Transfers are never income or spending.

**Balances** — accounts grouped by currency with a per-currency total; sign-coloured.

**Settings** — Theme / Accounts / Categories / Data & backup, plus the version footer.
  - Theme: Auto / Light / Dark plus the twelve palettes; the choice is stored in settings.
  - Accounts: default star, colour swatches, inline edit sheet, drag reorder, delete blocked
    when entries exist.
  - Categories: colour swatches, rename, merge into another (moves entries, then removes the
    source), delete, drag reorder. Reserved names are not needed — transfers are not a category.
  - Data: Export to Excel, Export as CSV, Save a full backup, Restore from a backup.
    Restore accepts both the v2 format and a v1 (old app) backup, converting the latter.
    Old-format restores convert `amount` → `amountMinor`, category names → ids, and turn
    `account.opening` into an entry.

## Theming

Twelve muted palettes — Paper, Slate, Sand, Sage, Clay, Ink, Moss, Plum, Ocean, Copper, Rose,
Mist — each with a light and a dark variant, plus an Auto / Light / Dark mode switch. Money
colours (red/green) are fixed across palettes so an amount never fights its theme. Palettes are
applied as CSS variables on `<html>`; the choice is stored in settings and survives reload.
Cards are one component: hairline border plus a single soft shadow.

Categories and accounts each carry a colour: a 24-swatch grid of muted presets plus a native
colour picker for anything else. New items are assigned a random preset that is not already in
use; records without a colour fall back to a palette entry by id.

## Entry sheet

Order: type → amount → account → category → description → date & time → save.
  - Type selector is colour-coded (expense red, income green, transfer accent).
  - The amount is a plain text field driven by the system keyboard: `inputmode="numeric"` for
    CLP (no decimal key), `inputmode="decimal"` for USD/EUR. No custom keypad.
  - The amount is focused as soon as the sheet opens, so the keyboard comes up immediately,
    and again after a type or account change.
  - Digits are kept raw while typing and grouped on blur (`12.480`, `1,234.50`).
  - Changing to an account with a different currency clears the typed amount.
  - Transfers: From/To accounts above the two amount fields, each with its own currency
    keyboard; same-currency amounts mirror unless the To field was edited.
  - Date & time shows as right-aligned text (`Dec 6, 2026 · 21:38`) with a transparent native
    `datetime-local` on top — Safari ignores `text-align` on the native control.

## Money rules

- Parse/format only at the edges (`parseMinor`, `formatMinor`); everything between is integers.
- CLP: 0 decimals, `.` group separator. USD/EUR: 2 decimals, `,` group, `.` decimal.
- Display: `$1.234.567` (CLP), `$1,234.56` (USD), `€1,234.56` (EUR); signed `+`/`−` where relevant.
- Never sum across currencies.

## Backup format v2

```json
{
  "app": "expense-tracker",
  "schemaVersion": 2,
  "appVersion": "v2.0",
  "exported": "2026-12-06T04:17",
  "counts": { "entries": 0, "accounts": 0, "categories": 0 },
  "accounts": [], "categories": [], "entries": [],
  "settings": [{ "key": "defaultAccountId", "value": 1 }]
}
```

Restore is all-or-nothing in a single IndexedDB transaction, preceded by a validation pass and a
confirmation sheet showing what is in the file versus what is on the device.

## Failure modes

- No IndexedDB (private mode) → friendly message, app stays read-only-empty.
- Interrupted write → transaction aborts, memory reloads from disk.
- Restore of a malformed file → nothing is written; errors are listed.

## Test plan

- Unit-ish checks via headless Chrome: money parse/format round-trips, week math, backup round-trip,
  old-format migration.
- Interaction checks: add/edit/delete+undo, filters and scoped clears, merge, drag reorder,
  stats modes and currency switching, balances, persistence across reload.
- Manual: light/dark, 375 px and 430 px widths.

## Out of scope for v1

Date-range filter, sync, budgets, recurring entries, charts beyond the donut, i18n, import from CSV.
