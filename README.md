# Our Pursuit

A minimalist, ink-on-paper web app for tracking opportunities — scholarships,
fellowships, grants, conferences and more — built **entirely on Google Sheets +
Google Apps Script**. No servers, no build step, no database: the spreadsheet
*is* the database.

The app is a remote control for your sheet: every action reads from and writes
straight back to Google Sheets, and the existing `Code.gs` automation (emails,
AI briefs, calendar invites, reminders) keeps running alongside it.

---

## Features

**Overview**
- Serif/mono stat counters: open, due ≤ 7 days, applied, expired
- Ledger of per-person unapplied counts
- "Next up" agenda of imminent deadlines

**List**
- Every opportunity as a hairline row with countdown pill (solid = ≤ 3 days)
- Search + status / suitability / sort filters
- AI TL;DR line, **Notify** switch, *Record applied*, Details / Edit / Open

**Add & Edit**
- Underline-style forms with auto `EVT-###` IDs
- **Type** field is a live dropdown read from the sheet's own dropdown

**Record application**
- Schema-driven form: reads *every* column of the target year sheet
- **Strict 1-1 with the sheet** — what you see is what is written; blank stays
  blank; the only server-written value is `Event_Id`
- Sheet dropdowns render as dropdowns — including table **Edit column type**
  dropdowns (read via a copy-probe / Sheets API)
- **Task** = event picker (Eligible List events), pre-selected to the current event
- **Achieved Stage** = app-managed dropdown with **＋ New option** (options can be
  added from the app without touching the sheet)

**Automation (Code.gs)**
- Instant "new opportunity" email with `.ics` calendar attachment when **Notify?**
  is ticked
- AI enrichment via **Gemini** → brief stored on the `AI` tab, shown in the app
  and rendered as formatted HTML in emails
- Daily deadline reminders (7d / 3d / 1d) and a weekly Monday digest
- Self-healing: transient AI failures aren't cached; missing briefs backfill later

**Notify gate:** an unticked `Notify?` row is silent forever — no initial email,
no reminders, no digest. Ticking it later sends the initial email once and arms
the remaining countdown.

---

## Files

| File | Purpose |
|---|---|
| `Code.gs` | Automation: notifications, Gemini AI, `.ics`, reminders, digest, `EVT-###` IDs |
| `WebApp.gs` | Web-app backend: data access, tracker schema, record writer, choices |
| `Index.html` | Frontend — single-file app (ink minimalist UI, no frameworks) |
| `README.md` | This file |

---

## How it works

```
Google Sheet (the database)                     Apps Script web app
┌──────────────────────────┐                    ┌─────────────────────┐
│ Eligible List            │ ◄── read/write ──► │ WebApp.gs  (API)    │
│ AI  (Gemini briefs)      │                    │ Index.html (UI)     │
│ 2026_Id, 2026_Angel …    │                    └─────────────────────┘
└──────────────────────────┘
         ▲
         │ triggers (8 AM daily, Monday digest, onEdit)
┌────────┴─────────┐
│ Code.gs          │  emails · Gemini · .ics · reminders
└──────────────────┘
```

**Sheet layout**

| Tab | Structure |
|---|---|
| `Eligible List` | Headers row 1: `Event_Id, Name, Location, Type, Deadline, Suitability, Link, Notify?, Reminders sent?` |
| `AI` | Headers row 1: `Event_Id, fullSummary, shortTldr` |
| `<YEAR>_<Person>` (e.g. `2026_Id`) | **Headers row 2**, `Event_Id` in column B, data from row 3 — auto-created by the app on first save |

**AI text formatting:** Gemini outputs markdown (`• **Label:** …`). The app
renders it (`md()`), emails render it (`mdToHtml()`), the `.ics` description is
stripped to plain text. Sheet cells show raw `**` — spreadsheets can't render
markdown; that's the one surface that never will.

---

## Setup

Prerequisites: a Google account, the spreadsheet, and (optionally) a Gemini API key.

### 1. Create the script files

Open the spreadsheet → **Extensions → Apps Script**, then:

1. **＋ → Script** → name `WebApp` → paste `WebApp.gs` → Save
2. **＋ → HTML** → name exactly `Index` → paste `Index.html` → Save
3. Replace your existing `Code.gs` contents with `Code.gs` from this repo → Save

### 2. Gemini API key (optional but recommended)

Apps Script project → **Project Settings → Script Properties** →

```
GEMINI_API_KEY = <your key>
```

Without a key the app falls back to a basic auto-generated brief.

### 3. Configure `Code.gs`

```js
const CONFIG = {
  SHEETS: {
    ELIGIBLE: 'Eligible List',
    AI: 'AI',
    TRACKER_ID: '2026_Id',      // ← update each January
    TRACKER_ANGEL: '2026_Angel',
  },
  EMAILS: {
    Id: '…@gmail.com',          // ← recipients for suitability Id / Angel / Both
    Angel: '…@gmail.com',
  },
  REMINDER_DAYS: [7, 3, 1],
  GEMINI_MODEL: 'gemini-3.5-flash-lite',
  TIMEZONE: 'Africa/Lagos',
};
```

### 4. Deploy the web app

**Deploy → New deployment** → ⚙ → **Web app**

- **Execute as:** Me
- **Who has access:** Anyone
- Authorize when prompted (Google's “unsafe” wording is standard for your own
  unpublished app)
- Copy the URL — bookmark it, add to home screen, share with your partner

### 5. Install triggers

Open the sheet → **🔔 Event Alerts → Install / Reset Automated Triggers**:
instant Notify email · daily deadline check (8 AM) · weekly digest (Mondays 8 AM).

---

## Updating an existing install

1. Re-paste the changed file(s) → **Save**
2. **Deploy → Manage deployments → ✎ → Version: *New version* → Deploy**
   (the URL never changes; saving code alone does **not** update the live app)
3. Hard-refresh. Confirm the **version badge** next to the wordmark — no badge
   means you're still on the old build

**Test first:** *Deploy → Test deployments* gives a `/dev` URL that always runs
your latest saved code without touching the live link.

> **Note:** time-based triggers and the sheet menu run the *saved* code
> immediately — only web-app executions need the New version step.

---

## Project structure (mental model)

- **Client** — `Index.html` single file: tabs, modals, schema-driven record
  form, markdown renderer, ink design system (CSS variables at the top of `<style>`)
- **Server** — `WebApp.gs`: `webApp_*` functions called via `google.script.run`
- **Automation** — `Code.gs`: installable `onEdit` + daily/weekly triggers
- **Fonts** — Inter (UI), Instrument Serif (accents), IBM Plex Mono (numbers),
  loaded from Google Fonts

**Design tokens:** paper `#FAFAF9` · ink `#0A0A0A` · hairlines `#E8E7E3` ·
radius 2–3px · uppercase micro-labels with wide tracking.

---

## Before you make the repo public

- `CONFIG.EMAILS` contains **real email addresses** — swap them for
  placeholders if the repo will be public
- The Gemini key lives in Script Properties, **not** in the code — never commit it
- The spreadsheet itself is not embedded (the script is container-bound to it)

---

## License

Personal project — all rights reserved unless otherwise stated.
