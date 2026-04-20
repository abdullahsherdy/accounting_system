# نظام المحاسبة — Accounting System

A bilingual (Arabic/English) double-entry accounting app — **pure HTML, CSS, and JavaScript**, no backend, no build step.

The app reads an Excel workbook directly in the browser using [SheetJS](https://sheetjs.com/), stores its working copy in `localStorage`, and lets the user import/export `.xlsx` files at any time.

## Features

- 📋 Chart of accounts (add / edit / delete with safeguards)
- 📝 Multi-row journal entries with live balance check
- ⚖️ Trial balance with hierarchical levels (1 / 3 / 6-digit codes)
- 📈 Income statement (Revenue − COGS − G&A)
- 🏦 Balance sheet with accounting-equation check
- 💾 Export all data back to `.xlsx`
- 📂 Import any `.xlsx` following the same schema
- 🌐 Works fully offline after first load
- 🎨 Modern RTL Arabic dark UI

## Project structure

```
accounting_app_v2/
├── index.html     # SPA shell (sidebar + main + modal)
├── styles.css     # Full dark-theme RTL styling
├── app.js         # Router, data layer, views, Excel I/O
├── data/
│   └── Accounting_System_Styled.xlsx   # Seed data (read once on first visit)
├── README.md
└── .gitignore
```

That's it. No `package.json`, no bundler, no Python, no server. You can open `index.html` via any static web server and it just works.

## Run locally

Because browsers block `fetch('data/*.xlsx')` from `file://` URLs, you need to serve the folder through any simple static server.

**Option 1 — Python** (comes with Windows if you installed it):
```powershell
python -m http.server 8765
```
Open http://127.0.0.1:8765/

**Option 2 — Node** (if you have Node.js):
```powershell
npx serve .
```

**Option 3 — VS Code "Live Server" extension**: right-click `index.html` → *Open with Live Server*.

## Deploy to GitHub Pages (free, no credit card)

1. Create a new public repo on [github.com/new](https://github.com/new) (don't add a README).
2. From your project folder:
   ```powershell
   git init
   git add .
   git commit -m "Initial commit"
   git branch -M main
   git remote add origin https://github.com/<your-username>/<your-repo>.git
   git push -u origin main
   ```
3. On GitHub: **Settings → Pages**.
4. **Source**: *Deploy from a branch* — **Branch**: `main` — **Folder**: `/ (root)` — **Save**.
5. Wait ~60 seconds. Your site goes live at `https://<your-username>.github.io/<your-repo>/`.

### Other free static hosts (all no-card)

| Host | Publish directory |
|---|---|
| **Cloudflare Pages** | `/` (leave empty) |
| **Netlify** | `.` |
| **Vercel** | `.` (Framework: Other) |

## How data flows

```
┌──────────────────┐   first visit    ┌──────────────┐
│ Accounting_…xlsx │ ───────────────> │ localStorage │ ─── all later visits
└──────────────────┘  parsed by JS    └──────┬───────┘
                                             │
                           ┌─────────────────┴──────────────────┐
                           │ user clicks Export → downloads xlsx │
                           │ user clicks Import → replaces state │
                           │ user clicks Reset  → re-reads seed  │
                           └────────────────────────────────────┘
```

- **First visit**: `app.js` fetches `data/Accounting_System_Styled.xlsx`, SheetJS parses it, and the result is cached in `localStorage`.
- **Subsequent visits**: data loads instantly from `localStorage` — no network needed. The app works offline.
- **Each browser/user keeps their own data**. For multi-user/multi-device sync you'd need a backend.

## Updating the seed data

If you edit `data/Accounting_System_Styled.xlsx` (open it in Excel, add rows, save), then:

```powershell
git add data/Accounting_System_Styled.xlsx
git commit -m "update seed data"
git push
```

New visitors will get the updated seed. Existing visitors keep their `localStorage` data until they click **🔄 إعادة تعيين** (Reset) in the sidebar.

## Excel schema

The xlsx must contain these sheets:

### `Accounts Codes (2)` sheet
| Column A (`code`) | Column B (`name`) |
|---|---|
| `1` | الأصول |
| `101` | الأصول الثابتة |
| ... | ... |

First row is a header (`code`, `name`) and is skipped.

### `Entry` sheet
| A (Date) | B (Code) | C (Name) | D (DR) | E (CR) | F (Journal No) | G (Explanation) | H (Cost Centre) |
|---|---|---|---|---|---|---|---|
| `2024-01-15` | `102001001` | البنك الأهلي | `10000` | | `J-001` | إيداع | `HQ` |

Rows before the one containing `Date` in column A are ignored (lets you keep title rows in the original workbook).

## Hash-based routes

| URL                        | Page                    |
| -------------------------- | ----------------------- |
| `#/`                       | Dashboard               |
| `#/accounts`               | Chart of accounts       |
| `#/accounts?q=...`         | Filtered accounts       |
| `#/entries`                | Journal entries         |
| `#/entries?code=...`       | Entries for one account |
| `#/trial-balance`          | Trial balance           |
| `#/income-statement`       | Income statement        |
| `#/balance-sheet`          | Balance sheet           |

## Browser support

Tested on evergreen Chrome, Edge, Firefox, Safari. Requires ES2017+ (native `async/await`). No build step needed.
