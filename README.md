# نظام المحاسبة — Accounting System (Flask)

A bilingual (Arabic/English) web-based double-entry accounting system built with **Flask** that uses an Excel workbook (`Accounting_System_Styled.xlsx`) as its data store.

## Features

- Chart of Accounts (add / edit / delete) with hierarchical codes
- Journal Entries (multi-row compound entries, search by account)
- Trial Balance with automatic level grouping (1 / 3 / 6 digit codes)
- Income Statement (Revenue, COGS, G&A, Net Income)
- Balance Sheet with accounting-equation check
- RTL Arabic UI with a modern dark theme

## Tech Stack

- **Backend**: Flask 3
- **Data**: `pandas` + `openpyxl` over `Accounting_System_Styled.xlsx`
- **Server (prod)**: gunicorn
- **Frontend**: Jinja2 templates (no JS framework)

---

## Run locally

```bash
# 1) Create & activate a virtual environment (optional but recommended)
python -m venv venv
# Windows:
venv\Scripts\activate
# macOS/Linux:
source venv/bin/activate

# 2) Install dependencies
pip install -r requirements.txt

# 3) Run the app
python app.py
```

The app starts at **http://127.0.0.1:5050**.

Environment variables (optional — see `.env.example`):

- `PORT` — port to bind (default `5050`)
- `FLASK_DEBUG` — `1` to enable debug mode, `0` for production

---

## Deploy to free hosting

> **Important**: GitHub Pages only serves static sites and **cannot run this Flask app**. Use one of the Python-friendly platforms below. All of them have free tiers.

### Option A — Render (recommended, easiest)

1. Push this folder to a **GitHub** repository.
2. Go to [render.com](https://render.com) → **New → Web Service**.
3. Connect your GitHub repo.
4. Render auto-detects `render.yaml` in this repo. Confirm the defaults:
   - **Environment**: Python
   - **Build command**: `pip install -r requirements.txt`
   - **Start command**: `gunicorn app:app --bind 0.0.0.0:$PORT --workers 2 --timeout 120`
5. Click **Create Web Service**. First deploy takes ~2–3 minutes.
6. Your app will be live at `https://<your-service>.onrender.com`.

### Option B — Railway

1. Push to GitHub → [railway.app](https://railway.app) → **New Project → Deploy from GitHub**.
2. Railway reads `Procfile` automatically. No extra config needed.
3. Add a generated domain in **Settings → Networking → Generate Domain**.

### Option C — PythonAnywhere (always-free)

1. Sign up at [pythonanywhere.com](https://www.pythonanywhere.com).
2. **Web → Add a new web app → Manual configuration → Python 3.11**.
3. Upload the project files (or `git clone` in a Bash console).
4. In the virtualenv, run `pip install -r requirements.txt`.
5. Edit the WSGI config file to point to `app.app`:
   ```python
   import sys
   path = '/home/<your-user>/accounting_app_v2'
   if path not in sys.path:
       sys.path.insert(0, path)
   from app import app as application
   ```
6. Reload the web app. Done.

### Option D — Fly.io

```bash
fly launch          # pick Python, use existing Procfile
fly deploy
```

---

## ⚠️ Data persistence warning

This app stores everything in the local Excel file (`Accounting_System_Styled.xlsx`).

Free hosting tiers (Render free, Railway, Fly.io) use an **ephemeral filesystem** — any changes written to the Excel file at runtime will be **lost** when the instance restarts or redeploys. Good for demos, not for real accounting data.

For persistent data on a free tier, you have two options:

1. **PythonAnywhere** — its disk storage is persistent on the free plan.
2. **Migrate to a database** (SQLite on a persistent volume, or Postgres on Neon/Supabase/Render free DB). This requires a small refactor of the loader functions in `app.py`.

---

## Project structure

```
accounting_app_v2/
├── app.py                           # Flask app (routes, Excel I/O)
├── Accounting_System_Styled.xlsx    # Data store (accounts, entries, sheets)
├── templates/                       # Jinja2 templates
│   ├── base.html
│   ├── index.html
│   ├── accounts.html
│   ├── entries.html
│   ├── trial_balance.html
│   ├── income_statement.html
│   ├── balance_sheet.html
│   └── 404.html
├── static/                          # Static assets (empty placeholder)
├── requirements.txt                 # Python dependencies
├── Procfile                         # gunicorn start command (Railway/Heroku)
├── render.yaml                      # Render blueprint
├── runtime.txt                      # Python version pin
├── .env.example                     # Sample env vars
└── .gitignore
```

## Routes

| Route                | Description                           |
| -------------------- | ------------------------------------- |
| `/`                  | Dashboard — totals, net income, check |
| `/accounts`          | Chart of accounts (list + search)     |
| `/accounts/add`      | POST — add account (JSON)             |
| `/accounts/edit`     | POST — edit account (JSON)            |
| `/accounts/delete`   | POST — delete account (JSON)          |
| `/entries`           | Journal entries list                  |
| `/entries/add`       | POST — add multi-row entry (JSON)     |
| `/trial-balance`     | Trial balance report                  |
| `/income-statement`  | Income statement                      |
| `/balance-sheet`     | Balance sheet                         |
| `/api/accounts?q=`   | JSON account search (autocomplete)    |
| `/healthz`           | Health-check endpoint                 |
