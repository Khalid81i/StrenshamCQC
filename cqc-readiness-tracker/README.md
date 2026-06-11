# CQC Readiness Tracker — Strensham Road Surgery

An interactive inspection-preparation tracker for GP practices, built with Streamlit and SQLite.
149 checks across the five CQC key questions (Safe, Effective, Caring, Responsive, Well-led),
plus an Evidence Pack list and Day Prep plan. **Every check includes a "How to meet it" action
plan** — what to put in place *and* how to prove it (sign-off sheets, minuted spot-checks, logs).

## Features
- ✅ Tick-off status on every check (Not started / In progress / Done / N/A) with auto date-stamping
- ✏️ Notes and a named owner on every check
- 📊 Live dashboard: readiness %, per-section charts, open-items queues, owner workload, pace-to-target
- 🔍 Filters and search; card view (full guidance) or table view (fast tick-off)
- 🎤 Mock interview question bank by staff role
- 💾 Excel snapshot export (styled workbook) and JSON backup/restore
- 🔒 Optional password protection via Streamlit secrets

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```
Progress is stored in `cqc_tracker.db` (SQLite), created automatically on first run.

## Deploy on Streamlit Community Cloud
1. Push this folder to a GitHub repository.
2. Go to https://share.streamlit.io → **New app** → pick the repo/branch → main file `app.py` → Deploy.
3. (Recommended) In the app's **Settings → Secrets**, add:
   ```toml
   APP_PASSWORD = "choose-a-password"
   ```

### Permanent shared storage (recommended): Supabase
With Supabase configured, all devices share one permanent database — nothing is lost
on reboot or redeploy. Setup (~5 minutes, free):

1. Create a project at https://supabase.com (region: London). Wait for it to provision.
2. **SQL Editor → New query** → paste the contents of `supabase_schema.sql` → **Run**.
3. **Project Settings → API**: copy the **Project URL** and the **anon / publishable key**.
4. In Streamlit Cloud: **Manage app → Settings → Secrets**, add:
   ```toml
   SUPABASE_URL = "https://YOUR-PROJECT.supabase.co"
   SUPABASE_KEY = "your-anon-or-publishable-key"
   APP_PASSWORD = "choose-a-password"
   ```
5. Reboot the app. The sidebar shows **🟢 Permanent shared storage** and the app seeds
   the 149 checks into Supabase automatically on first run.

Without these secrets the app falls back to temporary local SQLite (fine for trying it
out locally; wiped on each Streamlit Cloud redeploy).

## Structure
```
app.py             # Streamlit app (dashboard, sections, interviews, backup)
checklist_data.py  # The 149 checks + actions + interview questions (single source of truth)
export_excel.py    # Builds the styled Excel workbook (also runnable standalone)
requirements.txt
.streamlit/config.toml
```

No patient data is stored — the tracker holds practice-process information only.
