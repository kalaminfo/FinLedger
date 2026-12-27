# FinLedger – Complete Master Prompt, Architecture & Deployment Guide

> **Bundle Contents**
> - `GITHUB_PAGES/index.html` — Ready-to-upload standalone app for GitHub Pages (connected to Supabase)
> - `FinLedger_Supabase_index.html` — Identical root copy of the standalone Supabase + GitHub Pages HTML
> - `FINLEDGER_MASTER_PROMPT_AND_SETUP.md` — This full master specification prompt, setup guide & QA checklist
> - `finledger_database.sql` — Base idempotent Supabase PostgreSQL schema & RLS setup
> - `supabase/config.toml` — Edge Function gateway configuration (`verify_jwt = false` for publishable key compatibility)
> - `supabase/migrations/` — Ordered SQL migrations (`20261208`, `20261209`, `20261220`, `20261226_fix_schema_cache_and_200_scenarios.sql`, and **`20261227_1000_scenarios_and_cases.sql`** — 1,000 scenarios / 1,000 unique concerns + `case_index`, `line_index`, `follow_up_target` columns + `NOTIFY pgrst, 'reload schema';`)
> - `supabase/functions/` — Edge Functions (`username-login`, `admin-users`)
> - `public/assets/azyra_schema_index.json` + attached reference CSV/VBA files — Full local Azyra SQL Server catalog (438 tables, 12,466 headers)
> - **2026-12-27 Release Highlights**: Basket Level 3 **30% sticky side preview** (no scroll), **compact tabbed multi-case / multi-line wizard** (each file = 1 Case tab; each Case supports multiple Job N° / Type Charge lines + Step 1 Problem Identification + Step 2 Follow-Up Responsible), **Gemini AI Invoice Extraction toggle** (`POST /api/ai/extract-invoice`, model `gemini-helium`, server-side only, with Ignore/Revert backup), **1,000 Scenario Matrix rules with 1,000 distinct Concerns** (paginated 50 rows/page), **all-dropdown Field Schemas & Exigible Rules Dictionary** with complete `Visible To` admin menu (groups + real user accounts), and **Basket-only file loading** in New Query / New Request / Draft.
> - `src/`, `server.ts`, `package.json`, `vite.config.ts`, `tsconfig.json`, `index.html`, `metadata.json`, `.env.example` — Full React + TypeScript + Express project source

---

## 1. Master Prompt (Full Specification)

Build **FinLedger**, a full-stack Finance & Accounts Payable Query, Draft & Request Management application with both a live React + Express app and a standalone single-file HTML export connected to Supabase and hosted on GitHub Pages.

### Core Workflow & Basket Rules
1. **Document Basket First (No Single-File Upload)**:
   - Collect multiple PDF, Excel (`.xlsx`, `.xls`, `.csv`), Word, or image files inside a shared **Document Basket** on the Dashboard.
   - Do **not** show standalone "New Query", "New Draft", or "New Request" creation buttons until **1 or more files** are selected in the Basket.
   - When files are selected in the Basket, show the **Create Query / Create Draft / Create Request** header action with selected file count (e.g., `Create Query from Basket (3 selected files)`) and a live count of required fields still remaining without scrolling.
   - Display an inline **multi-file PDF/document viewer** directly below the Basket selection with **Previous / Next** navigation across all selected files.
   - Once files are identified and assigned to a Query, Draft, or Request, **automatically remove them from the active Basket**.
   - If an **Admin** deletes a Query, Draft, or Request, **restore its attached files back to the active Basket**.

### Short IDs & Dynamic Scenario Matrix
2. **Short & Concise Ticket IDs**: Use format **`AAMMJJ0001`** (e.g. `2612250001`, `2612250002`).
3. **Unified Dynamic Scenario Matrix (Admin)**:
   - Display field schemas, field types (`text`, `number`, `date`, `select`, etc.), visibility rules, and mandatory (`exigible`) rules **all in one unified table** across **New Query**, **New Draft**, and **New Request** and each Concern.
   - Only show the **Concern** options authorized in the Admin matrix.
   - Selecting a Concern dynamically reveals only the authorized/required fields to fill and save, plus a **Lines (number of rows)** selector right after Concern.
   - **Team** is **optional**; **Responsible** remains **required**.
4. **Company → Supplier Relation**:
   - When creating a Supplier, selecting a **Company** from the list is mandatory.
   - In New Query and New Draft forms, selecting a Company filters the **Supplier** list to only suppliers linked to that Company.
   - Provide an **Alphabetical (A–Z) filter** on the Supplier Name picker to locate suppliers fast.
5. **Status Rules & Admin Status Table**:
   - Changing a ticket or invoice status requires a **Comment (minimum 25 characters)**.
   - When setting status to **Drafted**, **Ref AZ** is mandatory before saving.
   - Show all required fields per status inside the Admin Status Rules table.

### Ticket Dossier & Per-File Status Control
6. **Floating Ticket Dossier**:
   - Clicking any ticket opens a **floating overlay dossier** (no full-page navigation loss).
   - Inside the dossier, include a **Per-File Status Matrix** supporting:
     - Checkbox per attached invoice/file + **Select All**
     - Inline status dropdown per file
     - **Bulk Action Bar** to apply a new Status (+ mandatory Ref AZ if Drafted, + Comment min 25 chars) to one or multiple selected files at once
   - Tickets with multiple PDFs track status **per file**, allowing users to filter to **Outstanding** items only even after one invoice in the ticket is resolved.
   - Searching by **invoice number** returns the exact invoice status and ticket details.
   - Provide **Edit** and **Delete** controls (Delete strictly restricted to Admin).

### Strict No-Duplicate Validation & Data Import / Export
7. **No Duplicates Allowed**:
   - Block duplicate **Invoice Numbers (`N° Invoice`) for the same Supplier**, duplicate **Suppliers**, duplicate **Companies**, duplicate **Teams (`Code Azyra`)**, and duplicate master records during both form entry and file/table imports.
   - **Import Data** accepts the same format exported by the app (CSV/JSON/ZIP), **ignores existing records**, imports only new valid rows, and displays a clear **Import Journal** summarizing `added`, `ignored`, and `rejected` counts with duplicate reasons.
   - Admin authorization required for table import/export and record deletion.

### Navigation, Dashboard, Analytics & PDF / ZIP Exports
8. **Compact Complete-Page Layout & Rock-Solid Fixed Header**:
   - Keep the **top header fixed** while scrolling on every screen, with a quick return to Dashboard and a **dropdown view switcher** menu.
   - Automatically **reset the Active View filter box** and clear active search state whenever the user runs a search or changes views.
   - Organize the **Dashboard** into compact tabs (`Ticket Queue`, `Document Basket`, `Analytical Filter`, `Modules`) so each control fits cleanly without excessive vertical scrolling.
   - **Analytical Breakdown · Quick Filter** uses a clean dropdown selector.
9. **Separate Executive Analytics & Category Statistics Screen**:
   - Dedicated **`Executive Analytics`** view featuring interactive charts, diagrams, KPI summaries, and swipeable category statistics across Companies, Suppliers, Statuses, Concerns, Teams, and Aging.
   - Clicking any chart segment jumps to the Dashboard **Ticket Queue** filtered to that segment.
10. **Admin 500-Row Duration Report**:
    - Dedicated Admin-only report tracking query duration and project milestone dates across up to 500 rows.
11. **Merged PDF Dossiers & Full ZIP Exports**:
    - Downloading a Query/Draft/Request PDF merges the **Register Detail PDF + all related attached PDFs stacked one below another** in a single PDF file.
    - Admin **Export All PDFs (ZIP)** names every file using `Supplier - Company - ID Query - Amount - Type Query`.
    - One-click **Export All Files & Tables (ZIP)** bundles all tables (JSON/CSV), uploaded PDFs/basket files, and merged dossiers.

---

## 2. Supabase Setup (Run in Exact Order)

- **Supabase Project URL**: `https://hulhbbvtnvolihqadljh.supabase.co`
- **Client Publishable Key** (safe for browser): `sb_publishable_9sz3yftd8xbkrr4NhJj3yQ_B0CTgSvr`
- **Security Note**: Never place a `service_role` key inside `index.html`, GitHub Pages, or any client-side file. Only store `service_role` inside Supabase Edge Function secrets.

### Step A: Run SQL Scripts in Supabase SQL Editor
Execute these files **in order** (all scripts are idempotent and non-destructive):
1. `finledger_database.sql`
2. `supabase/migrations/20261208_username_auth_migration.sql`
3. `supabase/migrations/20261209_workflow_rules_and_admin_enhancements.sql`
4. `supabase/migrations/20261220_basket_and_short_ids.sql`

### Step B: Deploy Edge Functions
Using the Supabase CLI (or Supabase Dashboard → Edge Functions):
```bash
supabase functions deploy username-login --no-verify-jwt
supabase functions deploy admin-users --no-verify-jwt
```
*(Matching gateway configuration is included in `supabase/config.toml`.)*

---

## 3. GitHub Pages Deployment

1. Open your GitHub repository: `kalaminfo/my-project` (`https://kalaminfo.github.io/my-project/`).
2. Upload **`GITHUB_PAGES/index.html`** (or rename `FinLedger_Supabase_index.html` to `index.html`) to the root of your publishing branch (e.g. `main`).
3. Commit and push — GitHub Pages automatically serves the updated standalone app connected directly to Supabase.

---

## 4. Quick QA Testing Checklist

- [ ] **Fixed Header & Filter Reset**: Scroll down any page — header stays fixed at top. Switch views via dropdown — active filter box clears automatically.
- [ ] **Basket Workflow**: Drag 2–3 PDF/Excel files into Dashboard → Basket tab. Verify no "New Query / Draft / Request" button appears until at least 1 file is selected. Select 2 files → verify inline viewer shows Previous/Next and header shows remaining required fields.
- [ ] **Short IDs & Optional Team**: Create a Query from Basket → verify ID matches `AAMMJJ0001`. Leave **Team** blank and fill **Responsible** → save succeeds. Files disappear from Basket.
- [ ] **Company → Supplier + A–Z Filter**: Select a Company → Supplier dropdown shows only linked suppliers. Use A–Z filter buttons to narrow fast.
- [ ] **Per-File Status Matrix**: Click a multi-file ticket → floating dossier opens. Select 1 file → set status to `Drafted` → verify **Ref AZ** and **Comment (≥ 25 chars)** are required. Apply status and confirm other files remain `Outstanding`.
- [ ] **Strict No-Duplicate Import**: Export a table or full data ZIP, then re-import the exact same file. Verify duplicates are ignored/rejected with reasons in the Import Journal and zero duplicate rows are created.
- [ ] **Admin Delete Restores Basket**: As Admin, delete a ticket → verify its attached file(s) reappear in the Document Basket.
- [ ] **Executive Analytics**: Open `Executive Analytics` from header dropdown → verify charts render on their own screen; click a bar/segment to filter Ticket Queue.
- [ ] **Merged PDF & ZIP Export**: Download a ticket dossier PDF → confirm register detail page + attached PDFs stacked vertically. Download Export ZIP as Admin → confirm file naming and tables included.
