FinLedger — Full Project Package Guide
======================================

1. dist/ (EXACT Live AI Studio Preview Build)
   - Compiled production output of the React app shown in the AI Studio preview.
   - Deploy dist/ to any static host or run the full Node server (`npm run build && npm start`).

2. src/ + server.ts + package.json (Full Source Code)
   - Complete editable React/TypeScript frontend and Express backend.
   - Includes 3-level hierarchical Basket, DocumentBasketPanel, ExcelPreviewPane,
     AzyraSchemaBrowser (DetailSQL), DashboardAnalyticsCarousel, and AI Auto-Extract API.

3. FinLedger_Supabase_index.html & GITHUB_PAGES/index.html (Standalone Single-File HTML)
   - Separate self-contained single-file HTML version for direct browser use, Supabase, or GitHub Pages.
   - Includes 3-level Company -> Supplier -> Files Basket with drop modal, view size menu,
     Excel report export, inline CSV preview, 70/30 side preview, tabbed multi-case/multi-line
     Query Wizard, AI Auto-Extract toggle, 1,000 Scenario Matrix with dropdown schemas,
     and Azyra local SQL Server schema browser & header exporter.
   - Note: For the exact React codebase running in the live preview, use src/ + server.ts (or dist/).

4. supabase/migrations/ (ALL 5 SQL Migrations)
   - 20261208_username_auth_migration.sql
   - 20261209_workflow_rules_and_admin_enhancements.sql
   - 20261220_basket_and_short_ids.sql
   - 20261226_fix_schema_cache_and_200_scenarios.sql
   - 20261227_1000_scenarios_and_cases.sql
   Run them in order in Supabase SQL Editor.

5. public/assets/azyra_schema_index.json
   - Complete local SQL Server table & header index for DetailSQL extraction.

Security Note: .env files, private API keys, and service_role keys are excluded.
