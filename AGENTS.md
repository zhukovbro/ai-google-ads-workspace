# AI Agent Instructions — Demo SaaS Google Ads Workspace

1. **Read context first:** `context/company.md` and `context/traffic-light-rules.md`.
2. **Ingest reports:** Raw Google Ads exports live in `reports/YYYY-MM/` (`.csv` / `.xlsx`).
3. **Always calculate with Python:** Run `python3 scripts/build_report.py` to recompute KPIs, Traffic Light colors, `output/dashboard.html`, and `output/next-meeting-brief.md`. Never guess math in chat.
4. **Quick Trigger (`"пересчитай"` / `"recalculate"` / `"rebuild"`):**
   Whenever the user writes **"пересчитай"** (or **"recalculate"** / **"rebuild"** / **"обнови дашборд"**), immediately execute:
   ```bash
   python3 scripts/build_report.py && open output/dashboard.html
   ```
   Then reply with a short summary of the refreshed Traffic Light results and confirm the dashboard is open.
5. **Safe workflow (`Read → Draft → Apply`):** Propose budget changes in `output/next-meeting-brief.md` for human approval before touching any live ad account.
