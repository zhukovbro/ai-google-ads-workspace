# Demo SaaS — Simple Local AI Google Ads Workspace

A minimal, easy-to-follow local workspace for managing **Google Ads** reports with an AI agent (Cursor, Claude Code, Antigravity, or VS Code) using a **Plan-vs-Fact Traffic Light** system (🟢 Scale / 🟡 Fix / 🔴 Cut).

> All data in this repository (**Demo SaaS**, `demo-saas.example`) is 100% synthetic for educational and YouTube demo purposes.

---

## Folder Structure (Just 4 Folders)

```text
.
├── .cursorrules                     # Cursor rules + 1-word "пересчитай" / "recalculate" shortcut
├── AGENTS.md                        # Short instructions for any AI agent
├── context/
│   ├── company.md                   # Company profile, unit economics & plan targets
│   └── traffic-light-rules.md       # Green / Yellow / Red rules
├── reports/
│   ├── 2026-10/oct-2026-campaigns.csv
│   └── 2026-11/nov-2026-campaigns.csv (+ .xlsx)
├── incoming/
│   └── 2026-12/dec-2026-campaigns.csv (+ .xlsx)  # Drag into reports/ to demo live recalculation!
├── scripts/
│   └── build_report.py              # Auto-detects latest reports/YYYY-MM -> dashboard + brief
└── output/
    ├── dashboard.html               # Clean 1-screen visual dashboard (open in browser)
    └── next-meeting-brief.md        # 1-page plan for your next marketing sync
```

---

## Quickstart (2 Commands — or 1 Word in AI Chat)

```bash
# 1. Recalculate all metrics, Traffic Light colors, dashboard & meeting brief
python3 scripts/build_report.py

# 2. Open the visual dashboard in your browser (works offline)
open output/dashboard.html
```

Or simply type **`recalculate`** / **`пересчитай`** in Cursor (configured in `.cursorrules` and `AGENTS.md`) — the agent will run both commands and open the updated dashboard automatically.

---

## How to Use With Your Own Company

1. **Fill in your business & unit economics** in [`context/company.md`](./context/company.md) (Budget, AOV, Gross Margin, LTV, Target CAC, Target ROAS).
2. **Adjust Traffic Light thresholds** (optional) in [`context/traffic-light-rules.md`](./context/traffic-light-rules.md) and `PLAN` inside [`scripts/build_report.py`](./scripts/build_report.py).
3. **Drop your Google Ads export** into `reports/YYYY-MM/` as a CSV with these columns:
   `Campaign, Cost, Clicks, Sign-ups, Purchases, Revenue, Status`
4. **Run `python3 scripts/build_report.py`** and open `output/dashboard.html` + `output/next-meeting-brief.md`.

---

## Useful Prompts for Your AI Agent

- **Onboard your company:**
  > *"Update `context/company.md` and `scripts/build_report.py` for my SaaS: monthly budget $20,000, AOV $150, target CAC $100, target ROAS 130%."*
- **Analyze a new report:**
  > *"I dropped a new CSV into `reports/2026-12/`. Run `python3 scripts/build_report.py` and summarize what changed in 3 bullets."*
- **Prepare for a meeting:**
  > *"Read `output/next-meeting-brief.md` and write a 5-line Slack update for the team: what to scale, what to fix, and what to pause."*
