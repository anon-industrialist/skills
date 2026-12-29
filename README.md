# Sharp Reps — 10–15 Minute Drills for Working Professionals

Most finance and strategy practice materials online are built for junior recruiting: static PDFs, recycled case studies, and textbook buyout templates you memorize once.

Once you're actually in the seat—focused on running deals, advising clients, or building a business—it's easy to lose the sharp, pen-and-paper fundamentals you spent years acquiring.

**Sharp Reps** is a growing collection of short, 10–15 minute generator-based drills designed for **working professionals** in private equity, investment banking, corporate development, and consulting to stay sharp daily or weekly.

---

## Included Skill: `paper-lbo`

A **VP/Principal-level paper LBO, cap table waterfall, and Investment Committee (IC) sparring trainer**.

### Why this is different from static PDFs & online case banks
- **A generator, not a PDF:** Synthesizes fresh, anonymized sub-sector buyouts with rotating structural DNA from 6 historical deal archetypes and 25 modular mechanics—so you never repeat the same stale template.
- **Built for working professionals:** Realistic structural friction (sale-leasebacks, unhedged floating-rate step-ups, TSM options, ratcheting MIPs, preferred equity, dividend recaps, equity cures, carve-out TSAs, 338(h)(10) step-ups, negative working capital, and QoE synergy shortfalls) rather than textbook 101 LBOs.
- **10-minute pen-and-paper solvable:** Clean mental-math anchors and zero circular cash-sweep interest loops—calibrated so you can finish returns, value creation bridge, and a 2-minute IC call (`Invest / Pass / Renegotiate`) with a pen and scratchpad.
- **Strict zero-spoiler discipline:** Your AI sparring partner presents only the crisp deal facts in chat. No intermediate math, no hints, no MOIC/IRR leaks until you submit your own answer and ask to be graded.
- **Deterministically verified Excel solution pack:** Every generated case emits a sealed, 5-tab, 100% live-formula `.xlsx` workbook (blue hardcoded inputs, black same-sheet formulas, green cross-sheet links), cross-checked in Python and recalculated via headless LibreOffice (`0` formula errors, `$0.00` reconciliation diff).

---

## Repository Structure

```text
.
├── README.md
├── LICENSE
├── .gitignore
├── requirements.txt
└── paper-lbo/
    ├── SKILL.md
    ├── references/
    │   ├── deal_precedents.md          # 6 historical buyout archetypes (IC tension engine)
    │   ├── mental_math_benchmarks.md   # Compounding tables, MOIC/IRR anchors, duration shortcuts
    │   └── vp_complexity_library.md    # 25 modular mechanics across 4 domains
    └── scripts/
        └── build_and_verify_xlsx.py    # Deterministic Python engine + 5-tab Excel builder & LibreOffice verifier
```

---

## Quick Start

### 1. Prerequisites
- Python 3.10+
- `openpyxl` (`pip install -r requirements.txt`)
- LibreOffice (`libreoffice-calc` on Linux, or LibreOffice on macOS/Windows) for headless formula recalculation & verification

```bash
pip install -r requirements.txt
# Ubuntu / Debian:
sudo apt-get install -y --no-install-recommends libreoffice-calc
```

### 2. Install as an Agent Skill
Copy the `paper-lbo/` directory into your agent's skills directory:
- **Antigravity / Gemini:** `~/.gemini/skills/paper-lbo/`
- **Claude Code / compatible tools:** `~/.claude/skills/paper-lbo/` (or your workspace `.skills/` folder)

Then invoke:
- `/paper-lbo` — default **`tricky`** mode (`10+2 min`, 2 interacting structural complications)
- `/paper-lbo warmup` — **`warmup`** mode (`7+2 min`, 1 clean structural wrinkle)

Work the case on paper, reply with:
1. **Returns:** Sponsor Net MOIC & IRR (plus Gross Deal MOIC where applicable)
2. **Value Creation Bridge:** `$M` & `%` attribution
3. **2-Min IC Verdict:** `Invest / Pass / Renegotiate`, earned vs. engineered quality, primary breakpoint, and one specific term-sheet fix

Only open the generated `Paper_LBO_Solution_<case_id>.xlsx` after you submit your answer and get grilled on IC.

### 3. Run the Excel Builder Standalone
If you already have a structured JSON deal spec matching the schema in [`paper-lbo/SKILL.md`](paper-lbo/SKILL.md):

```bash
python3 paper-lbo/scripts/build_and_verify_xlsx.py \
  --spec case_spec.json \
  --out Paper_LBO_Solution_example.xlsx
```

By default, stdout prints only a spoiler-free verification summary (formula count, error count, and `$0.00` reconciliation status).

---

## Workbook Tabs Generated per Case
1. **`Case_Prompt`** — Metadata, exact deal prompt, deliverable checklist, and sealed precedent DNA (post-mortem only)
2. **`Operating_and_Debt`** — Assumptions, annual P&L, cash flow, senior/PIK debt schedules, and discrete mid-hold events
3. **`Cap_Table_and_Returns`** — Sources & Uses, Exit EV, preferred/TSM/MIP waterfall, live `IRR` / `XIRR` & MOIC
4. **`Value_Creation_Bridge`** — Exact `$0.00`-reconciled bridge separating organic growth, multiple shift, M&A/SLB arbitrage, deleveraging, leakage, and dilution
5. **`IC_Evaluation_Notes`** — Verdict, earned vs. engineered split, verified downside sensitivities, term-sheet fix, and tailored mental-math shortcuts

---

## License

MIT — see [LICENSE](LICENSE).
