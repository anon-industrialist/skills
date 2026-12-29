# VP Mental Math Benchmarks & Paper-LBO Cheat Sheet (Layer 3)

Use this reference both to **design clean 10-minute solvable cases** (selecting anchor rates/multipliers) and to **coach/grade VPs** on fast mental-math approximations.

---

## 1. Compounding Multipliers `(1 + g)^N`

| Annual Rate `g` | 2 Years | 3 Years | 4 Years | 5 Years | Quick Mental Math Anchor |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **5%** | `1.1025` (~1.10x) | `1.1576` (~1.16x) | `1.2155` (~1.22x) | `1.2763` (~1.28x) | 5 yrs ≈ `+28%` (just above `5×5% = 25%`) |
| **7%** | `1.1449` (~1.14x) | `1.2250` (~1.23x) | `1.3108` (~1.31x) | `1.4026` (~1.40x) | 5 yrs = **exact `1.40x`** (cleanest 5-yr anchor!) |
| **8%** | `1.1664` (~1.17x) | `1.2597` (~1.26x) | `1.3605` (~1.36x) | `1.4693` (~1.47x) | 3 yrs ≈ `1.26x`; 5 yrs ≈ `1.47x` |
| **10%** | `1.2100` (1.21x) | `1.3310` (1.33x) | `1.4641` (1.46x) | `1.6105` (1.61x) | Memorize cold: **1.10 / 1.21 / 1.33 / 1.46 / 1.61** |
| **12%** | `1.2544` (~1.25x) | `1.4049` (~1.40x) | `1.5735` (~1.57x) | `1.7623` (~1.76x) | 3 yrs = **exact `1.40x`**; 5 yrs ≈ `1.76x` |
| **15%** | `1.3225` (~1.32x) | `1.5209` (~1.52x) | `1.7490` (~1.75x) | `2.0114` (**2.01x**) | 5 yrs = **exact `2.0x`** (Rule of 72: 72/15 = 4.8 yrs) |
| **20%** | `1.4400` (1.44x) | `1.7280` (~1.73x) | `2.0736` (~2.07x) | `2.4883` (**2.49x**) | 5 yrs ≈ `2.5x` |

---

## 2. Cumulative Sum Factors (Growing Annuities for 3-Yr & 5-Yr Cumulative EBITDA)

When EBITDA starts at `E_0` (Year 0 / LTM) and grows at constant rate `g` in Years `1..N`, cumulative EBITDA across the hold is `E_0 × S(g, N)`:

| Annual Growth `g` | 3-Year Sum `S(g, 3)` | 5-Year Sum `S(g, 5)` | Fast Midpoint Approximation |
| :--- | :---: | :---: | :--- |
| **0%** | `3.00` | `5.00` | `N × E_0` |
| **5%** | `3.31` | `5.80` | `5 × Year_3 EBITDA` (`5 × 1.158 = 5.79` — spot on!) |
| **7%** | `3.44` | `6.15` | `5 × Year_3 EBITDA` (`5 × 1.225 = 6.13` — <0.4% error!) |
| **8%** | `3.51` | `6.34` | `5 × Year_3 EBITDA` (`5 × 1.260 = 6.30` — <0.6% error!) |
| **10%** | `3.64` | `6.72` | `5 × Year_3 EBITDA` (`5 × 1.331 = 6.66` — <1% error!) |
| **12%** | `3.77` | `7.12` | `5 × Year_3 EBITDA` (`5 × 1.405 = 7.02` — ~1.3% error) |
| **15%** | `3.99` (~4.00) | `7.75` | `3-yr = 4.0 × E_0`; `5-yr = 7.75 × E_0` |

> **VP Shortcut — The Midpoint Rule:** For any 5-year constant-growth series (`5%`–`12%`), `Cumulative 5-Yr EBITDA ≈ 5 × Year-3 EBITDA` (within ~1%). For a 3-year series, `Cumulative 3-Yr EBITDA ≈ 3 × Year-2 EBITDA`. Even faster when EBITDA steps by a fixed dollar amount (`+$5M/yr`): `Sum = N × Average(Y1, YN)`.

---

## 3. MOIC-to-IRR Lookup Table (Single Entry & Exit Cash Flow)

| Sponsor Net MOIC | 3-Year IRR | 4-Year IRR | 5-Year IRR | Mental Math Anchor |
| :---: | :---: | :---: | :---: | :--- |
| **1.25x** | `7.7%` | `5.7%` | `4.6%` | ~5% on 5-yr |
| **1.50x** | `14.5%` | `10.7%` | `8.4%` | ~14.5% (3-yr) / ~8.5% (5-yr) |
| **1.75x** | `20.5%` | `15.0%` | `11.8%` | **20% on 3-yr**, ~12% on 5-yr |
| **2.00x** | `26.0%` | `18.9%` | `14.9%` | **Rule of 72: 26% (3-yr) / 15% (5-yr)** |
| **2.25x** | `31.0%` | `22.5%` | `17.6%` | ~31% (3-yr) / ~17.5% (5-yr) |
| **2.50x** | `35.7%` | `25.7%` | `20.1%` | **Exact 20% on 5-yr!** |
| **2.75x** | `40.1%` | `28.8%` | `22.4%` | ~22.5% on 5-yr |
| **3.00x** | `44.2%` | `31.6%` | `24.6%` | **Rule of 115: ~25% on 5-yr!** |
| **3.50x** | `51.8%` | `36.8%` | `28.5%` | ~28.5% on 5-yr |
| **4.00x** | `58.7%` | `41.4%` | `32.0%` | Double twice: `2.0x` in 2.5 yrs ≈ `32%` |

### Linear Interpolation Rule (Between Anchors on 5-Year Holds)
- Between `1.5x` (`8.4%`) and `2.0x` (`14.9%`): every `0.10x` of MOIC ≈ **`+1.3%` IRR**.
- Between `2.0x` (`14.9%`) and `2.5x` (`20.1%`): every `0.10x` of MOIC ≈ **`+1.0%` IRR**.
- Between `2.5x` (`20.1%`) and `3.0x` (`24.6%`): every `0.10x` of MOIC ≈ **`+0.9%` IRR**.
- Between `3.0x` (`24.6%`) and `3.5x` (`28.5%`): every `0.10x` of MOIC ≈ **`+0.8%` IRR**.

---

## 4. Mid-Hold Cash Flow IRR Duration Adjustments (Dividend Recaps & Equity Cures)

When there is a mid-hold cash flow at Year `t_mid` (typically Year 2 on a 5-year hold), compute the **Dollar-Weighted Effective Duration (`D_eff`)**:

### A. Year-2 Dividend Recap (Cash Inflow `D_2` at Year 2, Exit Proceeds `E_5` at Year 5)
1. Compute total MOIC: `MOIC = (D_2 + E_5) / Eq_0`.
2. Compute weight of early cash flow: `w_2 = D_2 / (D_2 + E_5)`.
3. Effective duration: `D_eff ≈ 5 - 3 × w_2` (adjusted slightly shorter by `~0.1–0.2 yrs` when IRR > 25% due to compounding curvature).
4. Approximate IRR: `IRR ≈ MOIC^(1 / D_eff) - 1`.
   - **Quick Rule of Thumb (5-Year Hold, Y2 Recap):**
     - Recap returns `50%` of entry equity (say `0.5x` of `2.0x` total MOIC -> `w_2 = 25%`): `D_eff ≈ 4.1 yrs` -> IRR lifts by **`+300` to `+400 bps`** (e.g., `15%` -> `~18.5%`).
     - Recap returns `75%–100%` of entry equity (say `1.0x` of `2.2x` total MOIC -> `w_2 = 45%`): `D_eff ≈ 3.5 yrs` -> IRR lifts by **`+650` to `+850 bps`** (e.g., `17%` -> `~24.5%`).

### B. Year-2 Equity Cure (Cash Outflow `C_2` at Year 2, Exit Proceeds `E_5` at Year 5)
1. Total Sponsor Invested Capital: `Total_Inv = Eq_0 + C_2`, `MOIC = E_5 / Total_Inv`.
2. Weight of Year-2 capital: `w_cure = C_2 / Total_Inv` (this tranche is only invested for `3` years, not `5`!).
3. Effective duration: `D_eff ≈ 5 - 2 × w_cure`.
4. Approximate IRR: `IRR ≈ MOIC^(1 / D_eff) - 1`.
   - *Key VP Intuition:* An equity cure **hurts MOIC** (bigger denominator), while its **IRR is slightly higher than a pure 5-year MOIC-implied IRR** for the same MOIC because the cure dollars are deployed for only 3 years. Still, compared to the *no-cure* scenario, both MOIC and IRR drop materially!

### C. Direct 20%-Hurdle NPV Anchor Check (Fastest Exact Mid-Hold IRR Trick)
When testing whether a Year-2 dividend recap or Year-2 equity cure clears a `15%` or `20%` IC hurdle:
- At **`20%`**: `1.20^2 = 1.44`, `1.20^5 = 2.488` (`≈ 2.50` less `0.5%`). Discount `CF_2 / 1.44 + CF_5 / 2.49` and compare to `Entry Equity`. Every `+/- 3.3%` NPV gap vs. Entry Equity shifts IRR by `+/- 100 bps`!
- At **`15%`**: `1.15^2 = 1.32`, `1.15^5 = 2.01` (`≈ 2.00`!). Discount `CF_2 / 1.32 + CF_5 / 2.01` and compare to `Entry Equity`. Every `+/- 3.5%` NPV gap shifts IRR by `+/- 100 bps`!


---

## 5. Fast Waterfall & Bridge Shortcuts

### A. Value Creation Bridge (Exact Decomposition)
Let:
- `EBITDA_0`, `EBITDA_N` = Entry & Exit Valuation EBITDA
- `M_0`, `M_N` = Entry & Exit EV/EBITDA Multiples
- `EV_0 = M_0 × EBITDA_0`, `EV_N = M_N × EBITDA_N`
- `Gross_Eq_0`, `Gross_Eq_N` = Total Equity Value at Entry & Exit (before/after noting fees/dilution explicitly)

Standard institutional **3-pillar Value Creation Bridge** (reconciling `ΔTotal Equity = Exit_Eq - Entry_Eq` to `$0.00`):
1. **EBITDA Growth** = `(EBITDA_N - EBITDA_0) × M_0` *(or split into Organic + Bolt-On M&A)*
2. **Multiple Expansion / (Contraction)** = `(M_N - M_0) × EBITDA_N` *(note: multiplying by `EBITDA_N` captures the interaction term cleanly so `(1) + (2) = EV_N - EV_0` with zero residual!)*
3. **Deleveraging / Net Cash Generation** = `(Entry_Net_Debt - Exit_Net_Debt) + Mid_Hold_Dividends - Mid_Hold_Equity_Cures - Entry_Fees - Exit_Breakage_Fees` *(split explicitly into Operating FCF Paydown, Fees/Leakage, and Dilution when bridging to Sponsor Net Equity Value Created).*

> **Check:** `EBITDA Growth + Multiple Shift = ΔEV` identically (`$0.00` diff). And `ΔEV + Deleveraging/Cash Adjustments - Dilution/Rollover Share = ΔSponsor Net Equity` identically (`$0.00` diff).

### B. TSM Option & MIP Drag Quick Estimate
- If `10%` TSM options are struck at `1.0x` Entry Equity:
  - At `2.0x` Gross MOIC -> Options take `10% × 1.0x = 0.10x` -> Net MOIC = `1.90x`.
  - At `3.0x` Gross MOIC -> Options take `10% × 2.0x = 0.20x` -> Net MOIC = `2.80x`.
- General formula: **`Net MOIC = 1.0x + (1 - Option%) × (Gross MOIC - 1.0x)`** (when no entry fees/pref).
- With a **2-tier ratcheting MIP** (`10%` from `1.0x`–`2.0x`, `20%` above `2.0x`):
  - At `2.5x` Gross MOIC: Tier 1 = `10% × 1.0x = 0.10x`; Tier 2 = `20% × 0.5x = 0.10x`; Total MIP = `0.20x` -> Net MOIC = `2.30x`.

### C. Section 338(h)(10) Annual Tax Shield Quick Math
- Step-up amortizable basis = `Purchase Price - Tax Basis` (amortized straight-line over 15 years).
- Annual cash tax shield = `(Step-Up / 15) × Tax_Rate`.
- Quick rule: `$300M` step-up -> `$20M/yr` amortization × `25%` tax rate = **`+$5M/yr`** cash flow (`+$25M` cumulative over 5 years).
