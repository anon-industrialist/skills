# VP-Level Paper LBO Complexity Library (Layer 1)

Use this modular catalog to inject institutional-grade deal mechanics into `warmup` (1 clean complication) and `tricky` (2 interacting complications) cases. Every mechanic below is pre-engineered for **<= 10-minute pen-and-paper solvability**: zero circular cash-sweep interest loops, clean anchor numbers, and explicit commercial tension for the 2-minute IC call.

> **Golden Rule of Cash Interest (Anti-Circularity):**
> Unless a case explicitly specifies a discrete mid-hold debt event (e.g., Year-2 dividend recap, Year-2 bolt-on financing, or Year-2 floating-rate step-up), **annual cash interest is fixed on opening (Year-0) senior debt** OR steps cleanly on the single discrete Year-2 balance change. Never make Year-$t$ cash interest depend on Year-$(t-1)$ swept cash balances unless debt is explicitly bullet/non-prepayable or swept only at exit. When a cash sweep reduces principal annually, explicitly state **"cash interest is fixed on opening senior debt (or fixed annually at $X)"** or **"debt is prepayable only via exit sweep / cash accumulates at 0%"**—OR use a **clean bullet / capped-sweep structure** so a VP can sum cumulative FCF in 60 seconds without a 5-year iterative debt schedule.

---

## Domain A: Cap Table & Waterfall Traps

### A1. Treasury Stock Method (TSM) Options with Entry Hurdle
- **Mechanic:** Management receives an option pool of `X%` of fully diluted common equity (e.g., 10% of FD shares) struck at entry equity value (or at a 1.0x / 1.5x hurdle). Under TSM, option holders only dilute equity value **above** the strike/hurdle.
- **Paper Math Formula:**
  - `Option Proceeds = Option % × max(0, Exit Common Equity - Strike Value)`
  - Equivalently, if Sponsor + Rollover own 100% of Entry Common (`E0`) and options are `p%` FD struck at `E0`: `Dilution $ = p% × max(0, Exit Common - E0)`.
- **IC Tension:** Headline Gross Deal MOIC looks strong (e.g., 2.4x), but TSM dilution strips ~10% of upside, pulling Sponsor Net MOIC below the 2.0x–2.2x IC hurdle.
- **Best Pairings:** B5 (QoE synergy shortfall), C1 (PIK mezz), D5 (multiple contraction).

### A2. Performance-Ratcheting Management Incentive Plan (MIP)
- **Mechanic:** Tiered upside sharing: e.g., `10%` of equity value created above `1.0x` up to `2.0x` (or `2.5x`) Gross Equity, stepping up to `20%` of all upside **above** the ratchet threshold (`2.0x` or `2.5x` Entry Equity).
- **Paper Math Formula:**
  - Tier 1 pool = `r1 × max(0, min(Exit_Eq, Ratchet_Cap) - Hurdle_1)`
  - Tier 2 pool = `r2 × max(0, Exit_Eq - Ratchet_Cap)`
- **IC Tension:** Creates a nonlinear drag on upside cases—sponsor bears 100% of downside below 1.0x, shares 10% in the base case, and gives away 20% of the "home run" tail.
- **Best Pairings:** D1 (Year-2 dividend recap—does the recap count toward the MIP MOIC hurdle?), D2 (bolt-on roll-up).

### A3. Management Rollover Equity
- **Mechanic:** Selling founders roll `20%`–`30%` of total entry equity (pari passu with sponsor common, or subordinated to sponsor preferred).
- **Paper Math Check:** Sponsor writes a smaller check (`Sponsor_Eq = Total_Eq - Rollover`), so **Entry Total Equity** and **Sponsor Equity** diverge. If rollover is pari passu, Sponsor % = `Sponsor_Eq / Total_Eq`. If Sponsor takes preferred and Rollover takes common only, preferred accretion shifts exit ownership meaningfully in downside/base cases.
- **IC Tension:** Rollover lowers sponsor check size and aligns management, *except* when rollover is paired with a rich rollover valuation or generous MIP ratchet.
- **Best Pairings:** A4 (Participating vs. Non-Participating Pref), A6 (Year-2 Earnout).

### A4. Participating vs. Non-Participating Sponsor Preferred Equity
- **Mechanic:** Sponsor invests via Preferred Equity accruing an `8%` or `10%` annual PIK dividend (simple or clean compounding).
  - **Participating Pref:** Sponsor receives `Pref Principal + Accrued PIK` **first**, AND still keeps its pro-rata `%` of remaining common proceeds (double-dipping alongside management rollover).
  - **Non-Participating Pref:** Sponsor takes `max(Pref Principal + Accrued PIK, Pro-Rata Common Share)` (converts to common when deal succeeds).
- **Paper Math Tip:** Use simple `10%/yr` accrued pref (e.g., `1.5x` over 5 years) or `10%` compounded (`1.33x` in 3 yrs / `1.61x` in 5 yrs) and state explicitly whether PIK pref is simple or compounded.
- **IC Tension:** Protects sponsor downside in stagnant/flat-multiple deals, creating a sharp divergence between **Sponsor Net MOIC** and **Management Rollover MOIC** (alignment break risk in Year 3–4 if management feels underwater).
- **Best Pairings:** A3 (Management Rollover), D5 (Multiple Contraction).

### A5. Seller Note / Vendor Loan Note (VLN) with PIK Coupon
- **Mechanic:** Seller finances `1.0x`–`1.5x` EBITDA at close via a subordinated seller note accruing `8%` or `10%` PIK interest (zero cash interest burden during hold, compounds to exit debt payoff).
- **Paper Math Tip:** `Exit VLN = Initial_VLN × (1 + r)^N` (use clean anchor factors: 10% for 3 yrs = `1.33x`, 10% for 5 yrs = `1.61x`; 8% for 5 yrs = `1.47x`).
- **IC Tension:** Artificially boosts cash flow during the hold (making leverage look comfortable), while silently compounding a balloon claim ahead of equity at exit.
- **Best Pairings:** C2 (Bullet senior debt), D2 (Bolt-on M&A).

### A6. Staggered Year-2 EBITDA Earnout
- **Mechanic:** Contingent deferred purchase price paid in cash at the end of Year 2 if Year-2 EBITDA hits a defined target (e.g., `$X M` paid if Y2 EBITDA >= `$Y M`, funded out of accumulated cash or revolver/cash reduction).
- **Paper Math Check:** Verify whether Year-2 EBITDA clears the hurdle! If triggered, deduct earnout payment from Year-2 cash (reducing net debt paydown) without adding to Year-0 sponsor equity check (though it increases effective entry EV/multiple).
- **IC Tension:** Earnouts are supposed to de-risk entry multiple, but a poorly designed Year-2 EBITDA cliff creates perverse incentives (management under-invests in CapEx/R&D in Years 1–2 to hit the earnout, hurting Year 3–5 growth).
- **Best Pairings:** B5 (QoE add-backs), B7 (Growth CapEx > D&A).

### A7. Upfront Transaction & Financing Fees
- **Mechanic:** Sponsor pays `2%`–`3%` of Enterprise Value (or a clean round dollar figure like `$15M` or `$20M`) in M&A advisory, diligence, and debt financing fees at close, funded 100% by Sponsor Equity.
- **Paper Math Check:** `Entry Sponsor Equity = Purchase EV - Debt + Fees - Rollover`. Note that fees do NOT create exit value—they permanently inflate entry equity basis and drag MOIC/IRR from Day 1.
- **IC Tension:** In high-leverage deals (60%–70% debt), `$20M` of fees on `$100M` of equity is a **20% instant equity tax** (`2.2x` Gross Deal MOIC drops to `1.83x` Net MOIC!).
- **Best Pairings:** D1 (Early exit / recap), D5 (Multiple contraction).

---

## Domain B: Cash Flow & Accounting Traps

### B1. Working Capital Peg True-Up at Close
- **Mechanic:** Delivered Net Working Capital (NWC) at close is below (or above) the normalized peg by `$X M` (e.g., `$15M` shortfall). Seller either reduces purchase price (benefiting buyer) OR—the VP trap—the business requires an **immediate Day-1 working capital cash injection** on top of Purchase EV because the peg was poorly negotiated / seasonal trough wasn't protected.
- **Paper Math Check:** Clearly state whether the `$X M` shortfall is a **Day-1 Cash Injection funded by Sponsor Equity** (increases Uses at close) or a **Purchase Price Reduction** (decreases Uses).
- **IC Tension:** Exposes sloppy SPA drafting or seasonality traps; permanently lowers equity returns if unrecovered at exit.
- **Best Pairings:** B3 (Negative working capital dynamics), A7 (Upfront fees).

### B2. Trapped / Minimum Operating Cash
- **Mechanic:** Company must retain `$X M` of minimum operating cash (e.g., regulatory reserve, retail store register float, customer escrow) that **cannot** be used to pay down debt and **cannot** be distributed at exit (or is delivered back to the next buyer as part of cash-free/debt-free peg, meaning zero exit equity credit!).
- **Paper Math Check:** Explicitly state whether minimum cash is:
  1. **Funded at close & trapped forever** (cannot sweep debt, zero credit in exit Net Debt -> reduces exit equity by `$X M`), OR
  2. **Simply non-sweepable** (sits on balance sheet at 0% interest, still counts as unrestricted cash at exit -> reduces cash interest savings only if debt was prepayable).
- **IC Tension:** Distinguishing *cash on balance sheet* from *distributable cash* is a classic senior PE diligence catch.
- **Best Pairings:** C2 (Bullet debt), D3 (Sale-leaseback).

### B3. Negative Working Capital Dynamics (Deferred Revenue / Float)
- **Mechanic:** Customers pay upfront (SaaS annual subscriptions, retail gift cards, insurance brokerage float). `NWC = -10%` or `-20%` of Revenue.
  - When revenue **grows**, change in NWC is a **cash inflow** (`+10% × ΔRev` or `+20% × ΔRev`).
  - When revenue **contracts** (or slows), change in NWC flips into a **violent cash outflow** (`-20% × |ΔRev|`), starving debt service right when EBITDA falls!
- **Paper Math Check:** `Annual ΔNWC Cash Impact = -nwc_pct_of_rev × (Rev_t - Rev_{t-1})`. If `nwc_pct = -15%` and Rev grows `+$20M`, Cash Inflow = `+$3M`.
- **IC Tension:** Negative WC is "free debt" on the way up and a "liquidity death spiral" on the way down.
- **Best Pairings:** B4 (Deferred Revenue vs. GAAP EBITDA), C5 (Leverage covenant breach / equity cure).

### B4. Deferred Revenue vs. Cash EBITDA Divergence (SaaS / Subscription)
- **Mechanic:** Headline GAAP EBITDA grows cleanly, OR Cash EBITDA (Billings EBITDA = GAAP EBITDA + Change in Deferred Revenue) diverges sharply from GAAP EBITDA:
  - *Trap 1 (Bullish mirage):* Billings decelerate in Years 3–5, so Cash EBITDA falls below GAAP EBITDA even while GAAP EBITDA looks healthy -> buyers at exit pay a multiple on **Cash EBITDA** (or lower multiple on decelerating ARR).
  - *Trap 2 (Hidden gem):* Upfront annual billings generate `+$10M/yr` of deferred revenue cash flow above GAAP EBITDA, accelerating deleveraging.
- **Paper Math Check:** State exact annual `ΔDeferred Revenue` (e.g., `+$8M/yr` in Y1–Y2, falling to `+$0M/yr` in Y3–Y5) and state cleanly whether Exit EV is valued on **GAAP EBITDA** or **Cash EBITDA**.
- **IC Tension:** Forces VP to evaluate whether the entry multiple on "Adjusted Cash EBITDA" was an illusion.
- **Best Pairings:** A1 (TSM options), D5 (Multiple contraction).

### B5. Partial QoE Synergy / Add-Back Realization
- **Mechanic:** Entry EV is priced off "Pro Forma Adjusted EBITDA" that includes `$X M` of seller-claimed QoE add-backs / run-rate cost synergies (e.g., `$10M` claimed on `$40M` true base = `$50M` Pro Forma). Post-close, **only 50% (or 0%) materialize**, or they take 2 years to phase in while requiring `$Y M` of one-time cash restructuring costs in Year 1.
- **Paper Math Check:** Entry EV = `Entry Multiple × Pro Forma EBITDA`, while Year-1 actual EBITDA starts from `True Base + Realized Synergies`. One-time restructuring cash cost reduces Year-1 FCF directly (tax-deductible or after-tax, state explicitly!).
- **IC Tension:** You paid `10x` Pro Forma, which is actually `12.5x` real cash EBITDA—an instant multiple-compression hole before Day 1 even starts.
- **Best Pairings:** A6 (Year-2 earnout), D4 (Carve-out TSA drag).

### B6. Section 338(h)(10) Asset Step-Up Tax Shield
- **Mechanic:** Buyer elects 338(h)(10) (or asset purchase) creating a clean tax-deductible goodwill/intangible amortization shield of `$A M/yr` for 15 years (e.g., `$20M/yr` step-up amortization × `25%` tax rate = `+$5M/yr` cash tax shield during the 5-year hold, plus optional residual NPV value at exit).
- **Paper Math Check:** Taxes = `Tax_Rate × max(0, EBITDA - D&A - StepUp_Amort - Cash_Interest)`. Keep `StepUp_Amort` a clean multiple of `4` with `25%` tax rate so annual tax savings is an integer (e.g., `$20M × 25% = $5M/yr`). State clearly whether the exit buyer pays anything for the remaining 10-year tax shield (usually `$0` or a stated round NPV like `$25M`).
- **IC Tension:** Real cash shield boosts deleveraging, *but* sellers often demand a gross-up to the purchase price—did the sponsor overpay for the tax step-up?
- **Best Pairings:** A5 (Seller VLN), B7 (Growth CapEx > D&A).

### B7. Growth CapEx Exceeding D&A (Capital Intensity Trap)
- **Mechanic:** EBITDA grows nicely (e.g., `10%/yr`), *but* sustaining that growth requires total CapEx of `2x` D&A (e.g., `D&A = $10M/yr`, `CapEx = $20M/yr` or `10%` of revenue vs. `5%` D&A). Cash conversion collapses even though EBITDA margins look flat/expanding.
- **Paper Math Check:** `FCF = EBITDA - Cash Interest - Cash Taxes - Total CapEx - ΔNWC`. Because `D&A < CapEx`, taxable income (`EBT = EBITDA - D&A - Interest`) is **higher** than true economic cash profit (`EBITDA - CapEx - Interest`), creating a double whammy!
- **IC Tension:** "EBITDA is not cash flow." High-EBITDA-growth businesses with heavy CapEx often produce terrible levered FCF yields.
- **Best Pairings:** C3 (50% capped cash sweep), D2 (Bolt-on M&A).

---

## Domain C: Debt & Covenant Traps

### C1. Senior + Subordinated PIK Tranches
- **Mechanic:** Two-tranche debt stack: e.g., `4.0x` Senior Secured at `8%` cash interest + `1.5x` Subordinated Mezzanine/PIK at `12%` PIK (zero cash interest, compounds annually).
- **Paper Math Check:** Senior cash interest stays clean (`Senior × 8%` fixed on opening balance or non-prepayable). PIK balance compounds via standard anchor (`12%` for 5 yrs = `1.76x`; `10%` for 5 yrs = `1.61x`; `10%` for 3 yrs = `1.33x`).
- **IC Tension:** PIK makes Year 1–3 cash coverage look safe, while silently chewing up exit equity value if EBITDA growth disappoints.
- **Best Pairings:** A2 (Performance-ratcheting MIP), D5 (Multiple contraction).

### C2. Bullet Debt / Non-Prepayable Debt with Low-Yield Cash Accumulation
- **Mechanic:** Senior debt is a fixed-rate bond or call-protected bullet loan (`0%` mandatory amortization, no prepayment allowed). Excess FCF accumulates on the balance sheet earning `0%` interest (or `2%` ignored/specified) until exit, where it reduces Net Debt dollar-for-dollar.
- **Paper Math Check:** Zero circularity! Cash interest is **strictly constant** every year (`Debt_0 × r`), so annual FCF is super fast to sum, and `Exit Net Debt = Initial Debt - Cumulative FCF`.
- **IC Tension:** Negative carry (`8%` debt cost vs `0%` cash yield) costs ~`$X M` of lost interest savings over a 5-year hold compared to a prepayable Term Loan B.
- **Best Pairings:** B2 (Trapped cash), C6 (CoC breakage penalty on early exit).

### C3. 50% Capped Cash Sweep (Excess Cash Flow Sweep)
- **Mechanic:** Only `50%` of annual FCF sweeps to prepay Senior Debt (or debt prepays in a single Year-2/Year-3 discrete step); remaining `50%` stays on the balance sheet as unrestricted cash (earning `0%`).
- **Paper Math Rule (Keep Anti-Circular):** State explicitly that **cash interest is fixed on opening debt** (e.g., via fixed-rate swap / annual sweep timing note) OR only apply the interest step-down once if clean; otherwise note that **net debt at exit is identical** if cash is unrestricted, *except* when paired with a **leverage covenant** (Gross Leverage vs. Net Leverage!) or **trapped cash**!
- **IC Tension:** If the lender tests **Gross Debt / EBITDA** (not Net Debt) while capping sweeps at 50%, cash sitting on the balance sheet cannot rescue a covenant breach!
- **Best Pairings:** C5 (Gross Leverage covenant breach), B2 (Trapped cash).

### C4. Unhedged Floating-Rate Debt Stepping Up +200 bps in Year 2
- **Mechanic:** Debt is floating-rate (`SOFR + 400 bps`, starting at `8%` in Year 1) and unhedged. Starting in **Year 2** (Years 2–5), base rates jump `+200 bps` to `10%` (or `+250 bps` on a clean round debt balance like `$200M` -> `+$4M/yr` or `+$5M/yr` extra pre-tax interest, `+$3M/yr` after `25%` tax).
- **Paper Math Check:** Simple step function! Year 1 interest = `r1 × Debt`; Years 2–N interest = `r2 × Debt`.
- **IC Tension:** Tests rate sensitivity on levered FCF and exposes whether the sponsor should have bought an interest rate cap at close (costing `$4M` upfront to save `$12M+` in downside rate scenarios).
- **Best Pairings:** D3 (Sale-leaseback fixed rent), C5 (Leverage covenant / interest coverage squeeze).

### C5. Maintenance Leverage Covenant Breach -> Year-2 Equity Cure
- **Mechanic:** Credit agreement has a strict `5.0x` (or `5.5x`) Net (or Gross) Debt / EBITDA maintenance covenant tested at Year 2. A temporary Year-2 EBITDA dip (e.g., customer loss, commodity spike, integration hiccup) breaches the covenant by `$X M` of excess debt. Sponsor must inject a **Year-2 Equity Cure** (`$C M`) to bring leverage back to the covenant ceiling and pay down debt (reducing cash interest in Years 3–5 cleanly!).
- **Paper Math Check:**
  - Calculate Y2 EBITDA and Max Allowed Debt (`Covenant × Y2_EBITDA`).
  - `Equity Cure = max(0, Pre-Cure Debt - Max Allowed Debt)`.
  - Total Sponsor Equity Invested = `Y0_Equity + Y2_Equity_Cure` (MOIC denominator increases; IRR has a negative Year-2 cash flow!).
- **IC Tension:** Classic PE downside trap—even if EBITDA rebounds strongly in Years 3–5, the forced Year-2 equity cure dilutes MOIC, drags IRR, and tests fund concentration limits.
- **Best Pairings:** B3 (Negative WC contraction), C4 (Floating-rate step-up).

### C6. Change-of-Control (CoC) Debt Breakage Penalty on Early Exit
- **Mechanic:** Fixed-rate notes or private credit unitranche carry a **make-whole / call protection penalty** (`3%`–`5%` of principal, or a clean round `$10M`–`$15M`) if redeemed prior to Year 4. On a **Year-3 early exit**, sponsor must pay the breakage penalty out of exit proceeds.
- **Paper Math Check:** `Exit Equity = Exit EV - Exit Net Debt - CoC_Penalty`.
- **IC Tension:** Tradeoff between **Year-3 exit with penalty** (higher IRR via shorter duration, lower MOIC due to breakage fee) vs. **holding to Year 5** (higher MOIC, no penalty, lower IRR if growth slows).
- **Best Pairings:** A7 (Upfront financing fees), D1 (Dividend recap vs. early exit).

---

## Domain D: M&A & Structural Traps

### D1. Year-2 Dividend Recapitalization (Duration Compression vs. MOIC)
- **Mechanic:** At the end of Year 2 (once EBITDA has grown), company refinances/re-levers back up to `5.0x` Year-2 EBITDA (net of recap fees), sweeping accumulated Y1–Y2 cash + new incremental debt to pay Sponsor a **Year-2 cash dividend** (`$D M`). Years 3–5 carry the new, higher fixed cash interest on the re-levered debt balance.
- **Paper Math Check:**
  - `Y2 Dividend = New_Debt - Pre_Recap_Net_Debt - Recap_Fees` (keep round numbers!).
  - `Sponsor MOIC = (Y2_Dividend + Exit_Equity) / Entry_Sponsor_Equity`.
  - **IRR Duration Shortcut:** Pulling `50%`–`75%` of entry equity off the table at Year 2 cuts effective equity duration from `5.0 yrs` to `~3.2–3.8 yrs`, lifting IRR by `+400` to `+700 bps` even if total MOIC is slightly lower due to extra Years 3–5 interest!
- **IC Tension:** "Engineered IRR vs. True Value Creation"—did the recap actually create value, or did it just juice IRR while leaving the business dangerously levered in Years 3–5?
- **Best Pairings:** A2 (MIP ratchet—does dividend count?), D5 (Multiple contraction in Y5).

### D2. Multiple-Arbitrage Bolt-On Acquisition with Integration Drag
- **Mechanic:** At the end of Year 2, platform (bought at `10x`) acquires a tuck-in target at `6x` EBITDA (e.g., `$10M` EBITDA for `$60M`), funded via `100%` incremental debt (or accumulated cash + incremental debt). However, **integration drag** hits Year-3 EBITDA (e.g., `$5M` one-time integration cost or `1` year of zero organic growth) before combined EBITDA resumes growing and exits at the platform multiple (`9x`–`10x`).
- **Paper Math Check:**
  - Platform + Bolt-on EBITDA at exit cleanly separated so Value Creation Bridge shows **M&A/Multiple Arbitrage** vs. **Organic EBITDA Growth**.
  - Incremental debt increases Y3–Y5 cash interest by a single clean step (`ΔDebt × r`).
- **IC Tension:** Does `4.0x` of multiple arbitrage survive integration friction and higher leverage—or is this a roll-up treadmill masking weak organic growth?
- **Best Pairings:** A5 (Seller note financing the bolt-on), B5 (Synergy realization shortfall).

### D3. Day-1 Sale-Leaseback (OpCo / PropCo Arbitrage vs. Fixed-Rent Downside)
- **Mechanic:** Target owns real estate worth `$R M` (sold at Day 1 at a `7%` or `8%` cap rate, i.e., `12.5x`–`14x` rent, while OpCo is bought at `8x`–`9x` EBITDA). Sale-leaseback proceeds (`$R M`) reduce Day-1 funding needed, slashing sponsor equity check. **The catch:** Company now pays permanent annual cash rent (`Rent = Cap_Rate × R`, e.g., `$10M/yr`), reducing ongoing EBITDA every single year AND reducing Exit EV (`Exit_Multiple × Rent` lost!).
- **Paper Math Check:**
  - Day-1 Cash Proceeds = `$R M` (reduces Entry Sponsor Equity or Debt).
  - Ongoing Post-SLB EBITDA = `Pre-SLB EBITDA - Annual Rent`.
  - Check whether Entry Multiple was quoted on **Pre-SLB EBITDAR** or **Post-SLB EBITDA** (make crystal clear in prompt!).
- **IC Tension:** Classic Toys "R" Us / Caesars trap: Day-1 cap-rate arbitrage (`12.5x` real estate sold vs `8x` OpCo bought) juices MOIC in an upside case, but permanent fixed rent acts as **hidden operating leverage** that crushes equity if revenue/margins dip!
- **Best Pairings:** C4 (Floating-rate step-up), D5 (Multiple contraction).

### D4. Corporate Carve-Out with TSA & Permanent Standalone Overhead Drag
- **Mechanic:** Sponsor buys a corporate division at an attractive headline multiple (`7.5x`–`8.5x` Carved-Out EBITDA). Under a 2-year Transition Services Agreement (TSA), parent charges `$X M/yr` in Years 1–2 (already in/below standalone cost), plus sponsor spends `$S M` in Year 1–2 one-time IT/ERP separation CapEx. Starting Year 3, TSA expires and **permanent standalone corporate overhead** adds `+$Y M/yr` of ongoing OpEx (lowering EBITDA margin permanently unless offset by growth).
- **Paper Math Check:** Keep TSA/standalone step explicit: e.g., Years 1–2 EBITDA includes `$5M` TSA fee; Year 3+ permanent standalone cost is `$10M` (`-$5M/yr` incremental EBITDA drag), plus `$10M` one-time separation cost in Year 1.
- **IC Tension:** Cheap entry multiple (`7.5x`) is often a mirage once you add separation CapEx + permanent standalone cost (`$5M × 8x = $40M` of hidden EV!).
- **Best Pairings:** B1 (Working capital peg true-up at close), B5 (Partial synergy realization).

### D5. Multiple Contraction Stress Test (Exit Re-Rating)
- **Mechanic:** Sponsor buys a hot cyclical/growth asset at `11x`–`12x` EBITDA, but normalizing sector multiples compress exit valuation by `-2.0x` to `-3.0x` (e.g., exiting at `9x`–`10x`).
- **Paper Math Check:** Clean integer multiple drop (`-2.0x` or `-2.5x`). Forces Value Creation Bridge to show large negative **Multiple Contraction** bar that must be overcome by organic EBITDA growth + FCF deleveraging.
- **IC Tension:** Separates *real compounding businesses* from *multiple-expansion beta plays*. Can the deal still clear `2.0x` / `15%+` IRR under `-2.0x` compression?
- **Best Pairings:** A4 (Sponsor Preferred Equity), B7 (Growth CapEx > D&A), C1 (PIK Mezz).
