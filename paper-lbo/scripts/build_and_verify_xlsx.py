#!/usr/bin/env python3
"""
Deterministic Paper LBO & Cap Table Excel Workbook Builder + Formula Verifier (v2).

Upgraded after Rounds 1-5 A/B Hostile IC Audits:
  - Zeros out disabled covenant/earnout inputs so Assumptions tab has zero stale params.
  - Supports `entry.ltm_operating_ebitda` & `exit.exit_ebitda_link_dnwc` for 100% dynamic Cash EBITDA / GAAP EBITDA modeling.
  - Breaks out Organic Pre-SLB EBITDAR Growth vs. Capitalized SLB Rent Carve-Out + Day-1 SLB Proceeds (= Net SLB Arbitrage) in Value_Creation_Bridge while preserving exact $0.00 reconciliation.
  - Surfaces Dividend Recap Fees inside Structural Leakage instead of Earned Deleveraging.
  - Upgrades IC_Evaluation_Notes return-quality banner to flag Duration-Engineered Dividend Recaps cleanly.
  - Exposes `compute_ground_truth(spec)` cleanly so generators can deterministically verify every stress-case / structuring-fix number quoted in IC_Evaluation_Notes (zero prose math slips).

Spoiler Discipline:
  By default, stdout prints ONLY a spoiler-free verification line so chat output
  never leaks the answer key. Pass --dump-truth <path.json> only in automated QA.
"""

import argparse
import datetime
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


EXCEL_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "Err:")


# ---------------------------------------------------------------------------
# 1. Pure Python Ground-Truth Engine (Independent Verification)
# ---------------------------------------------------------------------------

def compute_irr(cashflows: List[float], guess: float = 0.15) -> float:
    """Compute annual IRR via bracketed bisection."""
    if all(cf <= 0 for cf in cashflows) or all(cf >= 0 for cf in cashflows):
        return -1.0

    def npv(rate: float) -> float:
        return sum(cf / ((1.0 + rate) ** t) for t, cf in enumerate(cashflows))

    lo, hi = -0.99, 10.0
    f_lo, f_hi = npv(lo), npv(hi)
    while f_lo * f_hi > 0 and hi < 1000.0:
        hi *= 2.0
        f_hi = npv(hi)
    if f_lo * f_hi > 0:
        return -1.0

    for _ in range(200):
        mid = (lo + hi) / 2.0
        f_mid = npv(mid)
        if abs(f_mid) < 1e-12 or (hi - lo) < 1e-12:
            return mid
        if f_lo * f_mid <= 0:
            hi, f_hi = mid, f_mid
        else:
            lo, f_lo = mid, f_mid
    return (lo + hi) / 2.0


def compute_ground_truth(spec: Dict[str, Any]) -> Dict[str, Any]:
    """Deterministically compute all schedules, waterfall, returns, and bridge."""
    n = int(spec["hold_years"])
    tax_rate = float(spec["tax_rate"])
    entry = spec["entry"]
    op = spec["operating"]
    events = spec.get("mid_hold_events", {}) or {}
    exit_cfg = spec["exit"]
    wf = spec.get("waterfall", {}) or {}

    def arr(key: str, default: float = 0.0) -> List[float]:
        val = op.get(key)
        if val is None:
            return [float(default)] * n
        if len(val) != n:
            raise ValueError(f"operating.{key} length {len(val)} != hold_years {n}")
        return [float(x) for x in val]

    core_ebitda = arr("core_ebitda")
    syn_tsa = arr("synergy_or_tsa_adj")
    bolton_ebitda = arr("bolton_ebitda")
    da = arr("da")
    stepup_amort = arr("tax_stepup_amort")
    capex = arr("capex")
    delta_nwc = arr("delta_nwc_cash")
    one_time = arr("one_time_cash_items")
    one_time_ded = bool(op.get("one_time_tax_deductible", False))

    senior_rates = [float(r) for r in entry["senior_rate_schedule"]]
    if len(senior_rates) != n:
        raise ValueError("entry.senior_rate_schedule length must equal hold_years")

    entry_val_ebitda = float(entry["valuation_ebitda"])
    entry_ltm_op_ebitda = float(entry.get("ltm_operating_ebitda", entry_val_ebitda))
    entry_mult = float(entry["entry_multiple"])
    entry_ev = entry_val_ebitda * entry_mult
    upfront_fees = float(entry.get("upfront_fees", 0.0))
    wc_peg = float(entry.get("wc_peg_injection", 0.0))
    trapped_cash = float(entry.get("trapped_cash_entry", 0.0))
    trapped_recovered = bool(entry.get("trapped_cash_recovered_at_exit", False))
    slb_proceeds = float(entry.get("sale_leaseback_proceeds", 0.0))
    slb_annual_rent = float(entry.get("sale_leaseback_annual_rent", 0.0))

    senior_debt_0 = float(entry.get("senior_debt", 0.0))
    senior_sweep_pct = float(entry.get("senior_sweep_pct", 0.0))
    sub_pik_0 = float(entry.get("sub_pik_debt", 0.0))
    sub_pik_rate = float(entry.get("sub_pik_rate", 0.0))
    sub_pik_comp = entry.get("sub_pik_compounding", "compound")

    mgmt_rollover = float(entry.get("mgmt_rollover_equity", 0.0))
    sponsor_pref_0 = float(entry.get("sponsor_pref_principal", 0.0))
    sponsor_pref_rate = float(entry.get("sponsor_pref_rate", 0.0))
    sponsor_pref_comp = entry.get("sponsor_pref_compounding", "compound")
    sponsor_pref_part = bool(entry.get("sponsor_pref_participating", False))

    total_uses = entry_ev + wc_peg + trapped_cash + upfront_fees
    sponsor_entry_eq = total_uses - senior_debt_0 - sub_pik_0 - slb_proceeds - mgmt_rollover
    if sponsor_entry_eq <= 0:
        raise ValueError(f"Sponsor entry equity must be > 0, got {sponsor_entry_eq}")
    sponsor_common_0 = sponsor_entry_eq - sponsor_pref_0
    if sponsor_common_0 < -1e-9:
        raise ValueError(f"Sponsor preferred principal {sponsor_pref_0} exceeds sponsor equity {sponsor_entry_eq}")
    total_entry_eq = sponsor_entry_eq + mgmt_rollover
    sponsor_pro_rata = sponsor_entry_eq / total_entry_eq

    recap_cfg = events.get("dividend_recap", {}) or {}
    bolton_cfg = events.get("bolton_acquisition", {}) or {}
    cure_cfg = events.get("equity_cure", {}) or {}
    earnout_cfg = events.get("earnout", {}) or {}

    total_ebitda = [core_ebitda[i] + syn_tsa[i] + bolton_ebitda[i] for i in range(n)]
    int_base = [0.0] * n
    cash_interest = [0.0] * n
    ebt = [0.0] * n
    cash_taxes = [0.0] * n
    fcf = [0.0] * n

    recap_new_debt = [0.0] * n
    recap_cash_swept = [0.0] * n
    recap_fees = [0.0] * n
    recap_div_total = [0.0] * n

    bolton_price = [0.0] * n
    bolton_senior = [0.0] * n
    bolton_pik = [0.0] * n
    bolton_cash = [0.0] * n

    earnout_paid = [0.0] * n
    precure_debt = [0.0] * n
    max_allowed_debt = [0.0] * n
    equity_cure = [0.0] * n

    senior_beg = [0.0] * n
    senior_sweep = [0.0] * n
    senior_end = [0.0] * n

    pik_beg = [0.0] * n
    pik_accr = [0.0] * n
    pik_end = [0.0] * n

    cash_beg = [0.0] * n
    cash_end = [0.0] * n
    net_debt_end = [0.0] * n

    cure_enabled = bool(cure_cfg.get("enabled", False))
    cure_reduces_int = bool(cure_cfg.get("cure_reduces_interest_debt", True))
    cov_basis = cure_cfg.get("covenant_basis", "net")
    cov_max_lev = float(cure_cfg.get("covenant_max_leverage", 0.0)) if cure_enabled else 0.0

    for i in range(n):
        yr = i + 1
        if i == 0:
            int_base[i] = senior_debt_0
            senior_beg[i] = senior_debt_0
            pik_beg[i] = sub_pik_0
            cash_beg[i] = 0.0
        else:
            int_base[i] = (
                int_base[i - 1]
                + recap_new_debt[i - 1]
                + bolton_senior[i - 1]
                - (equity_cure[i - 1] if cure_reduces_int else 0.0)
            )
            senior_beg[i] = senior_end[i - 1]
            pik_beg[i] = pik_end[i - 1]
            cash_beg[i] = cash_end[i - 1]

        cash_interest[i] = int_base[i] * senior_rates[i]
        tax_ded_ot = one_time[i] if one_time_ded else 0.0
        ebt[i] = total_ebitda[i] - da[i] - stepup_amort[i] - cash_interest[i] + tax_ded_ot
        cash_taxes[i] = max(0.0, ebt[i] * tax_rate)
        fcf[i] = total_ebitda[i] - cash_interest[i] - cash_taxes[i] - capex[i] + delta_nwc[i] + one_time[i]

        if bolton_cfg.get("enabled") and int(bolton_cfg.get("year", 2)) == yr:
            bolton_price[i] = float(bolton_cfg.get("purchase_price", 0.0))
            bolton_senior[i] = float(bolton_cfg.get("debt_funded", 0.0))
            bolton_pik[i] = float(bolton_cfg.get("sub_pik_funded", 0.0))
            bolton_cash[i] = bolton_price[i] - bolton_senior[i] - bolton_pik[i]

        if earnout_cfg.get("enabled") and int(earnout_cfg.get("year", 2)) == yr:
            if total_ebitda[i] >= float(earnout_cfg.get("ebitda_hurdle", 0.0)):
                earnout_paid[i] = float(earnout_cfg.get("payout_amount", 0.0))

        if recap_cfg.get("enabled") and int(recap_cfg.get("year", 2)) == yr:
            recap_new_debt[i] = float(recap_cfg.get("new_senior_debt_added", 0.0))
            recap_fees[i] = float(recap_cfg.get("recap_fees", 0.0))

        incr_senior = recap_new_debt[i] + bolton_senior[i]
        senior_sweep[i] = min(senior_beg[i] + incr_senior, max(0.0, fcf[i]) * senior_sweep_pct)
        precure_senior = senior_beg[i] + incr_senior - senior_sweep[i]

        if sub_pik_comp == "simple":
            pik_accr[i] = sub_pik_0 * sub_pik_rate
        else:
            pik_accr[i] = pik_beg[i] * sub_pik_rate
        pik_end[i] = pik_beg[i] + bolton_pik[i] + pik_accr[i]

        avail_cash_pre_recap = cash_beg[i] + (fcf[i] - senior_sweep[i]) - bolton_cash[i] - earnout_paid[i]
        if recap_cfg.get("enabled") and int(recap_cfg.get("year", 2)) == yr:
            if recap_cfg.get("sweep_all_available_cash", False):
                recap_cash_swept[i] = max(0.0, avail_cash_pre_recap)
            else:
                recap_cash_swept[i] = float(recap_cfg.get("cash_swept_to_dividend", 0.0))
            recap_div_total[i] = max(0.0, recap_new_debt[i] + recap_cash_swept[i] - recap_fees[i])

        cash_end[i] = avail_cash_pre_recap - recap_cash_swept[i]

        if cure_enabled and int(cure_cfg.get("year", 2)) == yr:
            max_allowed_debt[i] = cov_max_lev * total_ebitda[i]
            if cov_basis == "gross":
                precure_debt[i] = precure_senior + pik_end[i]
            else:
                precure_debt[i] = precure_senior + pik_end[i] - cash_end[i]
            equity_cure[i] = max(0.0, precure_debt[i] - max_allowed_debt[i])

        senior_end[i] = precure_senior - equity_cure[i]
        trapped_credit = trapped_cash if trapped_recovered else 0.0
        net_debt_end[i] = senior_end[i] + pik_end[i] - cash_end[i] - trapped_credit

    # Exit Valuation & Equity Waterfall
    link_dnwc = bool(exit_cfg.get("exit_ebitda_link_dnwc", False))
    exit_ebitda_adj = delta_nwc[-1] if link_dnwc else float(exit_cfg.get("exit_ebitda_adjustment", 0.0))
    exit_val_ebitda = total_ebitda[-1] + exit_ebitda_adj
    exit_mult = float(exit_cfg["exit_multiple"])
    exit_ev = exit_val_ebitda * exit_mult
    res_tax_shield = float(exit_cfg.get("residual_tax_shield_value", 0.0))
    coc_pct = float(exit_cfg.get("coc_breakage_pct", 0.0))
    coc_penalty = (senior_end[-1] * coc_pct) if coc_pct > 0 else float(exit_cfg.get("coc_breakage_penalty", 0.0))
    exit_fees = float(exit_cfg.get("exit_fees", 0.0))

    exit_gross_senior = senior_end[-1]
    exit_sub_pik = pik_end[-1]
    exit_unrestricted_cash = cash_end[-1]
    exit_trapped_credit = trapped_cash if trapped_recovered else 0.0
    exit_net_debt = exit_gross_senior + exit_sub_pik - exit_unrestricted_cash - exit_trapped_credit

    distributable_exit_eq = max(
        0.0,
        exit_ev + res_tax_shield - exit_net_debt - coc_penalty - exit_fees,
    )

    if sponsor_pref_0 > 0:
        if sponsor_pref_comp == "simple":
            accrued_pref = sponsor_pref_0 * (1.0 + sponsor_pref_rate * n)
        else:
            accrued_pref = sponsor_pref_0 * ((1.0 + sponsor_pref_rate) ** n)
    else:
        accrued_pref = 0.0

    inc_type = wf.get("incentive_type", "none")
    mip_base_basis = wf.get("mip_base_basis", "total_common_entry")
    if mip_base_basis == "total_entry_equity_incl_fees":
        mip_base = total_entry_eq
    else:
        mip_base = max(0.0, total_entry_eq - upfront_fees)

    total_div_recap = sum(recap_div_total)
    total_recap_fees = sum(recap_fees)
    total_equity_cure = sum(equity_cure)
    recap_counts_mip = bool(recap_cfg.get("counts_toward_mip_hurdle", True))
    div_for_mip = total_div_recap if recap_counts_mip else 0.0

    def calc_mip(common_exit_pool: float) -> Tuple[float, float, float]:
        pool_for_hurdle = common_exit_pool + div_for_mip
        if inc_type == "tsm_options":
            pct = float(wf.get("tsm_option_pct", 0.0))
            strike_m = float(wf.get("tsm_strike_multiple", 1.0))
            t1 = pct * max(0.0, pool_for_hurdle - strike_m * mip_base)
            return t1, 0.0, min(common_exit_pool, t1)
        elif inc_type == "ratcheting_mip":
            tiers = wf.get("mip_tiers", [])
            t_vals = []
            for tier in tiers[:2]:
                f_m = float(tier["from_moic"])
                to_m = tier.get("to_moic")
                sh = float(tier["share"])
                if to_m is None:
                    val = sh * max(0.0, pool_for_hurdle - f_m * mip_base)
                else:
                    val = sh * max(0.0, min(pool_for_hurdle, float(to_m) * mip_base) - f_m * mip_base)
                t_vals.append(val)
            while len(t_vals) < 2:
                t_vals.append(0.0)
            tot = min(common_exit_pool, t_vals[0] + t_vals[1])
            return t_vals[0], t_vals[1], tot
        return 0.0, 0.0, 0.0

    if sponsor_pref_0 > 0 and sponsor_pref_part:
        sponsor_pref_payout = min(distributable_exit_eq, accrued_pref)
        rem_common_pre_mip = max(0.0, distributable_exit_eq - sponsor_pref_payout)
        mip_t1, mip_t2, actual_mip = calc_mip(rem_common_pre_mip)
        net_common = max(0.0, rem_common_pre_mip - actual_mip)
        sponsor_common_payout = net_common * sponsor_pro_rata
        sponsor_exit = sponsor_pref_payout + sponsor_common_payout
        rollover_exit = net_common * (1.0 - sponsor_pro_rata)
        pref_elected = True
    else:
        mip_t1, mip_t2, mip_as_conv = calc_mip(distributable_exit_eq)
        as_conv_net_common = max(0.0, distributable_exit_eq - mip_as_conv)
        sponsor_as_conv = as_conv_net_common * sponsor_pro_rata
        sponsor_pref_opt = min(distributable_exit_eq, accrued_pref)
        if sponsor_pref_0 > 0 and sponsor_pref_opt > sponsor_as_conv:
            pref_elected = True
            sponsor_pref_payout = sponsor_pref_opt
            sponsor_common_payout = 0.0
            sponsor_exit = sponsor_pref_opt
            actual_mip = 0.0
            rollover_exit = max(0.0, distributable_exit_eq - sponsor_pref_opt)
        else:
            pref_elected = False
            sponsor_pref_payout = 0.0
            sponsor_common_payout = sponsor_as_conv
            sponsor_exit = sponsor_as_conv
            actual_mip = mip_as_conv
            rollover_exit = as_conv_net_common * (1.0 - sponsor_pro_rata)

    waterfall_check = (sponsor_exit + rollover_exit + actual_mip) - distributable_exit_eq

    gross_cfs = [-total_entry_eq] + [recap_div_total[i] - equity_cure[i] for i in range(n)]
    gross_cfs[-1] += distributable_exit_eq

    sponsor_div_cfs = [recap_div_total[i] * sponsor_pro_rata for i in range(n)]
    rollover_div_cfs = [recap_div_total[i] * (1.0 - sponsor_pro_rata) for i in range(n)]
    sponsor_cfs = [-sponsor_entry_eq] + [sponsor_div_cfs[i] - equity_cure[i] for i in range(n)]
    sponsor_cfs[-1] += sponsor_exit

    total_gross_invested = total_entry_eq + total_equity_cure
    total_gross_proceeds = distributable_exit_eq + total_div_recap
    gross_moic = total_gross_proceeds / total_gross_invested if total_gross_invested > 0 else 0.0
    gross_irr = compute_irr(gross_cfs)

    sponsor_total_invested = sponsor_entry_eq + total_equity_cure
    sponsor_total_proceeds = sponsor_exit + sum(sponsor_div_cfs)
    sponsor_moic = sponsor_total_proceeds / sponsor_total_invested
    sponsor_irr = compute_irr(sponsor_cfs)

    rollover_moic = ((rollover_exit + sum(rollover_div_cfs)) / mgmt_rollover) if mgmt_rollover > 0 else None

    # Value Creation Bridge (v2: SLB rent carve-out + recap fees in structural leakage)
    bolton_entry_ebitda = float(bolton_cfg.get("bolton_entry_ebitda", 0.0)) if bolton_cfg.get("enabled") else 0.0
    # Add back annual SLB rent to isolate true Organic EBITDAR growth; deduct capitalized rent separately!
    vc_organic_ebitda = (exit_val_ebitda + slb_annual_rent - entry_val_ebitda - bolton_entry_ebitda) * entry_mult
    vc_slb_rent_drag = -slb_annual_rent * entry_mult
    vc_bolton_ebitda = bolton_entry_ebitda * entry_mult
    vc_multiple_shift = (exit_mult - entry_mult) * exit_val_ebitda
    vc_delta_ev = vc_organic_ebitda + vc_slb_rent_drag + vc_bolton_ebitda + vc_multiple_shift

    entry_gross_debt = senior_debt_0 + sub_pik_0
    exit_gross_debt = exit_gross_senior + exit_sub_pik
    total_earnout_paid = sum(earnout_paid)
    # Pure operating deleveraging & cash generation (excludes recap fees and deferred earnout which belong in Structural Leakage)
    vc_deleveraging = (
        (entry_gross_debt - exit_gross_debt + exit_unrestricted_cash)
        + total_div_recap
        + total_recap_fees
        + total_earnout_paid
        - total_equity_cure
    )
    unrecovered_trapped = 0.0 if trapped_recovered else trapped_cash
    vc_structural_leakage = -(upfront_fees + wc_peg + unrecovered_trapped + total_recap_fees + total_earnout_paid + coc_penalty + exit_fees)

    gross_vc_total = vc_delta_ev + vc_deleveraging + slb_proceeds + res_tax_shield + vc_structural_leakage
    gross_vc_actual = total_gross_proceeds - total_gross_invested
    gross_vc_diff = gross_vc_total - gross_vc_actual

    rollover_net_vc = (rollover_exit + sum(rollover_div_cfs)) - mgmt_rollover
    sponsor_vc_total = gross_vc_total - actual_mip - rollover_net_vc
    sponsor_vc_actual = sponsor_total_proceeds - sponsor_total_invested
    sponsor_vc_diff = sponsor_vc_total - sponsor_vc_actual

    # Earned vs Engineered Attribution (v3: Net SLB Arb, 338(h)(10) Cash Tax Shield, and Earnout/Fees classified cleanly)
    bolton_total_price = sum(bolton_price)
    bolton_net_arb = vc_bolton_ebitda - bolton_total_price
    cum_stepup_tax_shield = sum(stepup_amort) * tax_rate
    pure_op_delev = vc_deleveraging + bolton_total_price - cum_stepup_tax_shield
    earned_dollars = vc_organic_ebitda + pure_op_delev
    engineered_dollars = (
        vc_multiple_shift
        + bolton_net_arb
        + (slb_proceeds + vc_slb_rent_drag)
        + cum_stepup_tax_shield
        + res_tax_shield
        + vc_structural_leakage
    )
    earned_pct = (earned_dollars / gross_vc_total) if abs(gross_vc_total) > 1e-6 else 0.0
    engineered_pct = (engineered_dollars / gross_vc_total) if abs(gross_vc_total) > 1e-6 else 0.0

    return {
        "hold_years": n,
        "entry_ev": entry_ev,
        "entry_ltm_op_ebitda": entry_ltm_op_ebitda,
        "total_uses": total_uses,
        "sponsor_entry_eq": sponsor_entry_eq,
        "sponsor_common_0": sponsor_common_0,
        "total_entry_eq": total_entry_eq,
        "sponsor_pro_rata": sponsor_pro_rata,
        "total_ebitda": total_ebitda,
        "int_base": int_base,
        "cash_interest": cash_interest,
        "ebt": ebt,
        "cash_taxes": cash_taxes,
        "fcf": fcf,
        "recap_new_debt": recap_new_debt,
        "recap_cash_swept": recap_cash_swept,
        "recap_fees": recap_fees,
        "recap_div_total": recap_div_total,
        "bolton_price": bolton_price,
        "bolton_senior": bolton_senior,
        "bolton_pik": bolton_pik,
        "bolton_cash": bolton_cash,
        "earnout_paid": earnout_paid,
        "precure_debt": precure_debt,
        "max_allowed_debt": max_allowed_debt,
        "equity_cure": equity_cure,
        "senior_beg": senior_beg,
        "senior_sweep": senior_sweep,
        "senior_end": senior_end,
        "pik_beg": pik_beg,
        "pik_accr": pik_accr,
        "pik_end": pik_end,
        "cash_beg": cash_beg,
        "cash_end": cash_end,
        "net_debt_end": net_debt_end,
        "exit_val_ebitda": exit_val_ebitda,
        "exit_ev": exit_ev,
        "exit_net_debt": exit_net_debt,
        "distributable_exit_eq": distributable_exit_eq,
        "accrued_pref": accrued_pref,
        "pref_elected": pref_elected,
        "sponsor_pref_payout": sponsor_pref_payout,
        "sponsor_common_payout": sponsor_common_payout,
        "mip_t1": mip_t1,
        "mip_t2": mip_t2,
        "actual_mip": actual_mip,
        "sponsor_exit": sponsor_exit,
        "rollover_exit": rollover_exit,
        "waterfall_check": waterfall_check,
        "gross_cfs": gross_cfs,
        "sponsor_cfs": sponsor_cfs,
        "sponsor_div_cfs": sponsor_div_cfs,
        "rollover_div_cfs": rollover_div_cfs,
        "gross_moic": gross_moic,
        "gross_irr": gross_irr,
        "sponsor_moic": sponsor_moic,
        "sponsor_irr": sponsor_irr,
        "rollover_moic": rollover_moic,
        "vc_organic_ebitda": vc_organic_ebitda,
        "vc_slb_rent_drag": vc_slb_rent_drag,
        "vc_bolton_ebitda": vc_bolton_ebitda,
        "vc_multiple_shift": vc_multiple_shift,
        "vc_delta_ev": vc_delta_ev,
        "vc_deleveraging": vc_deleveraging,
        "vc_structural_leakage": vc_structural_leakage,
        "gross_vc_total": gross_vc_total,
        "gross_vc_actual": gross_vc_actual,
        "gross_vc_diff": gross_vc_diff,
        "rollover_net_vc": rollover_net_vc,
        "sponsor_vc_total": sponsor_vc_total,
        "sponsor_vc_actual": sponsor_vc_actual,
        "sponsor_vc_diff": sponsor_vc_diff,
        "earned_dollars": earned_dollars,
        "engineered_dollars": engineered_dollars,
        "earned_pct": earned_pct,
        "engineered_pct": engineered_pct,
    }


# ---------------------------------------------------------------------------
# 2. Excel Styling Helpers
# ---------------------------------------------------------------------------

NAVY_FILL = PatternFill("solid", fgColor="1B365D")
SLATE_FILL = PatternFill("solid", fgColor="D9E2EC")
SUBTOTAL_FILL = PatternFill("solid", fgColor="F0F4F8")
ACCENT_FILL = PatternFill("solid", fgColor="EBF3FA")
PASS_FILL = PatternFill("solid", fgColor="E6F4EA")
WARN_FILL = PatternFill("solid", fgColor="FEF7E0")
FAIL_FILL = PatternFill("solid", fgColor="FCE8E6")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color="1B365D")
FONT_TBL_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="4A5568")

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E0"),
    right=Side(style="thin", color="CBD5E0"),
    top=Side(style="thin", color="CBD5E0"),
    bottom=Side(style="thin", color="CBD5E0"),
)
TOP_THIN_BOTTOM_DOUBLE = Border(
    top=Side(style="thin", color="1B365D"),
    bottom=Side(style="double", color="1B365D"),
)
TOP_THIN_BOTTOM_THIN = Border(
    top=Side(style="thin", color="A0AEC0"),
    bottom=Side(style="thin", color="A0AEC0"),
)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_EXACT = "$#,##0.00;($#,##0.00);\"$0.00\""
FMT_PCT = "0.0%"
FMT_MULT = "0.00\"x\""
FMT_INT = "#,##0"


def style_banner(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=2, value=text)
    cell.font = FONT_TITLE
    cell.fill = NAVY_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 28


def style_section(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=2, value=text)
    cell.font = FONT_SECTION
    cell.fill = SLATE_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val: Any, font=FONT_FORMULA, fmt: Optional[str] = None,
             fill=None, border=None, align: Optional[str] = None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = Alignment(horizontal=align, vertical="center")
    else:
        cell.alignment = Alignment(
            horizontal="right" if isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=")) else "left",
            vertical="center",
        )
    return cell


# ---------------------------------------------------------------------------
# 3. 5-Tab Live-Formula Workbook Builder (v2)
# ---------------------------------------------------------------------------

def build_workbook(spec: Dict[str, Any], out_path: Path) -> Dict[str, str]:
    """Build the 5-tab live-formula workbook and return key cell refs for verification."""
    n = int(spec["hold_years"])
    entry = spec["entry"]
    op = spec["operating"]
    events = spec.get("mid_hold_events", {}) or {}
    exit_cfg = spec["exit"]
    wf = spec.get("waterfall", {}) or {}
    ic = spec.get("ic_notes", {}) or {}

    recap_cfg = events.get("dividend_recap", {}) or {}
    bolton_cfg = events.get("bolton_acquisition", {}) or {}
    cure_cfg = events.get("equity_cure", {}) or {}
    earnout_cfg = events.get("earnout", {}) or {}

    cure_enabled = bool(cure_cfg.get("enabled", False))
    earnout_enabled = bool(earnout_cfg.get("enabled", False))

    wb = openpyxl.Workbook()
    ws_prompt = wb.active
    ws_prompt.title = "Case_Prompt"
    ws_op = wb.create_sheet("Operating_and_Debt")
    ws_cap = wb.create_sheet("Cap_Table_and_Returns")
    ws_vc = wb.create_sheet("Value_Creation_Bridge")
    ws_ic = wb.create_sheet("IC_Evaluation_Notes")

    for ws in [ws_prompt, ws_op, ws_cap, ws_vc, ws_ic]:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: Case_Prompt
    # =========================================================================
    style_banner(ws_prompt, 2, 6, f"VP PAPER LBO & CAP TABLE TRAINER — CASE {spec['case_id'].upper()}")
    ws_prompt.column_dimensions["A"].width = 3
    ws_prompt.column_dimensions["B"].width = 28
    ws_prompt.column_dimensions["C"].width = 24
    ws_prompt.column_dimensions["D"].width = 24
    ws_prompt.column_dimensions["E"].width = 24
    ws_prompt.column_dimensions["F"].width = 24

    r = 4
    style_section(ws_prompt, r, 6, "1. Case Metadata")
    r += 1
    meta_rows = [
        ("Case ID", spec["case_id"], "Mode", spec.get("mode", "tricky").upper()),
        ("Deal Title", spec.get("title", ""), "Hold Period", f"{n} Years"),
        ("Sector", spec.get("sector", ""), "Target Timer", "7+2 min" if spec.get("mode") == "warmup" else "10+2 min"),
        ("Currency / Units", spec.get("currency_unit", "$M"), "Complications", ", ".join(spec.get("complications", []))),
    ]
    for k1, v1, k2, v2 in meta_rows:
        set_cell(ws_prompt, r, 2, k1, FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
        set_cell(ws_prompt, r, 3, v1, FONT_LABEL, border=THIN_BORDER)
        ws_prompt.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        set_cell(ws_prompt, r, 5, k2, FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
        set_cell(ws_prompt, r, 6, v2, FONT_LABEL, border=THIN_BORDER)
        ws_prompt.row_dimensions[r].height = 20
        r += 1

    r += 1
    style_section(ws_prompt, r, 6, "2. Deal Prompt (Exact Text Presented to VP)")
    r += 1
    ws_prompt.merge_cells(start_row=r, start_column=2, end_row=r + 7, end_column=6)
    pcell = ws_prompt.cell(row=r, column=2, value=spec["case_prompt"])
    pcell.font = Font(name="Calibri", size=11, color="1A202C")
    pcell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    pcell.fill = ACCENT_FILL
    for rr in range(r, r + 8):
        ws_prompt.row_dimensions[rr].height = 22
    r += 9

    style_section(ws_prompt, r, 6, "3. VP Deliverables & Timing Benchmarks")
    r += 1
    deliverables = [
        ("Deliverable (a) — Returns", "Sponsor Net MOIC & Sponsor Net IRR (plus Gross Deal MOIC where fees/rollover/dilution apply)."),
        ("Deliverable (b) — Value Creation Bridge", "$M and % attribution across EBITDA Growth, Multiple Expansion/(Contraction), and Deleveraging / Cash Generation."),
        ("Deliverable (c) — 2-Min IC Verdict", "Invest / Pass / Renegotiate call covering earned vs. engineered return quality, primary breakpoint, and 1 specific term-sheet fix."),
        ("Workbook Architecture", "All 5 tabs are 100% live-formula driven (Blue = Hardcoded Input, Black = Same-Sheet Formula, Green = Cross-Sheet Link)."),
    ]
    for k, v in deliverables:
        set_cell(ws_prompt, r, 2, k, FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
        ws_prompt.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        c = set_cell(ws_prompt, r, 3, v, FONT_LABEL, border=THIN_BORDER)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_prompt.row_dimensions[r].height = 24
        r += 1

    r += 1
    style_section(ws_prompt, r, 6, "4. Sealed Precedent DNA (Post-Mortem Only)")
    r += 1
    set_cell(ws_prompt, r, 2, "Historical Precedent DNA", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    ws_prompt.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    set_cell(ws_prompt, r, 3, spec.get("precedent_dna", "Custom Sector Scenario"), FONT_LABEL, border=THIN_BORDER)
    ws_prompt.row_dimensions[r].height = 22

    # =========================================================================
    # TAB 2: Operating_and_Debt
    # =========================================================================
    yr_cols = [4 + i for i in range(n)]  # D .. D+N-1
    col_tot = 4 + n
    max_col_op = col_tot

    style_banner(ws_op, 2, max_col_op, f"OPERATING SCHEDULE, CASH FLOW & DEBT WATERFALL ({spec.get('currency_unit', '$M')})")
    ws_op.column_dimensions["A"].width = 3
    ws_op.column_dimensions["B"].width = 46
    ws_op.column_dimensions["C"].width = 16
    for c in yr_cols:
        ws_op.column_dimensions[get_column_letter(c)].width = 14
    ws_op.column_dimensions[get_column_letter(col_tot)].width = 16

    r = 4
    style_section(ws_op, r, max_col_op, "1. Key Model Assumptions & Financing Parameters (Inputs)")
    r += 1

    op_ref: Dict[str, str] = {}

    def add_param(label: str, val: Any, fmt: str, key: str, note: str = ""):
        nonlocal r
        set_cell(ws_op, r, 2, label, FONT_LABEL, border=THIN_BORDER)
        set_cell(ws_op, r, 3, val, FONT_INPUT, fmt=fmt, border=THIN_BORDER)
        op_ref[key] = f"$C${r}"
        if note:
            ws_op.merge_cells(start_row=r, start_column=4, end_row=r, end_column=max_col_op)
            set_cell(ws_op, r, 4, note, FONT_NOTE, align="left")
        ws_op.row_dimensions[r].height = 19
        r += 1

    add_param("Effective Cash Tax Rate", float(spec["tax_rate"]), FMT_PCT, "tax_rate", "Applied to positive EBT; zero tax floor on negative EBT")
    add_param("Entry Senior Debt ($M)", float(entry.get("senior_debt", 0.0)), FMT_CURR, "senior_debt_0", "Opening senior debt; cash interest fixed on opening + discrete mid-hold debt changes (zero circularity)")
    add_param("Senior Cash Sweep % of Positive FCF", float(entry.get("senior_sweep_pct", 0.0)), FMT_PCT, "sweep_pct", "0% = bullet debt accumulating cash; 50% = capped sweep; 100% = full sweep of principal")
    add_param("Entry Subordinated PIK / Seller VLN ($M)", float(entry.get("sub_pik_debt", 0.0)), FMT_CURR, "sub_pik_0", entry.get("sub_pik_label", "Subordinated PIK Debt"))
    add_param("Subordinated PIK Annual Coupon", float(entry.get("sub_pik_rate", 0.0)), FMT_PCT, "sub_pik_rate", f"Compounding basis: {entry.get('sub_pik_compounding', 'compound')} (non-deductible for cash taxes)")
    add_param("Trapped / Minimum Operating Cash ($M)", float(entry.get("trapped_cash_entry", 0.0)), FMT_CURR, "trapped_cash", "Cannot sweep debt during hold")
    add_param("Trapped Cash Recovered at Exit (1=Yes, 0=No)", 1 if entry.get("trapped_cash_recovered_at_exit", False) else 0, FMT_INT, "trapped_recov", "0 = delivered to next buyer for $0 exit equity credit")
    add_param("One-Time Cash Costs Tax Deductible (1=Yes, 0=No)", 1 if op.get("one_time_tax_deductible", False) else 0, FMT_INT, "ot_ded", "1 = reduces taxable EBT; 0 = after-tax cash item")
    add_param("Maintenance Leverage Covenant Max (x)",
              float(cure_cfg.get("covenant_max_leverage", 0.0)) if cure_enabled else 0.0,
              FMT_MULT, "cov_max",
              f"Basis: {cure_cfg.get('covenant_basis', 'net').upper()} Debt / EBITDA" if cure_enabled else "Disabled (0.00x = no maintenance leverage covenant)")
    add_param("Equity Cure Reduces Interest-Bearing Debt (1=Yes, 0=No)",
              (1 if cure_cfg.get("cure_reduces_interest_debt", True) else 0) if cure_enabled else 0,
              FMT_INT, "cure_red_int", "If 1, equity cure reduces senior interest base in subsequent years")
    add_param("Earnout EBITDA Hurdle ($M)",
              float(earnout_cfg.get("ebitda_hurdle", 0.0)) if earnout_enabled else 0.0,
              FMT_CURR, "earnout_hurdle", "Triggered if test-year Total EBITDA >= Hurdle" if earnout_enabled else "Disabled ($0 = no earnout)")
    add_param("Earnout Payout Amount ($M)",
              float(earnout_cfg.get("payout_amount", 0.0)) if earnout_enabled else 0.0,
              FMT_CURR, "earnout_payout", "Paid from cash / increases net debt if triggered" if earnout_enabled else "Disabled ($0 = no earnout)")

    r += 1
    style_section(ws_op, r, max_col_op, "2. Annual Operating P&L & Levered Free Cash Flow")
    r += 1
    set_cell(ws_op, r, 2, "Line Item ($M)", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    set_cell(ws_op, r, 3, "Entry (Y0)", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    for idx, c in enumerate(yr_cols):
        set_cell(ws_op, r, c, f"Year {idx + 1}", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_op, r, col_tot, "Cumulative", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    ws_op.row_dimensions[r].height = 22
    r += 1

    row_map: Dict[str, int] = {}

    def col_l(c: int) -> str:
        return get_column_letter(c)

    def write_input_series(key: str, label: str, vals: List[float], fmt: str = FMT_CURR,
                           y0_val: Any = None, sum_total: bool = True):
        nonlocal r
        row_map[key] = r
        set_cell(ws_op, r, 2, label, FONT_LABEL, border=THIN_BORDER)
        if y0_val is not None:
            set_cell(ws_op, r, 3, y0_val, FONT_INPUT, fmt=fmt, border=THIN_BORDER)
        else:
            set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
        for idx, c in enumerate(yr_cols):
            set_cell(ws_op, r, c, float(vals[idx]), FONT_INPUT, fmt=fmt, border=THIN_BORDER)
        if sum_total:
            set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})", FONT_FORMULA, fmt=fmt, border=THIN_BORDER)
        else:
            set_cell(ws_op, r, col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
        ws_op.row_dimensions[r].height = 19
        r += 1

    if op.get("base_revenue"):
        write_input_series("rev", "Revenue", op["base_revenue"], FMT_CURR)

    ltm_op_ebitda = float(entry.get("ltm_operating_ebitda", entry["valuation_ebitda"]))
    write_input_series("core_ebitda", "Core Operating EBITDA", op["core_ebitda"], FMT_CURR, y0_val=ltm_op_ebitda)
    write_input_series("syn_tsa", op.get("synergy_or_tsa_label", "Synergies / SLB Rent / Standalone Drag"),
                       op.get("synergy_or_tsa_adj", [0.0] * n), FMT_CURR)
    write_input_series("bolton_ebitda", "Bolt-On Acquired EBITDA", op.get("bolton_ebitda", [0.0] * n), FMT_CURR)

    row_map["total_ebitda"] = r
    set_cell(ws_op, r, 2, "Total Operating EBITDA", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN)
    set_cell(ws_op, r, 3, f"=C{row_map['core_ebitda']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN)
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"={cl}{row_map['core_ebitda']}+{cl}{row_map['syn_tsa']}+{cl}{row_map['bolton_ebitda']}",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN)
    ws_op.row_dimensions[r].height = 20
    r += 1

    write_input_series("da", "Less: Depreciation & Amortization (D&A)", op["da"], FMT_CURR)
    write_input_series("stepup", "Less: 338(h)(10) Tax Step-Up Amortization", op.get("tax_stepup_amort", [0.0] * n), FMT_CURR)

    row_map["cash_int_pl"] = r
    set_cell(ws_op, r, 2, "Less: Senior Cash Interest Expense", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    write_input_series("one_time", op.get("one_time_label", "One-Time Cash Restructuring / Integration Items"),
                       op.get("one_time_cash_items", [0.0] * n), FMT_CURR)

    row_map["ebt"] = r
    set_cell(ws_op, r, 2, "Earnings Before Taxes (EBT)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, fill=SUBTOTAL_FILL, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        f_ebt = (
            f"={cl}{row_map['total_ebitda']}-{cl}{row_map['da']}-{cl}{row_map['stepup']}"
            f"-{cl}{row_map['cash_int_pl']}+IF({op_ref['ot_ded']}=1,{cl}{row_map['one_time']},0)"
        )
        set_cell(ws_op, r, c, f_ebt, FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["taxes"] = r
    set_cell(ws_op, r, 2, "Less: Cash Income Taxes", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"=MAX(0,{cl}{row_map['ebt']}*{op_ref['tax_rate']})", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    write_input_series("capex", "Less: Total Capital Expenditures (CapEx)", op["capex"], FMT_CURR)
    write_input_series("dnwc", op.get("delta_nwc_label", "Change in NWC / Deferred Revenue (+ Inflow)"),
                       op.get("delta_nwc_cash", [0.0] * n), FMT_CURR)

    row_map["fcf"] = r
    set_cell(ws_op, r, 2, "Levered Free Cash Flow (FCF)", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE, align="center")
    for c in yr_cols:
        cl = col_l(c)
        f_fcf = (
            f"={cl}{row_map['total_ebitda']}-{cl}{row_map['cash_int_pl']}-{cl}{row_map['taxes']}"
            f"-{cl}{row_map['capex']}+{cl}{row_map['dnwc']}+{cl}{row_map['one_time']}"
        )
        set_cell(ws_op, r, c, f_fcf, FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    ws_op.row_dimensions[r].height = 21
    r += 2

    # Block 3: Mid-Hold Events & Covenant Triggers
    style_section(ws_op, r, max_col_op, "3. Mid-Hold Discrete Events (Recap, Bolt-On, Earnout, Covenant Cure)")
    r += 1

    recap_yr = int(recap_cfg.get("year", 2)) if recap_cfg.get("enabled") else -1
    bolton_yr = int(bolton_cfg.get("year", 2)) if bolton_cfg.get("enabled") else -1
    cure_yr = int(cure_cfg.get("year", 2)) if cure_enabled else -1
    earnout_yr = int(earnout_cfg.get("year", 2)) if earnout_enabled else -1

    write_input_series("recap_new_debt", "Dividend Recap: Incremental Senior Debt Raised",
                       [float(recap_cfg.get("new_senior_debt_added", 0.0)) if (i + 1) == recap_yr else 0.0 for i in range(n)])
    write_input_series("recap_fees", "Dividend Recap: Transaction / Financing Fees",
                       [float(recap_cfg.get("recap_fees", 0.0)) if (i + 1) == recap_yr else 0.0 for i in range(n)])

    row_map["recap_cash_swept"] = r
    set_cell(ws_op, r, 2, "Dividend Recap: Accumulated Cash Swept", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["recap_div"] = r
    set_cell(ws_op, r, 2, "Dividend Recap: Net Distribution to Equity", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, fill=SUBTOTAL_FILL, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"=MAX(0,{cl}{row_map['recap_new_debt']}+{cl}{row_map['recap_cash_swept']}-{cl}{row_map['recap_fees']})",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    write_input_series("bolton_price", "Bolt-On Acquisition: Total Purchase Price",
                       [float(bolton_cfg.get("purchase_price", 0.0)) if (i + 1) == bolton_yr else 0.0 for i in range(n)])
    write_input_series("bolton_senior", "Bolt-On Acquisition: Incremental Senior Debt Funded",
                       [float(bolton_cfg.get("debt_funded", 0.0)) if (i + 1) == bolton_yr else 0.0 for i in range(n)])
    write_input_series("bolton_pik", "Bolt-On Acquisition: Incremental Sub PIK / Seller Note",
                       [float(bolton_cfg.get("sub_pik_funded", 0.0)) if (i + 1) == bolton_yr else 0.0 for i in range(n)])

    row_map["bolton_cash"] = r
    set_cell(ws_op, r, 2, "Bolt-On Acquisition: Cash Funded from Balance Sheet", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"={cl}{row_map['bolton_price']}-{cl}{row_map['bolton_senior']}-{cl}{row_map['bolton_pik']}",
                 FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    write_input_series("earnout_flag", "Earnout Test Year Flag (1=Test Year)",
                       [1.0 if (i + 1) == earnout_yr else 0.0 for i in range(n)], fmt=FMT_INT, sum_total=False)
    row_map["earnout_paid"] = r
    set_cell(ws_op, r, 2, "Contingent Earnout Paid (If EBITDA >= Hurdle)", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"=IF(AND({cl}{row_map['earnout_flag']}=1,{cl}{row_map['total_ebitda']}>={op_ref['earnout_hurdle']}),{op_ref['earnout_payout']},0)",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    write_input_series("cure_flag", "Maintenance Covenant Test Year Flag (1=Test Year)",
                       [1.0 if (i + 1) == cure_yr else 0.0 for i in range(n)], fmt=FMT_INT, sum_total=False)

    row_map["precure_debt"] = r
    set_cell(ws_op, r, 2, f"Pre-Cure Debt Tested ({cure_cfg.get('covenant_basis', 'net').upper()} Basis)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["max_allowed"] = r
    set_cell(ws_op, r, 2, "Max Covenant-Allowed Debt", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"=IF({cl}{row_map['cure_flag']}=1,{op_ref['cov_max']}*{cl}{row_map['total_ebitda']},0)",
                 FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["equity_cure"] = r
    set_cell(ws_op, r, 2, "Required Sponsor Equity Cure Injection", FONT_LABEL_BOLD, fill=WARN_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, fill=WARN_FILL, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"=IF({cl}{row_map['cure_flag']}=1,MAX(0,{cl}{row_map['precure_debt']}-{cl}{row_map['max_allowed']}),0)",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=WARN_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=WARN_FILL, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 20
    r += 2

    # Block 4: Debt & Cash Schedule
    style_section(ws_op, r, max_col_op, "4. Debt & Cash Schedule (Zero-Circularity Cash Interest)")
    r += 1

    write_input_series("sr_rate", "Senior Debt Cash Interest Rate", entry["senior_rate_schedule"], fmt=FMT_PCT, sum_total=False)

    row_map["int_base"] = r
    set_cell(ws_op, r, 2, "Interest-Bearing Senior Debt Base (Opening + Events)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, f"={op_ref['senior_debt_0']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    for idx, c in enumerate(yr_cols):
        if idx == 0:
            set_cell(ws_op, r, c, f"=C{r}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        else:
            prev = col_l(yr_cols[idx - 1])
            f_ib = (
                f"={prev}{r}+{prev}{row_map['recap_new_debt']}+{prev}{row_map['bolton_senior']}"
                f"-IF({op_ref['cure_red_int']}=1,{prev}{row_map['equity_cure']},0)"
            )
            set_cell(ws_op, r, c, f_ib, FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["cash_int_sched"] = r
    set_cell(ws_op, r, 2, "Senior Cash Interest Expense", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"={cl}{row_map['int_base']}*{cl}{row_map['sr_rate']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_op, row_map["cash_int_pl"], c, f"={cl}{r}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"=SUM({col_l(yr_cols[0])}{r}:{col_l(yr_cols[-1])}{r})", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, row_map["cash_int_pl"], col_tot, f"=SUM({col_l(yr_cols[0])}{row_map['cash_int_pl']}:{col_l(yr_cols[-1])}{row_map['cash_int_pl']})",
             FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["sr_beg"] = r
    set_cell(ws_op, r, 2, "Gross Senior Debt — Beginning", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["sr_sweep"] = r
    set_cell(ws_op, r, 2, "Less: Cash Sweep Prepayment of Senior Debt", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["sr_precure"] = r
    set_cell(ws_op, r, 2, "Gross Senior Debt — Pre-Cure (After Events & Sweep)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, f"={op_ref['senior_debt_0']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["sr_end"] = r
    set_cell(ws_op, r, 2, "Gross Senior Debt — Ending", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, f"={op_ref['senior_debt_0']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    for idx, c in enumerate(yr_cols):
        cl = col_l(c)
        prev = "C" if idx == 0 else col_l(yr_cols[idx - 1])
        set_cell(ws_op, row_map["sr_beg"], c, f"={prev}{row_map['sr_end']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_op, row_map["sr_sweep"], c,
                 f"=MIN({cl}{row_map['sr_beg']}+{cl}{row_map['recap_new_debt']}+{cl}{row_map['bolton_senior']},MAX(0,{cl}{row_map['fcf']})*{op_ref['sweep_pct']})",
                 FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_op, row_map["sr_precure"], c,
                 f"={cl}{row_map['sr_beg']}+{cl}{row_map['recap_new_debt']}+{cl}{row_map['bolton_senior']}-{cl}{row_map['sr_sweep']}",
                 FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_op, row_map["sr_end"], c,
                 f"={cl}{row_map['sr_precure']}-{cl}{row_map['equity_cure']}",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, row_map["sr_beg"], col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_op, row_map["sr_sweep"], col_tot, f"=SUM({col_l(yr_cols[0])}{row_map['sr_sweep']}:{col_l(yr_cols[-1])}{row_map['sr_sweep']})",
             FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, row_map["sr_precure"], col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_op, row_map["sr_end"], col_tot, f"={col_l(yr_cols[-1])}{row_map['sr_end']}",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)

    row_map["pik_beg"] = r
    set_cell(ws_op, r, 2, f"{entry.get('sub_pik_label', 'Subordinated PIK Debt')} — Beginning", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["pik_accr"] = r
    set_cell(ws_op, r, 2, "Plus: Annual PIK Interest Accretion (Non-Cash)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["pik_end"] = r
    set_cell(ws_op, r, 2, f"{entry.get('sub_pik_label', 'Subordinated PIK Debt')} — Ending", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, f"={op_ref['sub_pik_0']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    pik_is_simple = (entry.get("sub_pik_compounding", "compound") == "simple")
    for idx, c in enumerate(yr_cols):
        cl = col_l(c)
        prev = "C" if idx == 0 else col_l(yr_cols[idx - 1])
        set_cell(ws_op, row_map["pik_beg"], c, f"={prev}{row_map['pik_end']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        if pik_is_simple:
            set_cell(ws_op, row_map["pik_accr"], c, f"={op_ref['sub_pik_0']}*{op_ref['sub_pik_rate']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        else:
            set_cell(ws_op, row_map["pik_accr"], c, f"={cl}{row_map['pik_beg']}*{op_ref['sub_pik_rate']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_op, row_map["pik_end"], c, f"={cl}{row_map['pik_beg']}+{cl}{row_map['bolton_pik']}+{cl}{row_map['pik_accr']}",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, row_map["pik_beg"], col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_op, row_map["pik_accr"], col_tot, f"=SUM({col_l(yr_cols[0])}{row_map['pik_accr']}:{col_l(yr_cols[-1])}{row_map['pik_accr']})",
             FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, row_map["pik_end"], col_tot, f"={col_l(yr_cols[-1])}{row_map['pik_end']}",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)

    row_map["cash_beg"] = r
    set_cell(ws_op, r, 2, "Unrestricted Cash — Beginning", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["cash_prerecap"] = r
    set_cell(ws_op, r, 2, "Unrestricted Cash — Pre-Recap (After FCF, Bolt-On, Earnout)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, 0.0, FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["cash_end"] = r
    set_cell(ws_op, r, 2, "Unrestricted Cash — Ending (Negative = Revolver Draw)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_op, r, 3, 0.0, FONT_INPUT_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    sweep_all_cash = bool(recap_cfg.get("sweep_all_available_cash", False))
    for idx, c in enumerate(yr_cols):
        cl = col_l(c)
        prev = "C" if idx == 0 else col_l(yr_cols[idx - 1])
        set_cell(ws_op, row_map["cash_beg"], c, f"={prev}{row_map['cash_end']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_op, row_map["cash_prerecap"], c,
                 f"={cl}{row_map['cash_beg']}+({cl}{row_map['fcf']}-{cl}{row_map['sr_sweep']})-{cl}{row_map['bolton_cash']}-{cl}{row_map['earnout_paid']}",
                 FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
        if (idx + 1) == recap_yr:
            if sweep_all_cash:
                set_cell(ws_op, row_map["recap_cash_swept"], c, f"=MAX(0,{cl}{row_map['cash_prerecap']})", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
            else:
                set_cell(ws_op, row_map["recap_cash_swept"], c, float(recap_cfg.get("cash_swept_to_dividend", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
        else:
            set_cell(ws_op, row_map["recap_cash_swept"], c, 0.0, FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)

        set_cell(ws_op, row_map["cash_end"], c, f"={cl}{row_map['cash_prerecap']}-{cl}{row_map['recap_cash_swept']}",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)

        if cure_cfg.get("covenant_basis", "net") == "gross":
            f_pc = f"={cl}{row_map['sr_precure']}+{cl}{row_map['pik_end']}"
        else:
            f_pc = f"={cl}{row_map['sr_precure']}+{cl}{row_map['pik_end']}-{cl}{row_map['cash_end']}"
        set_cell(ws_op, row_map["precure_debt"], c, f_pc, FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)

    set_cell(ws_op, row_map["recap_cash_swept"], col_tot, f"=SUM({col_l(yr_cols[0])}{row_map['recap_cash_swept']}:{col_l(yr_cols[-1])}{row_map['recap_cash_swept']})",
             FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, row_map["precure_debt"], col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_op, row_map["cash_beg"], col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_op, row_map["cash_prerecap"], col_tot, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_op, row_map["cash_end"], col_tot, f"={col_l(yr_cols[-1])}{row_map['cash_end']}",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)

    row_map["gross_debt_end"] = r
    set_cell(ws_op, r, 2, "Total Gross Debt — Ending", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_op, r, 3, f"=C{row_map['sr_end']}+C{row_map['pik_end']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"={cl}{row_map['sr_end']}+{cl}{row_map['pik_end']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"={col_l(yr_cols[-1])}{r}", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19
    r += 1

    row_map["net_debt_end"] = r
    set_cell(ws_op, r, 2, "Ending Net Debt (Excl. Unrecovered Trapped Cash)", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_op, r, 3, f"=C{row_map['gross_debt_end']}-C{row_map['cash_end']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"={cl}{row_map['gross_debt_end']}-{cl}{row_map['cash_end']}-IF({op_ref['trapped_recov']}=1,{op_ref['trapped_cash']},0)",
                 FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_op, r, col_tot, f"={col_l(yr_cols[-1])}{r}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    ws_op.row_dimensions[r].height = 21
    r += 1

    row_map["net_lev"] = r
    set_cell(ws_op, r, 2, "Memo: Ending Net Leverage (Net Debt / Operating EBITDA)", FONT_NOTE, border=THIN_BORDER)
    set_cell(ws_op, r, 3, f"=IF(C{row_map['total_ebitda']}=0,0,C{row_map['net_debt_end']}/C{row_map['total_ebitda']})", FONT_FORMULA, fmt=FMT_MULT, border=THIN_BORDER)
    for c in yr_cols:
        cl = col_l(c)
        set_cell(ws_op, r, c, f"=IF({cl}{row_map['total_ebitda']}=0,0,{cl}{row_map['net_debt_end']}/{cl}{row_map['total_ebitda']})", FONT_FORMULA, fmt=FMT_MULT, border=THIN_BORDER)
    set_cell(ws_op, r, col_tot, f"={col_l(yr_cols[-1])}{r}", FONT_FORMULA, fmt=FMT_MULT, border=THIN_BORDER)
    ws_op.row_dimensions[r].height = 19

    ws_op.freeze_panes = "D18"

    # =========================================================================
    # TAB 3: Cap_Table_and_Returns
    # =========================================================================
    max_col_cap = max(7, 3 + n + 1)
    style_banner(ws_cap, 2, max_col_cap, "CAP TABLE, SOURCES & USES, EQUITY WATERFALL & SPONSOR RETURNS")
    ws_cap.column_dimensions["A"].width = 3
    ws_cap.column_dimensions["B"].width = 48
    ws_cap.column_dimensions["C"].width = 16
    for c in range(4, max_col_cap + 1):
        ws_cap.column_dimensions[get_column_letter(c)].width = 15

    cap_ref: Dict[str, str] = {}
    r = 4
    style_section(ws_cap, r, max_col_cap, "1. Entry Valuation & Sources and Uses (Year 0)")
    r += 1
    set_cell(ws_cap, r, 2, "Entry Uses ($M)", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    set_cell(ws_cap, r, 3, "Amount", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_cap, r, 5, "Entry Sources ($M)", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    set_cell(ws_cap, r, 6, "Amount", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_cap, r, 7, "% Sources", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    ws_cap.row_dimensions[r].height = 22
    r += 1

    r_su_start = r
    # If entry.ltm_operating_ebitda != valuation_ebitda (e.g. Cash EBITDA or Pro Forma QoE EBITDA), enter valuation_ebitda explicitly as input; else link to Operating_and_Debt!
    set_cell(ws_cap, r, 2, f"Entry Valuation EBITDA ({entry.get('valuation_basis_label', 'LTM EBITDA')})", FONT_LABEL, border=THIN_BORDER)
    if abs(ltm_op_ebitda - float(entry["valuation_ebitda"])) > 1e-9:
        set_cell(ws_cap, r, 3, float(entry["valuation_ebitda"]), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    else:
        set_cell(ws_cap, r, 3, f"=Operating_and_Debt!C{row_map['core_ebitda']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["entry_val_ebitda"] = f"C{r}"
    set_cell(ws_cap, r, 5, "Senior Debt", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 6, f"=Operating_and_Debt!{op_ref['senior_debt_0']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["src_senior"] = f"F{r}"
    ws_cap.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_cap, r, 2, "Entry EV / EBITDA Multiple", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 3, float(entry["entry_multiple"]), FONT_INPUT, fmt=FMT_MULT, border=THIN_BORDER)
    cap_ref["entry_mult"] = f"C{r}"
    set_cell(ws_cap, r, 5, entry.get("sub_pik_label", "Subordinated PIK / Seller VLN"), FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 6, f"=Operating_and_Debt!{op_ref['sub_pik_0']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["src_pik"] = f"F{r}"
    ws_cap.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_cap, r, 2, "Purchase Enterprise Value (Entry EV)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_cap, r, 3, f"={cap_ref['entry_val_ebitda']}*{cap_ref['entry_mult']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    cap_ref["entry_ev"] = f"C{r}"
    set_cell(ws_cap, r, 5, "Day-1 Sale-Leaseback Proceeds", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 6, float(entry.get("sale_leaseback_proceeds", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["src_slb"] = f"F{r}"
    ws_cap.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_cap, r, 2, "Working Capital Peg True-Up (+ Injection / - Credit)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 3, float(entry.get("wc_peg_injection", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["use_wc_peg"] = f"C{r}"
    set_cell(ws_cap, r, 5, "Management Rollover Equity", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 6, float(entry.get("mgmt_rollover_equity", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["src_rollover"] = f"F{r}"
    ws_cap.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_cap, r, 2, "Minimum / Trapped Cash Funded at Close", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 3, f"=Operating_and_Debt!{op_ref['trapped_cash']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["use_trapped"] = f"C{r}"
    set_cell(ws_cap, r, 5, "Sponsor Preferred Equity", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 6, float(entry.get("sponsor_pref_principal", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["src_pref"] = f"F{r}"
    ws_cap.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_cap, r, 2, "Upfront Transaction & Financing Fees", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_cap, r, 3, float(entry.get("upfront_fees", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    cap_ref["use_fees"] = f"C{r}"
    set_cell(ws_cap, r, 5, "Sponsor Common Equity (Plug)", FONT_LABEL, border=THIN_BORDER)
    cap_ref["src_spon_common"] = f"F{r}"
    ws_cap.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_cap, r, 2, "Total Entry Uses", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_cap, r, 3, f"=SUM({cap_ref['entry_ev']}:{cap_ref['use_fees']})", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    cap_ref["total_uses"] = f"C{r}"

    spon_com_row = int(cap_ref["src_spon_common"][1:])
    set_cell(ws_cap, spon_com_row, 6, f"={cap_ref['total_uses']}-SUM(F{r_su_start}:F{spon_com_row - 1})", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)

    set_cell(ws_cap, r, 5, "Total Entry Sources", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_cap, r, 6, f"=SUM(F{r_su_start}:F{spon_com_row})", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    cap_ref["total_sources"] = f"F{r}"
    set_cell(ws_cap, r, 7, f"=IF({cap_ref['total_sources']}=0,0,1)", FONT_FORMULA_BOLD, fmt=FMT_PCT, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    for rr in range(r_su_start, spon_com_row + 1):
        set_cell(ws_cap, rr, 7, f"=IF({cap_ref['total_sources']}=0,0,F{rr}/{cap_ref['total_sources']})", FONT_FORMULA, fmt=FMT_PCT, border=THIN_BORDER)
    ws_cap.row_dimensions[r].height = 21
    r += 1

    set_cell(ws_cap, r, 2, "Total Sponsor Entry Equity (Pref + Common)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_cap, r, 3, f"={cap_ref['src_pref']}+{cap_ref['src_spon_common']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    cap_ref["sponsor_entry_eq"] = f"C{r}"
    set_cell(ws_cap, r, 5, "Total Entry Equity (Sponsor + Rollover)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_cap, r, 6, f"={cap_ref['sponsor_entry_eq']}+{cap_ref['src_rollover']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    cap_ref["total_entry_eq"] = f"F{r}"
    set_cell(ws_cap, r, 7, f"={cap_ref['sponsor_entry_eq']}/{cap_ref['total_entry_eq']}", FONT_FORMULA_BOLD, fmt=FMT_PCT, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    cap_ref["sponsor_pro_rata"] = f"G{r}"
    ws_cap.row_dimensions[r].height = 20
    r += 2

    # Block 2: Exit Valuation & Distributable Equity
    style_section(ws_cap, r, max_col_cap, f"2. Exit Enterprise Value & Distributable Equity (Year {n})")
    r += 1
    last_yr_col = col_l(yr_cols[-1])

    def add_cap_row(label: str, val: Any, font=FONT_FORMULA, fmt: str = FMT_CURR, key: Optional[str] = None,
                    fill=None, border=THIN_BORDER, note: str = ""):
        nonlocal r
        set_cell(ws_cap, r, 2, label, FONT_LABEL_BOLD if font in (FONT_FORMULA_BOLD, FONT_INPUT_BOLD, FONT_LINK_BOLD) else FONT_LABEL, fill=fill, border=border)
        set_cell(ws_cap, r, 3, val, font, fmt=fmt, fill=fill, border=border)
        if key:
            cap_ref[key] = f"C{r}"
        if note:
            ws_cap.merge_cells(start_row=r, start_column=4, end_row=r, end_column=max_col_cap)
            set_cell(ws_cap, r, 4, note, FONT_NOTE, align="left")
        ws_cap.row_dimensions[r].height = 19
        r += 1

    add_cap_row(f"Year {n} Operating EBITDA", f"=Operating_and_Debt!{last_yr_col}{row_map['total_ebitda']}", FONT_LINK, FMT_CURR, "exit_op_ebitda")
    if bool(exit_cfg.get("exit_ebitda_link_dnwc", False)):
        add_cap_row("Exit Valuation EBITDA Adjustment (Linked Year-N ΔDefRev)",
                    f"=Operating_and_Debt!{last_yr_col}{row_map['dnwc']}", FONT_LINK, FMT_CURR, "exit_ebitda_adj",
                    note="Dynamically linked to Year-N ΔDeferred Revenue on Operating_and_Debt")
    else:
        add_cap_row("Exit Valuation EBITDA Adjustment (e.g. Cash EBITDA / DefRev)",
                    float(exit_cfg.get("exit_ebitda_adjustment", 0.0)), FONT_INPUT, FMT_CURR, "exit_ebitda_adj")

    add_cap_row(f"Exit Valuation EBITDA ({exit_cfg.get('exit_ebitda_label', f'Year {n} EBITDA')})", f"={cap_ref['exit_op_ebitda']}+{cap_ref['exit_ebitda_adj']}",
                FONT_FORMULA_BOLD, FMT_CURR, "exit_val_ebitda", fill=SUBTOTAL_FILL)
    add_cap_row("Exit EV / EBITDA Multiple", float(exit_cfg["exit_multiple"]), FONT_INPUT, FMT_MULT, "exit_mult")
    add_cap_row("Exit Enterprise Value (Exit EV)", f"={cap_ref['exit_val_ebitda']}*{cap_ref['exit_mult']}",
                FONT_FORMULA_BOLD, FMT_CURR, "exit_ev", fill=SUBTOTAL_FILL)
    add_cap_row("Plus: Residual 338(h)(10) Tax Shield Value", float(exit_cfg.get("residual_tax_shield_value", 0.0)), FONT_INPUT, FMT_CURR, "res_tax_shield")
    add_cap_row("Less: Ending Gross Senior Debt", f"=-Operating_and_Debt!{last_yr_col}{row_map['sr_end']}", FONT_LINK, FMT_CURR, "exit_sr_debt")
    add_cap_row("Less: Ending Subordinated PIK / Seller VLN", f"=-Operating_and_Debt!{last_yr_col}{row_map['pik_end']}", FONT_LINK, FMT_CURR, "exit_pik_debt")
    add_cap_row("Plus: Ending Unrestricted Cash (Negative = Revolver)", f"=Operating_and_Debt!{last_yr_col}{row_map['cash_end']}", FONT_LINK, FMT_CURR, "exit_cash")
    add_cap_row("Plus: Recovered Trapped Cash at Exit", f"=IF(Operating_and_Debt!{op_ref['trapped_recov']}=1,Operating_and_Debt!{op_ref['trapped_cash']},0)",
                FONT_LINK, FMT_CURR, "exit_recov_trapped")
    coc_pct = float(exit_cfg.get("coc_breakage_pct", 0.0))
    if coc_pct > 0:
        add_cap_row("Change-of-Control Breakage Penalty Rate (% of Senior Debt)", coc_pct, FONT_INPUT, FMT_PCT, "coc_rate")
        add_cap_row("Less: Change-of-Control Debt Breakage Penalty",
                    f"={cap_ref['exit_sr_debt']}*{cap_ref['coc_rate']}", FONT_FORMULA, FMT_CURR, "exit_coc",
                    note="Dynamically linked to Ending Gross Senior Debt × Breakage %")
    else:
        add_cap_row("Less: Change-of-Control Debt Breakage Penalty", -float(exit_cfg.get("coc_breakage_penalty", 0.0)), FONT_INPUT, FMT_CURR, "exit_coc")
    add_cap_row("Less: Exit Advisory Fees", -float(exit_cfg.get("exit_fees", 0.0)), FONT_INPUT, FMT_CURR, "exit_fees")
    if coc_pct > 0:
        f_dist_eq = (
            f"=MAX(0,SUM({cap_ref['exit_ev']}:{cap_ref['exit_recov_trapped']})"
            f"+{cap_ref['exit_coc']}+{cap_ref['exit_fees']})"
        )
    else:
        f_dist_eq = f"=MAX(0,SUM({cap_ref['exit_ev']}:{cap_ref['exit_fees']}))"
    add_cap_row("Total Distributable Exit Equity (Pre-Waterfall)",
                f_dist_eq,
                FONT_FORMULA_BOLD, FMT_CURR, "dist_exit_eq", fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    r += 1

    # Block 3: Cap Table Waterfall
    style_section(ws_cap, r, max_col_cap, "3. Exit Equity Waterfall (Preferred -> Management Options/MIP -> Common Split)")
    r += 1

    pref_rate = float(entry.get("sponsor_pref_rate", 0.0))
    pref_part = bool(entry.get("sponsor_pref_participating", False))
    pref_simple = (entry.get("sponsor_pref_compounding", "compound") == "simple")
    inc_type = wf.get("incentive_type", "none")
    mip_base_basis = wf.get("mip_base_basis", "total_common_entry")
    recap_counts = bool(recap_cfg.get("counts_toward_mip_hurdle", True))

    add_cap_row("Sponsor Preferred Annual PIK Rate", pref_rate, FONT_INPUT, FMT_PCT, "pref_rate",
                note=f"Structure: {'Participating' if pref_part else 'Non-Participating'} ({'Simple' if pref_simple else 'Compounded'})")
    if pref_simple:
        f_accr_pref = f"={cap_ref['src_pref']}*(1+{cap_ref['pref_rate']}*{n})"
    else:
        f_accr_pref = f"={cap_ref['src_pref']}*((1+{cap_ref['pref_rate']})^{n})"
    add_cap_row(f"Accrued Sponsor Preferred Balance at Year {n}", f_accr_pref, FONT_FORMULA, FMT_CURR, "accrued_pref")

    if mip_base_basis == "total_entry_equity_incl_fees":
        f_mip_base = f"={cap_ref['total_entry_eq']}"
    else:
        f_mip_base = f"=MAX(0,{cap_ref['total_entry_eq']}-{cap_ref['use_fees']})"
    add_cap_row("Management Incentive Hurdle Base Equity", f_mip_base, FONT_FORMULA, FMT_CURR, "mip_base",
                note=f"Incentive Type: {inc_type} (Basis: {mip_base_basis})")

    tot_col_l = col_l(col_tot)
    if recap_counts:
        f_div_mip = f"=Operating_and_Debt!{tot_col_l}{row_map['recap_div']}"
    else:
        f_div_mip = 0.0
    add_cap_row("Mid-Hold Dividends Counted Toward MIP Hurdle", f_div_mip, FONT_LINK if recap_counts else FONT_INPUT, FMT_CURR, "div_for_mip")

    if float(entry.get("sponsor_pref_principal", 0.0)) > 0 and pref_part:
        add_cap_row("Participating Pref Senior Payout", f"=MIN({cap_ref['dist_exit_eq']},{cap_ref['accrued_pref']})",
                    FONT_FORMULA_BOLD, FMT_CURR, "part_pref_pay")
        add_cap_row("Remaining Common Pool (Pre-MIP)", f"=MAX(0,{cap_ref['dist_exit_eq']}-{cap_ref['part_pref_pay']})",
                    FONT_FORMULA, FMT_CURR, "mip_eval_pool")
    else:
        add_cap_row("Participating Pref Senior Payout", 0.0, FONT_INPUT, FMT_CURR, "part_pref_pay")
        add_cap_row("As-Converted Common Pool (Pre-MIP)", f"={cap_ref['dist_exit_eq']}", FONT_FORMULA, FMT_CURR, "mip_eval_pool")

    if inc_type == "tsm_options":
        t1_pct = float(wf.get("tsm_option_pct", 0.0))
        t1_from = float(wf.get("tsm_strike_multiple", 1.0))
        add_cap_row("TSM Option Pool % (Fully Diluted, Above Strike)", t1_pct, FONT_INPUT, FMT_PCT, "mip_t1_pct")
        add_cap_row("TSM Option Strike Hurdle Multiple", t1_from, FONT_INPUT, FMT_MULT, "mip_t1_from")
        f_t1 = f"={cap_ref['mip_t1_pct']}*MAX(0,({cap_ref['mip_eval_pool']}+{cap_ref['div_for_mip']})-{cap_ref['mip_t1_from']}*{cap_ref['mip_base']})"
        f_t2 = 0.0
    elif inc_type == "ratcheting_mip":
        tiers = wf.get("mip_tiers", [])
        t1 = tiers[0] if len(tiers) >= 1 else {"from_moic": 1.0, "to_moic": 2.0, "share": 0.0}
        t2 = tiers[1] if len(tiers) >= 2 else {"from_moic": 2.0, "to_moic": None, "share": 0.0}
        add_cap_row("MIP Tier 1 Share %", float(t1["share"]), FONT_INPUT, FMT_PCT, "mip_t1_pct",
                    note=f"From {t1['from_moic']}x to {t1.get('to_moic', 'Unlimited')}x")
        add_cap_row("MIP Tier 2 Ratchet Share %", float(t2["share"]), FONT_INPUT, FMT_PCT, "mip_t2_pct",
                    note=f"Above {t2['from_moic']}x")
        if t1.get("to_moic") is None:
            f_t1 = f"={cap_ref['mip_t1_pct']}*MAX(0,({cap_ref['mip_eval_pool']}+{cap_ref['div_for_mip']})-{float(t1['from_moic'])}*{cap_ref['mip_base']})"
        else:
            f_t1 = f"={cap_ref['mip_t1_pct']}*MAX(0,MIN({cap_ref['mip_eval_pool']}+{cap_ref['div_for_mip']},{float(t1['to_moic'])}*{cap_ref['mip_base']})-{float(t1['from_moic'])}*{cap_ref['mip_base']})"
        if t2.get("to_moic") is None:
            f_t2 = f"={cap_ref['mip_t2_pct']}*MAX(0,({cap_ref['mip_eval_pool']}+{cap_ref['div_for_mip']})-{float(t2['from_moic'])}*{cap_ref['mip_base']})"
        else:
            f_t2 = f"={cap_ref['mip_t2_pct']}*MAX(0,MIN({cap_ref['mip_eval_pool']}+{cap_ref['div_for_mip']},{float(t2['to_moic'])}*{cap_ref['mip_base']})-{float(t2['from_moic'])}*{cap_ref['mip_base']})"
    else:
        f_t1 = 0.0
        f_t2 = 0.0

    add_cap_row("Management Incentive Tier 1 Proceeds", f_t1, FONT_FORMULA if isinstance(f_t1, str) else FONT_INPUT, FMT_CURR, "mip_t1_val")
    add_cap_row("Management Incentive Tier 2 Ratchet Proceeds", f_t2, FONT_FORMULA if isinstance(f_t2, str) else FONT_INPUT, FMT_CURR, "mip_t2_val")
    add_cap_row("Total Tentative Options / MIP Pool", f"=MIN({cap_ref['mip_eval_pool']},{cap_ref['mip_t1_val']}+{cap_ref['mip_t2_val']})",
                FONT_FORMULA, FMT_CURR, "mip_tentative")

    if float(entry.get("sponsor_pref_principal", 0.0)) > 0 and pref_part:
        add_cap_row("Actual Management Options / MIP Payout", f"={cap_ref['mip_tentative']}", FONT_FORMULA_BOLD, FMT_CURR, "actual_mip")
        add_cap_row("Net Common Equity Available", f"=MAX(0,{cap_ref['mip_eval_pool']}-{cap_ref['actual_mip']})", FONT_FORMULA, FMT_CURR, "net_common")
        add_cap_row("Sponsor Total Exit Proceeds (Pref + Common Share)",
                    f"={cap_ref['part_pref_pay']}+{cap_ref['net_common']}*{cap_ref['sponsor_pro_rata']}",
                    FONT_FORMULA_BOLD, FMT_CURR, "sponsor_exit", fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_THIN)
        add_cap_row("Management Rollover Exit Proceeds",
                    f"={cap_ref['net_common']}*(1-{cap_ref['sponsor_pro_rata']})",
                    FONT_FORMULA_BOLD, FMT_CURR, "rollover_exit", fill=SUBTOTAL_FILL)
    else:
        add_cap_row("Sponsor As-Converted Common Share", f"=MAX(0,{cap_ref['dist_exit_eq']}-{cap_ref['mip_tentative']})*{cap_ref['sponsor_pro_rata']}",
                    FONT_FORMULA, FMT_CURR, "spon_as_conv")
        add_cap_row("Sponsor Non-Participating Pref Option", f"=MIN({cap_ref['dist_exit_eq']},{cap_ref['accrued_pref']})",
                    FONT_FORMULA, FMT_CURR, "spon_pref_opt")
        add_cap_row("Sponsor Total Exit Proceeds (Max of Pref or As-Converted)",
                    f"=MAX({cap_ref['spon_pref_opt']},{cap_ref['spon_as_conv']})",
                    FONT_FORMULA_BOLD, FMT_CURR, "sponsor_exit", fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_THIN)
        add_cap_row("Actual Management Options / MIP Payout",
                    f"=IF({cap_ref['spon_pref_opt']}>{cap_ref['spon_as_conv']},0,{cap_ref['mip_tentative']})",
                    FONT_FORMULA_BOLD, FMT_CURR, "actual_mip")
        add_cap_row("Management Rollover Exit Proceeds",
                    f"=MAX(0,{cap_ref['dist_exit_eq']}-{cap_ref['sponsor_exit']}-{cap_ref['actual_mip']})",
                    FONT_FORMULA_BOLD, FMT_CURR, "rollover_exit", fill=SUBTOTAL_FILL)

    add_cap_row("Waterfall Reconciliation Check (Must = $0.00)",
                f"={cap_ref['sponsor_exit']}+{cap_ref['rollover_exit']}+{cap_ref['actual_mip']}-{cap_ref['dist_exit_eq']}",
                FONT_FORMULA_BOLD, FMT_CURR_EXACT, "wf_check", fill=PASS_FILL)
    r += 1

    # Block 4: Cash Flow Schedule & Returns
    style_section(ws_cap, r, max_col_cap, "4. Equity Cash Flow Schedule & Institutional Returns (Live IRR / XIRR)")
    r += 1

    cf_cols = [3 + i for i in range(n + 1)]
    cf_tot_col = 3 + n + 1
    set_cell(ws_cap, r, 2, "Cash Flow Line ($M)", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    for idx, c in enumerate(cf_cols):
        set_cell(ws_cap, r, c, f"Year {idx}", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_cap, r, cf_tot_col, "Total", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    ws_cap.row_dimensions[r].height = 22
    r += 1

    r_dates = r
    set_cell(ws_cap, r, 2, "Cash Flow Date (Annual Anniversary)", FONT_NOTE, border=THIN_BORDER)
    base_year = 2026
    for idx, c in enumerate(cf_cols):
        dt = datetime.date(base_year + idx, 12, 31)
        set_cell(ws_cap, r, c, dt, FONT_INPUT, fmt="yyyy-mm-dd", border=THIN_BORDER)
    set_cell(ws_cap, r, cf_tot_col, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    ws_cap.row_dimensions[r].height = 19
    r += 1

    r_gross_cf = r
    set_cell(ws_cap, r, 2, "Total Gross Equity Cash Flows (Pre-Waterfall)", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_cap, r, cf_cols[0], f"=-{cap_ref['total_entry_eq']}", FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    for i in range(n):
        c = cf_cols[i + 1]
        op_c = col_l(yr_cols[i])
        if i < n - 1:
            f_cf = f"=Operating_and_Debt!{op_c}{row_map['recap_div']}-Operating_and_Debt!{op_c}{row_map['equity_cure']}"
        else:
            f_cf = f"=Operating_and_Debt!{op_c}{row_map['recap_div']}-Operating_and_Debt!{op_c}{row_map['equity_cure']}+{cap_ref['dist_exit_eq']}"
        set_cell(ws_cap, r, c, f_cf, FONT_FORMULA, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_cap, r, cf_tot_col, f"=SUM({col_l(cf_cols[0])}{r}:{col_l(cf_cols[-1])}{r})", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    ws_cap.row_dimensions[r].height = 19
    r += 1

    r_spon_cf = r
    set_cell(ws_cap, r, 2, "Sponsor Net Cash Flows", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_THIN)
    set_cell(ws_cap, r, cf_cols[0], f"=-{cap_ref['sponsor_entry_eq']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_THIN)
    for i in range(n):
        c = cf_cols[i + 1]
        op_c = col_l(yr_cols[i])
        if i < n - 1:
            f_cf = f"=Operating_and_Debt!{op_c}{row_map['recap_div']}*{cap_ref['sponsor_pro_rata']}-Operating_and_Debt!{op_c}{row_map['equity_cure']}"
        else:
            f_cf = f"=Operating_and_Debt!{op_c}{row_map['recap_div']}*{cap_ref['sponsor_pro_rata']}-Operating_and_Debt!{op_c}{row_map['equity_cure']}+{cap_ref['sponsor_exit']}"
        set_cell(ws_cap, r, c, f_cf, FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_THIN)
    set_cell(ws_cap, r, cf_tot_col, f"=SUM({col_l(cf_cols[0])}{r}:{col_l(cf_cols[-1])}{r})", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_THIN)
    ws_cap.row_dimensions[r].height = 20
    r += 2

    gross_range = f"{col_l(cf_cols[0])}{r_gross_cf}:{col_l(cf_cols[-1])}{r_gross_cf}"
    spon_range = f"{col_l(cf_cols[0])}{r_spon_cf}:{col_l(cf_cols[-1])}{r_spon_cf}"
    date_range = f"{col_l(cf_cols[0])}{r_dates}:{col_l(cf_cols[-1])}{r_dates}"

    add_cap_row("Total Gross Equity Invested (Entry + Equity Cures)",
                f"={cap_ref['total_entry_eq']}+Operating_and_Debt!{tot_col_l}{row_map['equity_cure']}",
                FONT_FORMULA, FMT_CURR, "gross_inv")
    add_cap_row("Total Gross Equity Proceeds (Exit + Dividends)",
                f"={cap_ref['dist_exit_eq']}+Operating_and_Debt!{tot_col_l}{row_map['recap_div']}",
                FONT_FORMULA, FMT_CURR, "gross_proc")
    add_cap_row("Gross Deal MOIC (Post-Fees, Pre-Dilution)",
                f"=IF({cap_ref['gross_inv']}=0,0,{cap_ref['gross_proc']}/{cap_ref['gross_inv']})",
                FONT_FORMULA_BOLD, FMT_MULT, "gross_moic", fill=SUBTOTAL_FILL)
    add_cap_row("Gross Deal IRR",
                f"=IF({cap_ref['gross_proc']}<=0,-1,IRR({gross_range}))",
                FONT_FORMULA_BOLD, FMT_PCT, "gross_irr", fill=SUBTOTAL_FILL)

    add_cap_row("Sponsor Total Invested Capital (Entry + Equity Cures)",
                f"={cap_ref['sponsor_entry_eq']}+Operating_and_Debt!{tot_col_l}{row_map['equity_cure']}",
                FONT_FORMULA, FMT_CURR, "spon_inv")
    add_cap_row("Sponsor Total Net Proceeds (Exit + Sponsor Dividends)",
                f"={cap_ref['sponsor_exit']}+Operating_and_Debt!{tot_col_l}{row_map['recap_div']}*{cap_ref['sponsor_pro_rata']}",
                FONT_FORMULA, FMT_CURR, "spon_proc")
    add_cap_row("SPONSOR NET MOIC",
                f"=IF({cap_ref['spon_inv']}=0,0,{cap_ref['spon_proc']}/{cap_ref['spon_inv']})",
                FONT_FORMULA_BOLD, FMT_MULT, "spon_moic", fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    add_cap_row("SPONSOR NET IRR (Annual IRR)",
                f"=IF({cap_ref['spon_proc']}<=0,-1,IRR({spon_range}))",
                FONT_FORMULA_BOLD, FMT_PCT, "spon_irr", fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    add_cap_row("Sponsor Net XIRR (Exact Date Cross-Check)",
                f"=IF({cap_ref['spon_proc']}<=0,-1,XIRR({spon_range},{date_range}))",
                FONT_FORMULA, FMT_PCT, "spon_xirr")
    add_cap_row("Management Rollover MOIC (0.00x if No Rollover)",
                f"=IF({cap_ref['src_rollover']}=0,0,({cap_ref['rollover_exit']}+Operating_and_Debt!{tot_col_l}{row_map['recap_div']}*(1-{cap_ref['sponsor_pro_rata']}))/{cap_ref['src_rollover']})",
                FONT_FORMULA, FMT_MULT, "rollover_moic")

    # =========================================================================
    # TAB 4: Value_Creation_Bridge (v2: SLB Rent Carve-Out & Recap Fees in Leakage)
    # =========================================================================
    style_banner(ws_vc, 2, 5, "SOURCES OF VALUE CREATION BRIDGE (EXACT $0.00 RECONCILIATION)")
    ws_vc.column_dimensions["A"].width = 3
    ws_vc.column_dimensions["B"].width = 56
    ws_vc.column_dimensions["C"].width = 16
    ws_vc.column_dimensions["D"].width = 16
    ws_vc.column_dimensions["E"].width = 38

    vc_ref: Dict[str, str] = {}
    r = 4
    style_section(ws_vc, r, 5, "1. Gross Equity Value Creation Bridge (Entry Total Equity -> Exit Total Equity)")
    r += 1
    set_cell(ws_vc, r, 2, "Value Creation Driver", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    set_cell(ws_vc, r, 3, "Value ($M)", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_vc, r, 4, "% of Gross VC", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_vc, r, 5, "Formula / Attribution Note", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    ws_vc.row_dimensions[r].height = 22
    r += 1

    bolton_entry_ebitda_val = float(bolton_cfg.get("bolton_entry_ebitda", 0.0)) if bolton_cfg.get("enabled") else 0.0
    r_be_memo = r
    set_cell(ws_vc, r, 2, "Memo Input: Bolt-On Acquired Entry EBITDA ($M)", FONT_NOTE, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, bolton_entry_ebitda_val, FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_vc, r, 4, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_vc, r, 5, "Separates Organic EBITDA Growth vs. Bolt-On M&A", FONT_NOTE, border=THIN_BORDER, align="left")
    ws_vc.row_dimensions[r].height = 19
    r += 1

    r_slb_rent_memo = r
    set_cell(ws_vc, r, 2, "Memo Input: Day-1 SLB Annual Fixed Rent ($M)", FONT_NOTE, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, float(entry.get("sale_leaseback_annual_rent", 0.0)), FONT_INPUT, fmt=FMT_CURR, border=THIN_BORDER)
    set_cell(ws_vc, r, 4, "-", FONT_NOTE, border=THIN_BORDER, align="center")
    set_cell(ws_vc, r, 5, "Isolates Pre-SLB Organic Growth vs. SLB Rent Carve-Out", FONT_NOTE, border=THIN_BORDER, align="left")
    ws_vc.row_dimensions[r].height = 19
    r += 1

    vc_rows = [
        ("organic_ebitda", "Organic EBITDA Growth (at Entry Multiple)",
         f"=(Cap_Table_and_Returns!{cap_ref['exit_val_ebitda']}+C{r_slb_rent_memo}-Cap_Table_and_Returns!{cap_ref['entry_val_ebitda']}-C{r_be_memo})*Cap_Table_and_Returns!{cap_ref['entry_mult']}",
         "(Exit Val EBITDA + SLB Rent - Entry Val EBITDA - Bolt-On) × Entry Mult"),
        ("slb_rent_drag", "Less: Capitalized Day-1 SLB Rent Carve-Out (at Entry Mult)",
         f"=-C{r_slb_rent_memo}*Cap_Table_and_Returns!{cap_ref['entry_mult']}",
         "Pairs with Day-1 SLB Proceeds below to show Net SLB Arbitrage"),
        ("bolton_ebitda", "Bolt-On Acquired EBITDA (at Entry Multiple)",
         f"=C{r_be_memo}*Cap_Table_and_Returns!{cap_ref['entry_mult']}",
         "Acquired Bolt-On EBITDA × Platform Entry Multiple"),
        ("mult_shift", "Multiple Expansion / (Contraction)",
         f"=(Cap_Table_and_Returns!{cap_ref['exit_mult']}-Cap_Table_and_Returns!{cap_ref['entry_mult']})*Cap_Table_and_Returns!{cap_ref['exit_val_ebitda']}",
         "(Exit Mult - Entry Mult) × Exit Val EBITDA"),
    ]
    for key, lbl, fml, note in vc_rows:
        set_cell(ws_vc, r, 2, lbl, FONT_LABEL, border=THIN_BORDER)
        set_cell(ws_vc, r, 3, fml, FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_vc, r, 5, note, FONT_NOTE, border=THIN_BORDER, align="left")
        vc_ref[key] = f"C{r}"
        ws_vc.row_dimensions[r].height = 20
        r += 1

    set_cell(ws_vc, r, 2, "Subtotal: Enterprise Value Change (Exit EV - Entry EV)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN)
    set_cell(ws_vc, r, 3, f"=SUM({vc_ref['organic_ebitda']}:{vc_ref['mult_shift']})", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN)
    set_cell(ws_vc, r, 5, "Reconciles identically to Exit EV - Entry EV", FONT_NOTE, fill=SUBTOTAL_FILL, border=TOP_THIN_BOTTOM_THIN, align="left")
    vc_ref["delta_ev"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 20
    r += 1

    # Pure operating deleveraging & cash generation (excludes recap fees & deferred earnout which sit in Structural Leakage!)
    f_delev = (
        f"=(Operating_and_Debt!C{row_map['gross_debt_end']}-Operating_and_Debt!{last_yr_col}{row_map['gross_debt_end']}"
        f"+Operating_and_Debt!{last_yr_col}{row_map['cash_end']})"
        f"+Operating_and_Debt!{tot_col_l}{row_map['recap_div']}+Operating_and_Debt!{tot_col_l}{row_map['recap_fees']}"
        f"+Operating_and_Debt!{tot_col_l}{row_map['earnout_paid']}"
        f"-Operating_and_Debt!{tot_col_l}{row_map['equity_cure']}"
    )
    vc_rows_2 = [
        ("deleveraging", "Deleveraging & Cash Flow Generation (Net of PIK / Bolt-On)",
         f_delev, "Operating FCF paydown & cash build (pre-recap fees & earnout)"),
        ("slb_proceeds", "Day-1 Sale-Leaseback Real Estate Proceeds",
         f"=Cap_Table_and_Returns!{cap_ref['src_slb']}", "Day-1 PropCo monetization (net of Rent Carve-Out above = Net SLB Arb)"),
        ("res_tax_shield", "Residual 338(h)(10) Tax Shield Credit at Exit",
         f"=Cap_Table_and_Returns!{cap_ref['res_tax_shield']}", "NPV credit from exit buyer for remaining tax amortization"),
        ("leakage", "Less: Structural Leakage (Fees, WC Peg, Trapped Cash, Earnout, CoC Penalty)",
         f"=-(Cap_Table_and_Returns!{cap_ref['use_fees']}+Cap_Table_and_Returns!{cap_ref['use_wc_peg']}"
         f"+(Cap_Table_and_Returns!{cap_ref['use_trapped']}-Cap_Table_and_Returns!{cap_ref['exit_recov_trapped']})"
         f"+Operating_and_Debt!{tot_col_l}{row_map['recap_fees']}+Operating_and_Debt!{tot_col_l}{row_map['earnout_paid']}"
         f"-Cap_Table_and_Returns!{cap_ref['exit_coc']}-Cap_Table_and_Returns!{cap_ref['exit_fees']})",
         "Transaction/recap fees, WC peg, unrecovered trapped cash, earnout, breakage"),
    ]
    for key, lbl, fml, note in vc_rows_2:
        set_cell(ws_vc, r, 2, lbl, FONT_LABEL, border=THIN_BORDER)
        set_cell(ws_vc, r, 3, fml, FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
        set_cell(ws_vc, r, 5, note, FONT_NOTE, border=THIN_BORDER, align="left")
        vc_ref[key] = f"C{r}"
        ws_vc.row_dimensions[r].height = 20
        r += 1

    r_gross_vc_tot = r
    set_cell(ws_vc, r, 2, "Total Gross Equity Value Created", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_vc, r, 3, f"={vc_ref['delta_ev']}+SUM({vc_ref['deleveraging']}:{vc_ref['leakage']})",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_vc, r, 4, f"=IF(C{r}=0,0,1)", FONT_FORMULA_BOLD, fmt=FMT_PCT, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_vc, r, 5, "100% of Gross Equity Value Creation", FONT_NOTE, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE, align="left")
    vc_ref["gross_vc_tot"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 21

    for key in ["organic_ebitda", "slb_rent_drag", "bolton_ebitda", "mult_shift", "delta_ev", "deleveraging", "slb_proceeds", "res_tax_shield", "leakage"]:
        rr = int(vc_ref[key][1:])
        is_bold = (key == "delta_ev")
        set_cell(ws_vc, rr, 4, f"=IF($C${r_gross_vc_tot}=0,0,C{rr}/$C${r_gross_vc_tot})",
                 FONT_FORMULA_BOLD if is_bold else FONT_FORMULA, fmt=FMT_PCT,
                 fill=SUBTOTAL_FILL if is_bold else None, border=TOP_THIN_BOTTOM_THIN if is_bold else THIN_BORDER)
    r += 1

    set_cell(ws_vc, r, 2, "Actual Gross Value Created (Proceeds - Invested)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"=Cap_Table_and_Returns!{cap_ref['gross_proc']}-Cap_Table_and_Returns!{cap_ref['gross_inv']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    vc_ref["gross_vc_actual"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_vc, r, 2, "Gross Bridge Reconciliation Diff (Must = $0.00)", FONT_LABEL_BOLD, fill=PASS_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"={vc_ref['gross_vc_tot']}-{vc_ref['gross_vc_actual']}", FONT_FORMULA_BOLD, fmt=FMT_CURR_EXACT, fill=PASS_FILL, border=THIN_BORDER)
    vc_ref["gross_vc_diff"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 2

    # Part 2: Bridge to Sponsor Net Value Created
    style_section(ws_vc, r, 5, "2. Bridge from Gross Equity Value Created to Sponsor Net Value Created")
    r += 1
    set_cell(ws_vc, r, 2, "Total Gross Equity Value Created", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"={vc_ref['gross_vc_tot']}", FONT_FORMULA_BOLD, fmt=FMT_CURR, border=THIN_BORDER)
    vc_ref["sp_b_start"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_vc, r, 2, "Less: Management Options / Ratcheting MIP Dilution", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"=-Cap_Table_and_Returns!{cap_ref['actual_mip']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    vc_ref["sp_b_mip"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_vc, r, 2, "Less: Management Rollover Share of Value Creation", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3,
             f"=-((Cap_Table_and_Returns!{cap_ref['rollover_exit']}+Operating_and_Debt!{tot_col_l}{row_map['recap_div']}*(1-Cap_Table_and_Returns!{cap_ref['sponsor_pro_rata']}))-Cap_Table_and_Returns!{cap_ref['src_rollover']})",
             FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    vc_ref["sp_b_roll"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_vc, r, 2, "Sponsor Net Equity Value Created", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    set_cell(ws_vc, r, 3, f"=SUM({vc_ref['sp_b_start']}:{vc_ref['sp_b_roll']})", FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=ACCENT_FILL, border=TOP_THIN_BOTTOM_DOUBLE)
    vc_ref["spon_vc_tot"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 21
    r += 1

    set_cell(ws_vc, r, 2, "Actual Sponsor Net Value Created (Sponsor Proceeds - Sponsor Invested)", FONT_LABEL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"=Cap_Table_and_Returns!{cap_ref['spon_proc']}-Cap_Table_and_Returns!{cap_ref['spon_inv']}", FONT_LINK, fmt=FMT_CURR, border=THIN_BORDER)
    vc_ref["spon_vc_actual"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 1

    set_cell(ws_vc, r, 2, "Sponsor Bridge Reconciliation Diff (Must = $0.00)", FONT_LABEL_BOLD, fill=PASS_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"={vc_ref['spon_vc_tot']}-{vc_ref['spon_vc_actual']}", FONT_FORMULA_BOLD, fmt=FMT_CURR_EXACT, fill=PASS_FILL, border=THIN_BORDER)
    vc_ref["spon_vc_diff"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19
    r += 2

    # Part 3: Earned vs. Engineered Return Quality Split (v3: excludes 338(h)(10) tax shield & earnout from Earned)
    style_section(ws_vc, r, 5, "3. IC Return Quality Split: Earned Operational Value vs. Engineered / Market Value")
    r += 1
    f_stepup_shield = f"(Operating_and_Debt!{tot_col_l}{row_map['stepup']}*Operating_and_Debt!{op_ref['tax_rate']})"
    set_cell(ws_vc, r, 2, "Earned Value (Organic EBITDA Growth + Pure Operating FCF ex-338 Tax Shield)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"={vc_ref['organic_ebitda']}+{vc_ref['deleveraging']}+Operating_and_Debt!{tot_col_l}{row_map['bolton_price']}-{f_stepup_shield}",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 4, f"=IF({vc_ref['gross_vc_tot']}=0,0,C{r}/{vc_ref['gross_vc_tot']})", FONT_FORMULA_BOLD, fmt=FMT_PCT, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 5, "True repeatable operational compounding + core FCF", FONT_NOTE, fill=SUBTOTAL_FILL, border=THIN_BORDER, align="left")
    vc_ref["earned_val"] = f"C{r}"
    vc_ref["earned_pct"] = f"D{r}"
    ws_vc.row_dimensions[r].height = 20
    r += 1

    set_cell(ws_vc, r, 2, "Engineered / Market / Structural Value (Mult Shift, Net M&A/SLB Arb, 338 Tax, Leakage)", FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"={vc_ref['mult_shift']}+({vc_ref['bolton_ebitda']}-Operating_and_Debt!{tot_col_l}{row_map['bolton_price']})+({vc_ref['slb_proceeds']}+{vc_ref['slb_rent_drag']})+{f_stepup_shield}+{vc_ref['res_tax_shield']}+{vc_ref['leakage']}",
             FONT_FORMULA_BOLD, fmt=FMT_CURR, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 4, f"=IF({vc_ref['gross_vc_tot']}=0,0,C{r}/{vc_ref['gross_vc_tot']})", FONT_FORMULA_BOLD, fmt=FMT_PCT, fill=SUBTOTAL_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 5, "Valuation beta, net SLB/M&A arbitrage, tax step-up, fees & earnout", FONT_NOTE, fill=SUBTOTAL_FILL, border=THIN_BORDER, align="left")
    vc_ref["eng_val"] = f"C{r}"
    vc_ref["eng_pct"] = f"D{r}"
    ws_vc.row_dimensions[r].height = 20
    r += 1

    set_cell(ws_vc, r, 2, "Earned + Engineered Check (Must = $0.00 Diff)", FONT_LABEL, fill=PASS_FILL, border=THIN_BORDER)
    set_cell(ws_vc, r, 3, f"=({vc_ref['earned_val']}+{vc_ref['eng_val']})-{vc_ref['gross_vc_tot']}", FONT_FORMULA, fmt=FMT_CURR_EXACT, fill=PASS_FILL, border=THIN_BORDER)
    vc_ref["ee_diff"] = f"C{r}"
    ws_vc.row_dimensions[r].height = 19

    # =========================================================================
    # TAB 5: IC_Evaluation_Notes
    # =========================================================================
    style_banner(ws_ic, 2, 5, "2-MINUTE INVESTMENT COMMITTEE (IC) VERDICT & VP MENTAL-MATH DEBRIEF")
    ws_ic.column_dimensions["A"].width = 3
    ws_ic.column_dimensions["B"].width = 38
    ws_ic.column_dimensions["C"].width = 18
    ws_ic.column_dimensions["D"].width = 18
    ws_ic.column_dimensions["E"].width = 60

    r = 4
    style_section(ws_ic, r, 5, "1. Quantitative IC Hurdle Check (Live Links)")
    r += 1
    set_cell(ws_ic, r, 2, "Metric", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    set_cell(ws_ic, r, 3, "Model Output", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_ic, r, 4, "IC Hurdle", FONT_TBL_HDR, fill=NAVY_FILL, align="right")
    set_cell(ws_ic, r, 5, "Status / Takeaway", FONT_TBL_HDR, fill=NAVY_FILL, align="left")
    ws_ic.row_dimensions[r].height = 22
    r += 1

    hurdle_moic = float(ic.get("ic_hurdle_moic", 2.0))
    hurdle_irr = float(ic.get("ic_hurdle_irr", 0.20))

    r_ic_moic = r
    set_cell(ws_ic, r, 2, "Sponsor Net MOIC", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_ic, r, 3, f"=Cap_Table_and_Returns!{cap_ref['spon_moic']}", FONT_LINK_BOLD, fmt=FMT_MULT, border=THIN_BORDER)
    set_cell(ws_ic, r, 4, hurdle_moic, FONT_INPUT, fmt=FMT_MULT, border=THIN_BORDER)
    set_cell(ws_ic, r, 5, f'=IF(C{r}>=D{r},"CLEARS MOIC HURDLE","BELOW MOIC HURDLE")', FONT_FORMULA_BOLD, border=THIN_BORDER, align="left")
    ws_ic.row_dimensions[r].height = 20
    r += 1

    r_ic_irr = r
    set_cell(ws_ic, r, 2, "Sponsor Net IRR", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_ic, r, 3, f"=Cap_Table_and_Returns!{cap_ref['spon_irr']}", FONT_LINK_BOLD, fmt=FMT_PCT, border=THIN_BORDER)
    set_cell(ws_ic, r, 4, hurdle_irr, FONT_INPUT, fmt=FMT_PCT, border=THIN_BORDER)
    set_cell(ws_ic, r, 5, f'=IF(C{r}>=D{r},"CLEARS IRR HURDLE","BELOW IRR HURDLE")', FONT_FORMULA_BOLD, border=THIN_BORDER, align="left")
    ws_ic.row_dimensions[r].height = 20
    r += 1

    # v3 Bulletproof Return Quality Banner (Recap, Pref Transfer, Sub-Hurdle Drag, and Earned %)
    set_cell(ws_ic, r, 2, "% Value Created Earned Operationally", FONT_LABEL_BOLD, border=THIN_BORDER)
    set_cell(ws_ic, r, 3, f"=Value_Creation_Bridge!{vc_ref['earned_pct']}", FONT_LINK_BOLD, fmt=FMT_PCT, border=THIN_BORDER)
    set_cell(ws_ic, r, 4, 0.70, FONT_INPUT, fmt=FMT_PCT, border=THIN_BORDER)
    f_qual = (
        f'=IF(Operating_and_Debt!{tot_col_l}{row_map["recap_div"]}>0,'
        f'IF(C{r}>=D{r},"DOLLAR-EARNED / DURATION-ENGINEERED IRR","HEAVILY ENGINEERED (RECAP + STRUCTURAL)"),'
        f'IF(AND(Cap_Table_and_Returns!{cap_ref["spon_moic"]}>Cap_Table_and_Returns!{cap_ref["gross_moic"]}+0.1,Cap_Table_and_Returns!{cap_ref["gross_moic"]}<D{r_ic_moic}),'
        f'"CAP-TABLE / WATERFALL ENGINEERED (PREF TRANSFER)",'
        f'IF(AND(C{r}>=D{r},C{r_ic_irr}<D{r_ic_irr}),"EARNED ASSET / STRUCTURAL OR PRICING DRAG (SUB-HURDLE)",'
        f'IF(C{r}>=D{r},"HIGH-QUALITY EARNED RETURN","ENGINEERED / MARKET-OR-STRUCTURE DEPENDENT"))))'
    )
    set_cell(ws_ic, r, 5, f_qual, FONT_FORMULA_BOLD, border=THIN_BORDER, align="left")
    ws_ic.row_dimensions[r].height = 20
    r += 1

    verdict = ic.get("verdict", "Renegotiate")
    v_fill = PASS_FILL if verdict.lower() == "invest" else (FAIL_FILL if verdict.lower() == "pass" else WARN_FILL)
    set_cell(ws_ic, r, 2, "RECOMMENDED IC VERDICT", FONT_LABEL_BOLD, fill=v_fill, border=TOP_THIN_BOTTOM_DOUBLE)
    ws_ic.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    set_cell(ws_ic, r, 3, verdict.upper(), Font(name="Calibri", size=12, bold=True, color="1B365D"), fill=v_fill, border=TOP_THIN_BOTTOM_DOUBLE, align="left")
    ws_ic.row_dimensions[r].height = 25
    r += 2

    style_section(ws_ic, r, 5, "2. Senior IC Qualitative Assessment")
    r += 1
    qual_rows = [
        ("Earned vs. Engineered Return Quality", ic.get("earned_vs_engineered_summary", "")),
        ("Primary Breakpoint (What Breaks Equity First)", ic.get("primary_breakpoint", "")),
        ("Recommended Term-Sheet Structuring Fix", ic.get("recommended_structuring_fix", "")),
        ("Historical Precedent DNA", spec.get("precedent_dna", "")),
    ]
    for lbl, txt in qual_rows:
        set_cell(ws_ic, r, 2, lbl, FONT_LABEL_BOLD, fill=SUBTOTAL_FILL, border=THIN_BORDER)
        ws_ic.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        c = set_cell(ws_ic, r, 3, txt, FONT_LABEL, border=THIN_BORDER, align="left")
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws_ic.row_dimensions[r].height = max(36, 16 * (1 + len(txt) // 85))
        r += 1

    r += 1
    style_section(ws_ic, r, 5, "3. Tailored 10-Minute VP Mental-Math Shortcuts for This Case")
    r += 1
    for idx, step in enumerate(ic.get("mental_math_shortcuts", []), start=1):
        set_cell(ws_ic, r, 2, f"Shortcut Step {idx}", FONT_LABEL_BOLD, fill=ACCENT_FILL, border=THIN_BORDER)
        ws_ic.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        c = set_cell(ws_ic, r, 3, step, FONT_LABEL, border=THIN_BORDER, align="left")
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws_ic.row_dimensions[r].height = max(28, 16 * (1 + len(step) // 85))
        r += 1

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    return {
        "gross_moic": f"Cap_Table_and_Returns!{cap_ref['gross_moic']}",
        "gross_irr": f"Cap_Table_and_Returns!{cap_ref['gross_irr']}",
        "spon_moic": f"Cap_Table_and_Returns!{cap_ref['spon_moic']}",
        "spon_irr": f"Cap_Table_and_Returns!{cap_ref['spon_irr']}",
        "spon_xirr": f"Cap_Table_and_Returns!{cap_ref['spon_xirr']}",
        "wf_check": f"Cap_Table_and_Returns!{cap_ref['wf_check']}",
        "gross_vc_diff": f"Value_Creation_Bridge!{vc_ref['gross_vc_diff']}",
        "spon_vc_diff": f"Value_Creation_Bridge!{vc_ref['spon_vc_diff']}",
        "ee_diff": f"Value_Creation_Bridge!{vc_ref['ee_diff']}",
        "earned_pct": f"Value_Creation_Bridge!{vc_ref['earned_pct']}",
        "eng_pct": f"Value_Creation_Bridge!{vc_ref['eng_pct']}",
        "exit_ev": f"Cap_Table_and_Returns!{cap_ref['exit_ev']}",
        "dist_exit_eq": f"Cap_Table_and_Returns!{cap_ref['dist_exit_eq']}",
        "sponsor_exit": f"Cap_Table_and_Returns!{cap_ref['sponsor_exit']}",
    }


# ---------------------------------------------------------------------------
# 4. Headless LibreOffice Recalculation & Programmatic Formula Audit
# ---------------------------------------------------------------------------

def verify_workbook_with_libreoffice(
    xlsx_path: Path,
    truth: Optional[Dict[str, Any]] = None,
    key_refs: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """Recalculate via headless LibreOffice and verify 0 errors + exact reconciliation."""
    lo_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if not lo_bin:
        raise RuntimeError("LibreOffice not found on PATH; cannot perform headless formula verification.")

    with tempfile.TemporaryDirectory() as tmpdir:
        profile_dir = Path(tmpdir) / "lo_profile"
        cmd = [
            lo_bin,
            f"-env:UserInstallation=file://{profile_dir}",
            "--headless",
            "--norestore",
            "--convert-to",
            "xlsx",
            "--outdir",
            tmpdir,
            str(xlsx_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice recalculation failed: {proc.stderr or proc.stdout}")

        recalc_path = Path(tmpdir) / xlsx_path.name
        if not recalc_path.exists():
            raise RuntimeError(f"LibreOffice did not emit recalculated workbook at {recalc_path}")

        wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
        wb_v = openpyxl.load_workbook(recalc_path, data_only=True)

        formula_count = 0
        error_cells: List[str] = []
        for name in wb_f.sheetnames:
            ws_f = wb_f[name]
            ws_v = wb_v[name]
            for row in ws_f.iter_rows():
                for cell in row:
                    val_f = cell.value
                    val_v = ws_v[cell.coordinate].value
                    if isinstance(val_f, str) and val_f.startswith("="):
                        formula_count += 1
                    if isinstance(val_v, str) and any(tok in val_v for tok in EXCEL_ERROR_TOKENS):
                        error_cells.append(f"{name}!{cell.coordinate}={val_v} (formula: {val_f})")

        evaluated: Dict[str, Any] = {}
        mismatches: List[str] = []

        if key_refs:
            for k, ref in key_refs.items():
                sh, coord = ref.split("!")
                evaluated[k] = wb_v[sh][coord].value

            for chk_key in ("wf_check", "gross_vc_diff", "spon_vc_diff", "ee_diff"):
                val = evaluated.get(chk_key)
                if val is None or not isinstance(val, (int, float)) or abs(val) > 1e-4:
                    mismatches.append(f"Reconciliation check {chk_key} != 0 (got {val})")

            if truth is not None:
                checks = [
                    ("gross_moic", truth["gross_moic"], 1e-4),
                    ("gross_irr", truth["gross_irr"], 1e-4),
                    ("spon_moic", truth["sponsor_moic"], 1e-4),
                    ("spon_irr", truth["sponsor_irr"], 1e-4),
                    ("exit_ev", truth["exit_ev"], 1e-3),
                    ("dist_exit_eq", truth["distributable_exit_eq"], 1e-3),
                    ("sponsor_exit", truth["sponsor_exit"], 1e-3),
                    ("earned_pct", truth["earned_pct"], 1e-4),
                    ("eng_pct", truth["engineered_pct"], 1e-4),
                ]
                for k, expected, tol in checks:
                    got = evaluated.get(k)
                    if got is None or not isinstance(got, (int, float)) or abs(got - expected) > tol:
                        mismatches.append(f"{k}: Excel={got} vs Python={expected}")

        return {
            "ok": len(error_cells) == 0 and len(mismatches) == 0 and formula_count > 50,
            "formula_count": formula_count,
            "error_cells": error_cells,
            "mismatches": mismatches,
            "evaluated": evaluated,
        }


def main():
    parser = argparse.ArgumentParser(description="Build and verify VP Paper LBO Excel solution workbook (v2).")
    parser.add_argument("--spec", type=Path, help="Path to structured JSON deal specification.")
    parser.add_argument("--out", type=Path, help="Output .xlsx workbook path.")
    parser.add_argument("--dump-truth", type=Path, default=None,
                        help="Optional path to write machine-readable ground truth JSON (for QA harness only; do NOT print to chat).")
    parser.add_argument("--inspect", type=Path, default=None,
                        help="Standalone verification/inspection of an existing .xlsx workbook via LibreOffice.")
    args = parser.parse_args()

    if args.inspect:
        res = verify_workbook_with_libreoffice(args.inspect)
        print(json.dumps({"ok": res["ok"], "formula_count": res["formula_count"], "error_cells": res["error_cells"]}, indent=2))
        sys.exit(0 if res["ok"] else 1)

    if not args.spec or not args.out:
        parser.error("--spec and --out are required unless --inspect is used.")

    spec = json.loads(args.spec.read_text(encoding="utf-8"))
    truth = compute_ground_truth(spec)
    key_refs = build_workbook(spec, args.out)
    audit = verify_workbook_with_libreoffice(args.out, truth=truth, key_refs=key_refs)

    if args.dump_truth:
        args.dump_truth.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "case_id": spec["case_id"],
            "mode": spec.get("mode", "tricky"),
            "variant": spec.get("variant", ""),
            "title": spec.get("title", ""),
            "truth": truth,
            "audit": audit,
        }
        args.dump_truth.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    if not audit["ok"]:
        print(f"[FAIL] Workbook verification failed for {args.out}:", file=sys.stderr)
        for e in audit["error_cells"]:
            print(f"  ERROR CELL: {e}", file=sys.stderr)
        for m in audit["mismatches"]:
            print(f"  MISMATCH: {m}", file=sys.stderr)
        sys.exit(1)

    # STRICT ZERO-SPOILER STDOUT! Never print MOIC, IRR, Exit EV, or Verdict here.
    print(
        f"[OK] Sealed workbook built & verified: {args.out} "
        f"({audit['formula_count']} live formulas, 0 Excel errors, $0.00 reconciliation diff)"
    )


if __name__ == "__main__":
    main()
