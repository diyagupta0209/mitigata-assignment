"""Reconcile the Mitigata CRM extract and produce the numbers behind the submission.

Rerun on a fresh export by pointing DATA_PATH at the new workbook. No manual edits.
Snapshot, FX and stage rules are the ones in the README and Data Dictionary.
"""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = ROOT / "Mitigata_Founders_Office_Assignment_Dataset (1).xlsx"
OUT = ROOT / "output"
LISTS = OUT / "lists"

SNAP = pd.Timestamp("2026-10-31")
FY27_START = pd.Timestamp("2026-04-01")
FY27_END = pd.Timestamp("2027-03-31")
FUTURE_MONTHS = pd.to_datetime(
    ["2026-11-01", "2026-12-01", "2027-01-01", "2027-02-01", "2027-03-01"]
)
FX = {"INR": 1.0, "USD": 84.0, "AED": 22.9, "SGD": 63.0}

OPEN_STAGES = [
    "Lead",
    "Meeting Fixed",
    "Demo & Requirements",
    "Questionnaire",
    "Scoping (Sales Ops)",
    "Procurement",
    "Negotiation",
    "Signed PO Received",
    "Invoice Request",
    "Invoice Sent",
]
LATE = {"Signed PO Received", "Invoice Request", "Invoice Sent", "Negotiation", "Procurement"}
# Amount-weighted historical win rate of resolved deals that reached the stage.
STAGE_P = {
    "Lead": 0.243,
    "Meeting Fixed": 0.266,
    "Demo & Requirements": 0.317,
    "Questionnaire": 0.428,
    "Scoping (Sales Ops)": 0.502,
    "Procurement": 0.603,
    "Negotiation": 0.782,
    "Signed PO Received": 0.92,
    "Invoice Request": 0.92,
    "Invoice Sent": 0.92,
}
# Days in the current stage after which the historical rate is haircut.
STALE_DAYS = {
    "Lead": 90,
    "Meeting Fixed": 120,
    "Demo & Requirements": 120,
    "Questionnaire": 90,
    "Scoping (Sales Ops)": 90,
    "Procurement": 150,
    "Negotiation": 90,
    "Signed PO Received": 45,
    "Invoice Request": 30,
    "Invoice Sent": 21,
}
# Median days from this stage to a won close, used only to place the expected month.
STAGE_LAG_DAYS = {
    "Lead": 110,
    "Meeting Fixed": 90,
    "Demo & Requirements": 75,
    "Questionnaire": 60,
    "Scoping (Sales Ops)": 50,
    "Procurement": 40,
    "Negotiation": 25,
    "Signed PO Received": 14,
    "Invoice Request": 10,
    "Invoice Sent": 7,
}

INDIA = {"india", "bharat", "in", "ind"}
RENEWAL_WINDOW = {"Nov", "Dec", "Jan", "Feb", "Mar"}


def cr(rupees: float) -> float:
    return round(float(rupees) / 1e7, 4)


def load() -> dict[str, pd.DataFrame]:
    sheets = [
        "Reps",
        "Targets",
        "Accounts",
        "Contacts",
        "Campaigns",
        "Leads",
        "Deals",
        "Deal Contacts",
        "Stage History",
        "Activities",
        "Line Items",
        "Products",
        "CRQ Questionnaire",
        "Invoices",
        "Forecast Snapshots",
        "Call Notes",
        "Annual Plan",
        "Finance Bookings",
        "Pipeline Snapshots",
        "Hiring Plan",
        "Fiscal Calendar",
        "FX Rates",
    ]
    frames = pd.read_excel(DATA_PATH, sheet_name=sheets)
    return frames


def _month_start(series: pd.Series) -> pd.Series:
    return series.dt.to_period("M").dt.to_timestamp()


def prepare(frames: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    deals = frames["Deals"].copy()
    for col in ("close_date", "create_date", "stage_entered_date"):
        deals[col] = pd.to_datetime(deals[col])
    deals["fx"] = deals["currency"].map(FX)
    if deals["fx"].isna().any():
        missing = sorted(deals.loc[deals["fx"].isna(), "currency"].dropna().unique())
        raise SystemExit(f"FX table has no rate for: {missing}")
    deals["amount_inr"] = deals["amount"] * deals["fx"]

    lines = frames["Line Items"].copy()
    lines["fx"] = lines["currency"].map(FX)
    lines["net_inr"] = lines["net_amount"] * lines["fx"]
    line_sum = lines.groupby("deal_id")["net_inr"].sum()
    deals["line_inr"] = deals["deal_id"].map(line_sum)
    # Finance tracks line-level net. Header amount is blank on 90 won deals.
    deals["book_inr"] = deals["line_inr"].fillna(deals["amount_inr"])

    history = frames["Stage History"].copy()
    history["entered_date"] = pd.to_datetime(history["entered_date"])
    history["exited_date"] = pd.to_datetime(history["exited_date"])
    won_entered = (
        history.loc[history["stage"] == "Closed Won"]
        .groupby("deal_id")["entered_date"]
        .min()
    )
    deals["won_entered"] = deals["deal_id"].map(won_entered)

    accounts = frames["Accounts"].copy()
    accounts["country_key"] = accounts["country"].astype(str).str.strip().str.lower()
    accounts["country_canon"] = np.where(
        accounts["country_key"].isin(INDIA), "India", accounts["country"].astype(str).str.strip()
    )
    deals = deals.merge(
        accounts[["account_id", "account_name", "industry", "segment", "country", "country_canon", "domain", "employee_band", "is_regulated", "account_tier"]],
        on="account_id",
        how="left",
    )
    frames["Deals"] = deals
    frames["Accounts"] = accounts
    frames["Stage History"] = history
    frames["Line Items"] = lines
    return frames


def bookings_bridge(deals: pd.DataFrame, finance: pd.DataFrame) -> dict:
    """Walk from the CRM closed-won pull to the finance ledger, in rupees."""
    f27 = finance[finance["fiscal_year"] == "FY27"].copy()
    f27["month"] = pd.to_datetime(f27["month"])
    finance_inr = float(f27["bookings_inr"].sum())
    finance_deals = int(f27["booked_deals"].sum())

    close_mask = (
        (deals["stage"] == "Closed Won")
        & (deals["close_date"] >= FY27_START)
        & (deals["close_date"] <= SNAP)
    )
    entered_mask = (
        (deals["stage"] == "Closed Won")
        & (deals["won_entered"] >= FY27_START)
        & (deals["won_entered"] <= SNAP)
    )
    close = deals.loc[close_mask].copy()
    entered = deals.loc[entered_mask].copy()

    crm_raw = float(close["amount"].sum(skipna=True))
    crm_fx = float(close["amount_inr"].sum(skipna=True))
    fx_uplift = crm_fx - crm_raw
    null_amount = close[close["amount"].isna()]
    null_filled = float(null_amount["line_inr"].sum(skipna=True))
    null_still = int(null_amount["line_inr"].isna().sum())

    both = close[close["amount_inr"].notna() & close["line_inr"].notna()]
    line_vs_header = float((both["line_inr"] - both["amount_inr"]).sum())

    only_entered = deals.loc[entered_mask & ~close_mask]
    only_close = deals.loc[close_mask & ~entered_mask]
    timing_add = float(only_entered["book_inr"].sum(skipna=True))
    timing_remove = float(only_close["book_inr"].sum(skipna=True))

    # Header-based close-date set after FX and null fill, then swap to lines, then timing.
    after_null = crm_fx + null_filled
    after_lines = after_null + line_vs_header
    # only_close is inside the close set, so removing it and adding only_entered
    # restates the population onto the Closed Won entry date.
    stood_up_population = after_lines - timing_remove + timing_add
    # stood_up_population equals sum of book_inr on the entered set, within rounding.
    entered_book = float(entered["book_inr"].sum(skipna=True))
    residual = finance_inr - entered_book

    by_pod = (
        f27.groupby("pod")
        .agg(finance_inr=("bookings_inr", "sum"), finance_deals=("booked_deals", "sum"))
        .join(entered.groupby("pod").agg(crm_book_inr=("book_inr", "sum"), crm_deals=("deal_id", "count")))
    )
    by_month_fin = f27.groupby("month")["bookings_inr"].sum()
    entered = entered.copy()
    entered["month"] = _month_start(entered["won_entered"])
    by_month_crm = entered.groupby("month")["book_inr"].sum()

    steps = [
        {"step": "CRM pull: Closed Won, close date 1 Apr–31 Oct 2026, sum of amount, currency ignored, blanks dropped", "inr": crm_raw, "deals_in_pull": int(close["amount"].notna().sum())},
        {"step": "Convert USD, AED and SGD at the FX Rates tab", "delta_inr": fx_uplift, "inr": crm_fx},
        {"step": "Fill blank won amounts from line-item net (56 deals). 3 won deals have neither amount nor lines.", "delta_inr": null_filled, "inr": after_null, "deals_still_blank": null_still},
        {"step": "Replace the header with the sum of line-item net where both exist. The header and the lines disagree on 149 FY27 wins.", "delta_inr": line_vs_header, "inr": after_lines},
        {"step": "Book on the date the deal entered Closed Won, not the close date. Add 10 deals whose close date sits outside the window; remove 4 whose close date is inside but the win was recorded outside.", "delta_inr": timing_add - timing_remove, "inr": stood_up_population},
        {"step": "Residual versus the finance ledger. Not forced into a category.", "delta_inr": residual, "inr": finance_inr},
    ]
    return {
        "finance_inr": finance_inr,
        "finance_cr": cr(finance_inr),
        "finance_deals": finance_deals,
        "crm_raw_inr": crm_raw,
        "crm_raw_cr": cr(crm_raw),
        "crm_fx_cr": cr(crm_fx),
        "entered_book_inr": entered_book,
        "entered_book_cr": cr(entered_book),
        "entered_deals": int(len(entered)),
        "residual_inr": residual,
        "steps": steps,
        "by_pod": {
            pod: {
                "finance_cr": cr(row.finance_inr),
                "crm_line_cr": cr(row.crm_book_inr) if pd.notna(row.crm_book_inr) else 0,
                "finance_deals": int(row.finance_deals),
            }
            for pod, row in by_pod.iterrows()
        },
        "by_month_finance_cr": {str(k.date()): cr(v) for k, v in by_month_fin.items()},
        "by_motion_cr": {k: cr(v) for k, v in f27.groupby("motion")["bookings_inr"].sum().items()},
        "ytd_quota_context": {},
    }


def forecast_open_pipeline(deals: pd.DataFrame) -> pd.DataFrame:
    open_deals = deals[deals["stage"].isin(OPEN_STAGES)].copy()
    open_deals["val"] = open_deals["book_inr"]
    open_deals = open_deals[open_deals["val"].notna() & (open_deals["val"] > 0)].copy()
    open_deals["age_days"] = (SNAP - open_deals["stage_entered_date"]).dt.days.fillna(0).clip(lower=0)

    def p_win(row) -> float:
        p = STAGE_P[row.stage]
        if row.age_days > STALE_DAYS[row.stage]:
            p *= 0.45
        pushes = row.close_date_push_count if pd.notna(row.close_date_push_count) else 0
        if pushes >= 3:
            p *= 0.75
        return p

    def p_in_fy(row) -> float:
        close = row.close_date
        late = row.stage in LATE
        if pd.isna(close):
            return 0.55 if late else 0.35
        if close > FY27_END:
            return 0.20
        if close < SNAP:
            return 0.60 if late else 0.40
        return 0.85

    def expected_month(row) -> pd.Timestamp:
        close = row.close_date
        if pd.notna(close) and FY27_START <= close <= FY27_END and close > SNAP:
            return pd.Timestamp(year=close.year, month=close.month, day=1)
        landed = SNAP + pd.Timedelta(days=int(STAGE_LAG_DAYS[row.stage]))
        month = pd.Timestamp(year=landed.year, month=landed.month, day=1)
        if month < FUTURE_MONTHS[0]:
            month = FUTURE_MONTHS[0]
        if month > FUTURE_MONTHS[-1]:
            month = FUTURE_MONTHS[-1]
        return month

    open_deals["p_win"] = open_deals.apply(p_win, axis=1)
    open_deals["p_in_fy"] = open_deals.apply(p_in_fy, axis=1)
    open_deals["expected_inr"] = open_deals["val"] * open_deals["p_win"] * open_deals["p_in_fy"]
    open_deals["expected_month"] = open_deals.apply(expected_month, axis=1)
    return open_deals


def unborn_bookings(deals: pd.DataFrame, finance: pd.DataFrame) -> dict:
    """Bookings that will come from deals created after the snapshot.

    For a future month, the share of historical FY27 wins whose create-to-close
    cycle is shorter than the days left until that month-end was not yet in the
    pipeline that far out. Apply that share to the trailing three-month run-rate.
    """
    won = deals[(deals["stage"] == "Closed Won") & (deals["close_date"] >= FY27_START) & (deals["close_date"] <= SNAP)].copy()
    won["cyc"] = (won["close_date"] - won["create_date"]).dt.days
    won = won[won["cyc"].notna() & (won["cyc"] >= 0) & won["book_inr"].notna()]
    total = float(won["book_inr"].sum())

    f27 = finance[finance["fiscal_year"] == "FY27"].copy()
    f27["month"] = pd.to_datetime(f27["month"])
    trail = f27[f27["month"] >= "2026-08-01"]["bookings_inr"].sum() / 3.0

    month_ends = {
        pd.Timestamp("2026-11-01"): pd.Timestamp("2026-11-30"),
        pd.Timestamp("2026-12-01"): pd.Timestamp("2026-12-31"),
        pd.Timestamp("2027-01-01"): pd.Timestamp("2027-01-31"),
        pd.Timestamp("2027-02-01"): pd.Timestamp("2027-02-28"),
        pd.Timestamp("2027-03-01"): pd.Timestamp("2027-03-31"),
    }
    rows = []
    for month, end in month_ends.items():
        days = (end - SNAP).days
        share = float(won.loc[won["cyc"] <= days, "book_inr"].sum()) / total
        rows.append({
            "month": str(month.date()),
            "days_from_snapshot": int(days),
            "unborn_share": round(share, 4),
            "unborn_inr": trail * share,
        })
    return {"trailing_3m_run_rate_inr": trail, "months": rows, "total_inr": float(sum(r["unborn_inr"] for r in rows))}


def capacity(frames: dict[str, pd.DataFrame], finance_ytd: float) -> dict:
    reps = frames["Reps"]
    targets = frames["Targets"].copy()
    targets["month"] = pd.to_datetime(targets["month"])
    annual = frames["Annual Plan"]
    hiring = frames["Hiring Plan"].copy()
    hiring["planned_start_month"] = pd.to_datetime(hiring["planned_start_month"])

    ae = reps[reps["role"] == "Account Executive"]
    targets = targets.merge(reps[["rep_id", "role", "status"]], on="rep_id", how="left")
    t27 = targets[(targets["month"] >= FY27_START) & (targets["month"] <= FY27_END) & (targets["role"] == "Account Executive")]
    active = t27[t27["status"] == "Active"]
    plan = annual[annual["fiscal_year"] == "FY27"].groupby("pod")["bookings_target_inr"].sum()
    quota = active.groupby("pod")["quota_inr"].sum()
    remaining = active[active["month"] > SNAP].groupby("pod")["quota_inr"].sum()
    ytd_quota = active[active["month"] <= SNAP].groupby("pod")["quota_inr"].sum()
    seats = ae[ae["status"] == "Active"].groupby("pod").size()
    planned_seats = annual[annual["fiscal_year"] == "FY27"].groupby("pod")["planned_ae_headcount"].max()

    # Offer-accepted hires only. Ramp 0/25/50/75 percent of that pod's median full monthly quota.
    full = active[active["ramp_pct"] >= 1]
    monthly = full.groupby("pod")["quota_inr"].median()
    ramp = {"2026-12-01": 1.50, "2027-01-01": 0.75, "2027-02-01": 0.25}
    accepted = hiring[hiring["status"] == "Offer accepted"]
    hire_inr = 0.0
    hire_rows = []
    for _, row in accepted.iterrows():
        key = str(pd.Timestamp(row.planned_start_month).date())
        months_of_quota = ramp.get(key[:10] if False else str(pd.Timestamp(row.planned_start_month).date()), 0.0)
        # keys are date strings of month starts
        start = str(pd.Timestamp(row.planned_start_month).date())
        factor = {"2026-12-01": 1.50, "2027-01-01": 0.75, "2027-02-01": 0.25}.get(start, 0.0)
        value = float(monthly.get(row.pod, 0.0)) * factor
        hire_inr += value
        hire_rows.append({"pod": row.pod, "start": start, "inr": value})

    ytd_active_quota = float(active.loc[active["month"] <= SNAP, "quota_inr"].sum())
    attainment = finance_ytd / ytd_active_quota if ytd_active_quota else None
    return {
        "active_ae": int((ae["status"] == "Active").sum()),
        "inactive_ae": int((ae["status"] != "Active").sum()),
        "planned_ae": int(planned_seats.sum()),
        "active_quota_inr": float(active["quota_inr"].sum()),
        "remaining_active_quota_inr": float(active.loc[active["month"] > SNAP, "quota_inr"].sum()),
        "ytd_active_quota_inr": ytd_active_quota,
        "attainment_vs_active_quota": attainment,
        "unallocated_vs_plan_inr": float(plan.sum() - active["quota_inr"].sum()),
        "offer_accepted_fy27_inr": hire_inr,
        "by_pod": {
            pod: {
                "plan_cr": cr(plan.get(pod, 0.0)),
                "active_quota_cr": cr(quota.get(pod, 0.0)),
                "ytd_quota_cr": cr(ytd_quota.get(pod, 0.0)),
                "remaining_quota_cr": cr(remaining.get(pod, 0.0)),
                "active_ae": int(seats.get(pod, 0)),
                "planned_ae": int(planned_seats.get(pod, 0)),
            }
            for pod in plan.index
        },
    }


def collections(invoices: pd.DataFrame) -> dict:
    inv = invoices.copy()
    for col in ("invoice_date", "due_date", "paid_date"):
        inv[col] = pd.to_datetime(inv[col])
    inv["ex_inr"] = inv["amount_ex_tax"] * inv["currency"].map(FX)
    ytd = inv[(inv["invoice_date"] >= FY27_START) & (inv["invoice_date"] <= SNAP)]
    paid = ytd[ytd["status"] == "Paid"]
    overdue = inv[inv["status"] == "Overdue"]
    return {
        "fy27_invoiced_cr": cr(ytd["ex_inr"].sum()),
        "fy27_paid_cr": cr(paid["ex_inr"].sum()),
        "fy27_open_cr": cr(ytd.loc[ytd["status"] == "Open", "ex_inr"].sum()),
        "overdue_cr": cr(overdue["ex_inr"].sum()),
        "overdue_n": int(len(overdue)),
        "credit_note_cr": cr(inv.loc[inv["status"] == "Credit Note", "ex_inr"].sum()),
        "median_days_to_pay": float((paid["paid_date"] - paid["invoice_date"]).dt.days.median()),
        "collection_rate": float(paid["ex_inr"].sum() / ytd["ex_inr"].sum()),
    }


def win_rates_and_cycle(deals: pd.DataFrame) -> dict:
    resolved = deals[deals["stage"].isin(["Closed Won", "Closed Lost", "Cold"])]
    won = deals[deals["stage"] == "Closed Won"]
    cyc = (won["close_date"] - won["create_date"]).dt.days
    cyc_pos = cyc[cyc >= 0]
    by_pod = {}
    for pod, g in won.groupby("pod"):
        days = (g["close_date"] - g["create_date"]).dt.days
        by_pod[pod] = float(days[days >= 0].median())
    by_type = {}
    for typ, g in won.groupby("deal_type"):
        days = (g["close_date"] - g["create_date"]).dt.days
        by_type[str(typ)] = float(days[days >= 0].median())
    return {
        "resolved_n": int(len(resolved)),
        "win_rate_count": float((resolved["stage"] == "Closed Won").mean()),
        "cycle_median_days": float(cyc_pos.median()),
        "cycle_p75_days": float(cyc_pos.quantile(0.75)),
        "cycle_by_pod_median": by_pod,
        "cycle_by_type_median": by_type,
        "stage_p": STAGE_P,
    }


def diagnosis(deals: pd.DataFrame, frames: dict[str, pd.DataFrame], cap: dict) -> dict:
    open_deals = deals[deals["stage"].isin(OPEN_STAGES)]
    slipped = open_deals[open_deals["close_date"] < SNAP]
    pushed = open_deals[open_deals["close_date_push_count"].fillna(0) >= 2]
    lost = deals[deals["stage"].isin(["Closed Lost", "Cold"])]
    reps = frames["Reps"]
    exits = reps[(reps["role"] == "Account Executive") & reps["exit_date"].notna()].copy()
    exits["exit_date"] = pd.to_datetime(exits["exit_date"])
    exits_ytd = exits[(exits["exit_date"] >= FY27_START) & (exits["exit_date"] <= SNAP)]
    accounts = frames["Accounts"]
    return {
        "open_n": int(len(open_deals)),
        "open_header_cr": cr(open_deals["amount_inr"].sum(skipna=True)),
        "slipped_n": int(len(slipped)),
        "slipped_cr": cr(slipped["amount_inr"].sum(skipna=True)),
        "pushed_2plus_value_share": float(pushed["book_inr"].sum(skipna=True) / open_deals["book_inr"].sum(skipna=True)),
        "pushed_2plus_n": int(len(pushed)),
        "null_amount_n": int(deals["amount"].isna().sum()),
        "null_deal_type_n": int(deals["deal_type"].isna().sum()),
        "null_lost_reason_n": int(lost["lost_reason"].isna().sum()),
        "lost_n": int(len(lost)),
        "dup_domains": int(accounts["domain"].duplicated().sum()),
        "india_spellings": int(accounts["country"].astype(str).str.strip().str.lower().isin(INDIA).sum()),
        "country_variants": int(accounts["country"].nunique()),
        "ae_exits_fy27_ytd": int(len(exits_ytd)),
        "enterprise_exits_since_aug": int(((exits["pod"] == "Enterprise Pod") & (exits["exit_date"] >= "2026-08-01") & (exits["exit_date"] <= SNAP)).sum()),
        "enterprise_active_ae": cap["by_pod"]["Enterprise Pod"]["active_ae"],
        "enterprise_planned_ae": cap["by_pod"]["Enterprise Pod"]["planned_ae"],
        "enterprise_plan_cr": cap["by_pod"]["Enterprise Pod"]["plan_cr"],
        "enterprise_quota_cr": cap["by_pod"]["Enterprise Pod"]["active_quota_cr"],
        "sdr_n": int((frames["Reps"]["role"] == "SDR").sum()),
        "sdr_manager": "Suresh Gill",
    }


def forecast_snapshot_bias(frames: dict[str, pd.DataFrame], finance: pd.DataFrame) -> dict:
    fcst = frames["Forecast Snapshots"].copy()
    fcst["snapshot_date"] = pd.to_datetime(fcst["snapshot_date"])
    f = finance.copy()
    f["month"] = pd.to_datetime(f["month"])
    actual = f.groupby("month")["bookings_inr"].sum()
    called = fcst.groupby("snapshot_date")[["commit_inr", "best_case_inr"]].sum()
    called = called[called.index >= FY27_START]
    joined = called.join(actual.rename("actual"), how="inner")
    return {
        "commit_cr": cr(joined["commit_inr"].sum()),
        "actual_cr": cr(joined["actual"].sum()),
        "commit_over_actual": float(joined["commit_inr"].sum() / joined["actual"].sum()),
        "best_over_actual": float(joined["best_case_inr"].sum() / joined["actual"].sum()),
    }


def score_existing_clients(frames: dict[str, pd.DataFrame], deals: pd.DataFrame) -> pd.DataFrame:
    crq = frames["CRQ Questionnaire"].copy()
    crq["submitted_date"] = pd.to_datetime(crq["submitted_date"])
    crq["last_vapt_date"] = pd.to_datetime(crq["last_vapt_date"], errors="coerce")
    crq = crq.sort_values("submitted_date").drop_duplicates("account_id", keep="last")
    accounts = frames["Accounts"]
    contacts = frames["Contacts"].copy()
    crq = crq.merge(
        accounts[["account_id", "account_name", "industry", "segment", "country_canon", "employee_band", "is_regulated", "domain"]],
        on="account_id",
        how="left",
    )

    def yn(series: pd.Series) -> pd.Series:
        return series.astype(str).str.strip().str.lower().eq("yes")

    insured = yn(crq["cyber_insurance_in_place"])
    renewal = crq["policy_renewal_month"].astype(str).str.strip().isin(RENEWAL_WINDOW)
    vapt_stale = crq["last_vapt_date"].isna() | (crq["last_vapt_date"] < SNAP - pd.Timedelta(days=365))
    no_ir = ~yn(crq["ir_retainer_in_place"])
    ai_gap = yn(crq["ai_tools_in_production"]) & ~yn(crq["ai_governance_policy"])
    edr = pd.to_numeric(crq["edr_coverage_pct"], errors="coerce")
    mfa = pd.to_numeric(crq["mfa_coverage_pct"], errors="coerce")
    edr_low = edr.isna() | (edr < 80)
    mfa_low = mfa.isna() | (mfa < 90)
    incident = yn(crq["incident_in_last_24m"])
    loss = pd.to_numeric(crq["estimated_annual_loss_inr_cr"], errors="coerce").fillna(0.0)
    regulated = crq["is_regulated"].astype(str).str.strip().str.lower().eq("yes")
    segment_pts = crq["segment"].map({"Enterprise": 12, "Mid-Market": 8, "SMB": 4}).fillna(4)
    # Modelled loss is the only CRQ field that rank-orders FY27 wins (see validate_scores).
    # Gap flags choose the SKU and add a small urgency weight. They do not pretend to be a win model.
    crq["score"] = (
        loss.rank(method="average", pct=True) * 40
        + segment_pts
        + np.where(insured & renewal, 12, 0)
        + np.where(~insured, 8, 0)
        + np.where(vapt_stale, 8, 0)
        + np.where(ai_gap, 8, 0)
        + np.where(no_ir, 5, 0)
        + np.where(incident, 5, 0)
        + np.where(regulated, 4, 0)
    )

    def offer(row) -> tuple[str, str]:
        # Order follows FY27 win counts, not the size of the gap. ISO 42001 has 8 wins; cyber insurance has 131.
        if bool(row["_renew"]):
            return "cyber_ins", "Cyber policy renews inside Nov–Mar"
        if bool(row["_uninsured"]):
            return "cyber_ins", "No cyber insurance on the CRQ"
        if bool(row["_vapt"]):
            return "vapt", "No VAPT in the last 12 months"
        if bool(row["_no_ir"]):
            return "ir_retainer", "No incident-response retainer"
        if bool(row["_ai"]):
            return "iso_42001", "AI tools in production and no AI governance policy"
        if bool(row["_edr"]):
            return "managed_edr", "EDR coverage under 80% or blank"
        return "gordon_risk", "Modelled loss with no single control gap"

    crq["_ai"] = ai_gap.to_numpy()
    crq["_renew"] = (insured & renewal).to_numpy()
    crq["_uninsured"] = (~insured).to_numpy()
    crq["_vapt"] = vapt_stale.to_numpy()
    crq["_no_ir"] = no_ir.to_numpy()
    crq["_edr"] = edr_low.to_numpy()
    chosen = crq.apply(offer, axis=1, result_type="expand")
    crq["sku"] = chosen[0]
    crq["trigger"] = chosen[1]

    # Do not pursue accounts already in late stage on the same motion.
    late_open = deals[deals["stage"].isin(["Procurement", "Negotiation", "Signed PO Received", "Invoice Request", "Invoice Sent"])]
    late_accounts = set(late_open["account_id"])
    crq["late_open_deal"] = crq["account_id"].isin(late_accounts)
    crq.loc[crq["late_open_deal"], "score"] = crq.loc[crq["late_open_deal"], "score"] - 30

    won_accounts = set(deals.loc[deals["stage"] == "Closed Won", "account_id"])
    crq["is_client"] = crq["account_id"].isin(won_accounts)

    # Contact: security, then finance, then the respondent.
    contacts["rank"] = np.select(
        [contacts["department"].eq("Security"), contacts["department"].eq("Finance"), contacts["department"].eq("IT")],
        [0, 1, 2],
        default=3,
    )
    seniority_rank = {"C-Level": 0, "VP": 1, "Director": 2, "Manager": 3, "Individual Contributor": 4}
    contacts["srank"] = contacts["seniority"].map(seniority_rank).fillna(5)
    best = contacts.sort_values(["rank", "srank"]).drop_duplicates("account_id")
    crq = crq.merge(
        best[["account_id", "contact_id", "first_name", "last_name", "job_title", "seniority", "department"]],
        on="account_id",
        how="left",
    )
    products = frames["Products"].set_index("sku_code")["product_name"]
    crq["sku_name"] = crq["sku"].map(products)
    crq["loss_cr"] = loss.to_numpy()
    return crq.sort_values(["score", "loss_cr"], ascending=False)


def _quintiles(df: pd.DataFrame, col: str) -> list[dict]:
    work = df.copy()
    work["quintile"] = pd.qcut(work[col], 5, labels=["Q1 lowest", "Q2", "Q3", "Q4", "Q5 highest"], duplicates="drop")
    table = work.groupby("quintile", observed=True).agg(n=("account_id", "count"), win_rate=("won_fy27", "mean"))
    return [
        {"quintile": str(i), "n": int(row.n), "fy27_win_rate": round(float(row.win_rate), 4)}
        for i, row in table.iterrows()
    ]


def validate_scores(scored: pd.DataFrame, deals: pd.DataFrame) -> dict:
    """Out-of-time check: CRQ submitted before FY27, against a FY27 win.

    Modelled annual loss rank-orders wins. A pure 'more gaps' score does not:
    uninsured accounts bought a cyber policy 2.4% of the time, insured accounts 16.7%.
    The book renews what it already sold.
    """
    fy_wins = deals[(deals["stage"] == "Closed Won") & (deals["close_date"] >= FY27_START) & (deals["close_date"] <= SNAP)]
    won_ids = set(fy_wins["account_id"])
    base = scored[scored["submitted_date"] < FY27_START].copy()
    base["won_fy27"] = base["account_id"].isin(won_ids)
    loss = pd.to_numeric(base["estimated_annual_loss_inr_cr"], errors="coerce").fillna(0.0)
    insured = base["cyber_insurance_in_place"].astype(str).str.strip().str.lower().eq("yes")
    bought_cyber = set(fy_wins.loc[fy_wins["primary_sku_code"].eq("cyber_ins"), "account_id"])
    return {
        "population": "CRQ submitted before 1 Apr 2026. Label is any Closed Won with a close date in FY27 through 31 Oct.",
        "n": int(len(base)),
        "score_quintiles": _quintiles(base, "score"),
        "loss_quintiles": _quintiles(base.assign(loss_rank=loss), "loss_rank"),
        "uninsured_n": int((~insured).sum()),
        "uninsured_cyber_win_rate": float(base.loc[~insured, "account_id"].isin(bought_cyber).mean()),
        "insured_cyber_win_rate": float(base.loc[insured, "account_id"].isin(bought_cyber).mean()),
        "note": "Loss quintiles are the validated ranking signal. Gap flags select the SKU. They were tested and do not rank-order wins.",
    }


def new_logo_lists(deals: pd.DataFrame, frames: dict[str, pd.DataFrame]) -> tuple[pd.DataFrame, pd.DataFrame]:
    accounts = frames["Accounts"]
    contacts = frames["Contacts"]
    won_ids = set(deals.loc[deals["stage"] == "Closed Won", "account_id"])
    open_ids = set(deals.loc[deals["stage"].isin(OPEN_STAGES), "account_id"])
    prospects = accounts[~accounts["account_id"].isin(won_ids)].copy()
    prospects = prospects[prospects["country_canon"].eq("India") | prospects["country"].astype(str).str.strip().str.lower().isin(INDIA)]
    band_points = {"5001+": 30, "1001-5000": 24, "501-1000": 18, "201-500": 12, "51-200": 8, "11-50": 4, "1-10": 1}
    prospects["band_pts"] = prospects["employee_band"].map(band_points).fillna(6)
    regulated = prospects["is_regulated"].astype(str).str.strip().str.lower().eq("yes")
    industry_pts = prospects["industry"].map({"BFSI": 25, "IT/ITES": 18, "Healthcare": 16, "Manufacturing": 14}).fillna(8)
    prospects["score"] = prospects["band_pts"] + np.where(regulated, 15, 0) + industry_pts + np.where(prospects["account_id"].isin(open_ids), -20, 0)
    prospects["has_open_deal"] = prospects["account_id"].isin(open_ids)

    sec = contacts[contacts["department"].isin(["Security", "IT", "Finance"])]
    sec = sec.sort_values("seniority").drop_duplicates("account_id")
    prospects = prospects.merge(sec[["account_id", "first_name", "last_name", "job_title", "department"]], on="account_id", how="left")

    linkedin = prospects[prospects["segment"].isin(["Enterprise", "Mid-Market"])].sort_values("score", ascending=False)
    linkedin = linkedin.copy()
    linkedin["sku"] = np.where(linkedin["industry"].eq("BFSI"), "rbi_cyber", np.where(linkedin["industry"].eq("IT/ITES"), "soc2_type1", "vapt"))
    linkedin["reason"] = np.where(
        linkedin["industry"].eq("BFSI"),
        "India BFSI logo with no won deal. Lead with the RBI cyber framework, then VAPT.",
        np.where(
            linkedin["industry"].eq("IT/ITES"),
            "India technology logo with no won deal. Lead with SOC 2 Type I.",
            "India logo with no won deal. Lead with VAPT.",
        ),
    )
    calling = prospects[prospects["industry"].isin(["BFSI", "Manufacturing", "Healthcare"])].sort_values("score", ascending=False).copy()
    calling["sku"] = np.where(calling["industry"].eq("Manufacturing"), "iso_27001", "vapt")
    calling["reason"] = "No won deal, industry buys on a call (BFSI, manufacturing, healthcare). Lead with the SKU, book a meeting, do not email."
    return linkedin, calling


def extract_note_signals(notes: pd.DataFrame, deals: pd.DataFrame) -> pd.DataFrame:
    """Pull structured fields out of call notes. Rules, not a model.

    The notes repeat a small set of phrases. A regex gets budget, discount
    pressure, a named competitor and the next step. An LLM is the wrong tool
    for a pattern this stable.
    """
    import re

    note = notes.copy()
    note["note_date"] = pd.to_datetime(note["note_date"])
    note = note.merge(deals[["deal_id", "account_id"]], on="deal_id", how="left")
    note = note.dropna(subset=["account_id"]).sort_values("note_date")
    latest = note.drop_duplicates("account_id", keep="last")
    rows = []
    for rec in latest.itertuples(index=False):
        text = rec.note_text if isinstance(rec.note_text, str) else ""
        low = text.lower()
        competitor = None
        match = re.search(r"talking to ([A-Z][A-Za-z0-9&.\- ]{2,40})", text)
        if match:
            competitor = match.group(1).strip().rstrip(".")
        next_step = None
        step = re.search(r"Next step: ([^\.]+)", text)
        if step:
            next_step = step.group(1).strip()
        if "no budget" in low or "budget not approved" in low:
            budget = "no budget line yet"
        elif "budget" in low:
            budget = "budget was discussed"
        else:
            budget = None
        rows.append({
            "account_id": rec.account_id,
            "note_date": str(pd.Timestamp(rec.note_date).date()),
            "budget": budget,
            "asked_discount": "discount" in low,
            "competitor": competitor,
            "next_step": next_step,
        })
    return pd.DataFrame(rows)


def render_outreach(top: pd.DataFrame, signals: pd.DataFrame | None = None) -> list[dict]:
    signal_by_account = {}
    if signals is not None and len(signals):
        signal_by_account = signals.set_index("account_id").to_dict(orient="index")
    messages = []
    for rank, row in enumerate(top.itertuples(index=False), start=1):
        name = f"{row.first_name} {row.last_name}".strip() if pd.notna(row.first_name) else "there"
        title = row.job_title if pd.notna(row.job_title) else "the security lead"
        loss = row.loss_cr if pd.notna(row.loss_cr) else None
        loss_bit = f" The questionnaire puts modelled annual loss at ₹{loss:.1f} Cr." if loss else ""
        concern = row.top_concern if pd.notna(row.top_concern) else "the control gaps on the questionnaire"
        sku = row.sku_name if pd.notna(row.sku_name) else row.sku
        signal = signal_by_account.get(row.account_id, {})

        def _text(value):
            if value is None:
                return None
            if isinstance(value, float) and value != value:
                return None
            value = str(value).strip()
            return value or None

        extra = ""
        if signal:
            bits = []
            budget = _text(signal.get("budget"))
            competitor = _text(signal.get("competitor"))
            next_step = _text(signal.get("next_step"))
            if budget:
                bits.append(budget)
            if competitor:
                bits.append(f"they have also been talking to {competitor}")
            if next_step:
                bits.append(f"last agreed next step was {next_step}")
            if bits:
                extra = " From the last call note: " + "; ".join(bits) + "."
        linkedin = (
            f"{name} — {row.account_name} already shared a CRQ with us. "
            f"The gap that matters this quarter is {row.trigger.lower()}. "
            f"You flagged {concern.lower()}.{loss_bit} "
            f"I would like 20 minutes to walk through what {sku} changes on that number, "
            f"using your own questionnaire rather than a generic pitch. "
            f"I can do a call next week. No deck in advance.{extra}"
        )
        call = (
            f"Opener: {name}, this is Mitigata. You completed our cyber risk questionnaire for {row.account_name}. "
            f"I am calling because {row.trigger.lower()}, and you named {concern.lower()} as the top concern.{loss_bit}\n"
            f"Ask: Is closing that gap still on the calendar before year-end, or has it slipped?\n"
            f"If yes: The product we would start with is {sku}. Can we put 20 minutes with you and the person who signs, this week or next?\n"
            f"If busy: I will send nothing by email. I will connect on LinkedIn with the one gap and hold a slot. What day should I call back?\n"
            f"Do not offer a discount on this call. Floor is 10 percent, and only after procurement, with manager approval above that.{extra}"
        )
        messages.append({
            "rank": rank,
            "account_id": row.account_id,
            "account_name": row.account_name,
            "contact": name if pd.notna(row.first_name) else None,
            "job_title": None if pd.isna(row.job_title) else row.job_title,
            "score": round(float(row.score), 1),
            "sku": row.sku,
            "sku_name": sku,
            "trigger": row.trigger,
            "note_signal": {
                "budget": budget,
                "competitor": competitor,
                "next_step": next_step,
                "asked_discount": bool(signal.get("asked_discount")) if signal else False,
            } if signal else None,
            "linkedin_message": linkedin,
            "call_script": call,
        })
    return messages


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    LISTS.mkdir(parents=True, exist_ok=True)
    frames = prepare(load())
    deals = frames["Deals"]
    bridge = bookings_bridge(deals, frames["Finance Bookings"])
    open_deals = forecast_open_pipeline(deals)
    pipeline_inr = float(open_deals["expected_inr"].sum())
    unborn = unborn_bookings(deals, frames["Finance Bookings"])
    cap = capacity(frames, bridge["finance_inr"])
    coll = collections(frames["Invoices"])
    rates = win_rates_and_cycle(deals)
    diag = diagnosis(deals, frames, cap)
    bias = forecast_snapshot_bias(frames, frames["Finance Bookings"])

    pipe_month = open_deals.groupby("expected_month")["expected_inr"].sum()
    pipe_pod = open_deals.groupby("pod")["expected_inr"].sum()
    future_months = []
    unborn_by_month = {r["month"]: r for r in unborn["months"]}
    for month in FUTURE_MONTHS:
        key = str(month.date())
        p = float(pipe_month.get(month, 0.0))
        u = float(unborn_by_month[key]["unborn_inr"])
        future_months.append({
            "month": key,
            "pipeline_inr": p,
            "unborn_inr": u,
            "total_inr": p + u,
            "pipeline_cr": cr(p),
            "unborn_cr": cr(u),
            "total_cr": cr(p + u),
        })
    future_inr = pipeline_inr + unborn["total_inr"]
    base_inr = bridge["finance_inr"] + future_inr
    # Low: keep the pipeline yield but assume half the historical creation rate, and a further 15% slip.
    low_inr = bridge["finance_inr"] + pipeline_inr * 0.85 + unborn["total_inr"] * 0.50
    # High: drop the stale-stage and push haircuts by rescaling pipeline 1/0.7 roughly via removing only the 0.85 in-window timing, plus full unborn and accepted hires.
    high_inr = bridge["finance_inr"] + pipeline_inr / 0.85 + unborn["total_inr"] * 1.10 + cap["offer_accepted_fy27_inr"]

    # Pod future: split unborn by FY27 YTD finance pod mix. Pipeline is already by pod.
    pod_mix = frames["Finance Bookings"]
    pod_mix = pod_mix[pod_mix["fiscal_year"] == "FY27"].groupby("pod")["bookings_inr"].sum()
    pod_mix = pod_mix / pod_mix.sum()
    pod_forecast = {}
    for pod, share in pod_mix.items():
        ytd = float(frames["Finance Bookings"].loc[
            (frames["Finance Bookings"]["fiscal_year"] == "FY27") & (frames["Finance Bookings"]["pod"] == pod),
            "bookings_inr",
        ].sum())
        pipe = float(pipe_pod.get(pod, 0.0))
        unb = unborn["total_inr"] * float(share)
        pod_forecast[pod] = {
            "ytd_cr": cr(ytd),
            "pipeline_cr": cr(pipe),
            "unborn_cr": cr(unb),
            "landing_cr": cr(ytd + pipe + unb),
        }

    scored = score_existing_clients(frames, deals)
    validation = validate_scores(scored, deals)
    pursue = scored[(scored["score"] >= 40) & (~scored["late_open_deal"])].copy()
    top50 = pursue.head(50)
    top20 = pursue.head(20)
    linkedin, calling = new_logo_lists(deals, frames)

    cols = ["account_id", "account_name", "segment", "industry", "country_canon", "score", "sku", "sku_name", "trigger", "loss_cr", "top_concern", "first_name", "last_name", "job_title", "department"]
    top50[cols].to_csv(LISTS / "existing_client_top50.csv", index=False)
    pursue.head(200)[cols].to_csv(LISTS / "existing_client_ranked.csv", index=False)
    linkedin.head(80)[["account_id", "account_name", "segment", "industry", "employee_band", "is_regulated", "score", "sku", "reason", "first_name", "last_name", "job_title"]].to_csv(LISTS / "linkedin_new_logos.csv", index=False)
    calling.head(80)[["account_id", "account_name", "segment", "industry", "employee_band", "is_regulated", "score", "sku", "reason", "first_name", "last_name", "job_title"]].to_csv(LISTS / "calling_new_logos.csv", index=False)
    signals = extract_note_signals(frames["Call Notes"], deals)
    signals.to_csv(OUT / "call_note_signals.csv", index=False)
    messages = render_outreach(top20, signals)
    (OUT / "top20_outreach.json").write_text(json.dumps(messages, indent=2))

    # Historical CRQ cross-sell yield, to size the motion.
    fy_wins = deals[(deals["stage"] == "Closed Won") & (deals["close_date"] >= FY27_START) & (deals["close_date"] <= SNAP)]
    client_wins = fy_wins[fy_wins["account_id"].isin(set(scored["account_id"]))]
    campaigns = frames["Campaigns"].copy()
    camp_book = fy_wins.groupby("campaign_id")["book_inr"].sum()
    campaigns["bookings_inr"] = campaigns["campaign_id"].map(camp_book).fillna(0.0)
    campaigns["roi"] = np.where(campaigns["spend_inr"] > 0, campaigns["bookings_inr"] / campaigns["spend_inr"], np.nan)
    camp_out = campaigns[["campaign_id", "campaign_name", "campaign_type", "spend_inr", "bookings_inr", "roi"]].sort_values("bookings_inr", ascending=False)
    camp_out.to_csv(OUT / "campaign_roi.csv", index=False)

    sku_median = {}
    for sku in ("cyber_ins", "vapt", "ir_retainer", "iso_42001", "managed_edr"):
        values = fy_wins.loc[fy_wins["primary_sku_code"].eq(sku), "book_inr"]
        sku_median[sku] = float(values.median()) if len(values) else None
    # Pilot: top 50, close rate lifted from the 2.4% uninsured base to 10% because these accounts get a named owner and a call. Not a historical rate.
    pilot_close = 0.10
    pilot_value = float(top50["sku"].map(sku_median).fillna(sku_median["cyber_ins"]).sum()) * pilot_close

    motion = {
        "scored_accounts": int(len(scored)),
        "pursue_n": int(len(pursue)),
        "fy27_bookings_on_crq_accounts_cr": cr(client_wins["book_inr"].sum(skipna=True)),
        "fy27_wins_on_crq_accounts": int(len(client_wins)),
        "uninsured_n": int((~scored["cyber_insurance_in_place"].astype(str).str.lower().eq("yes")).sum()),
        "pilot_accounts": 50,
        "pilot_close_rate_assumption": pilot_close,
        "pilot_inr": pilot_value,
        "pilot_cr": cr(pilot_value),
        "sku_median_inr": sku_median,
        "existing_client_campaign_cr": cr(float(camp_book.get("C20", 0.0))),
        "existing_client_spend_inr": float(campaigns.loc[campaigns["campaign_id"].eq("C20"), "spend_inr"].sum()),
    }

    metrics = {
        "snapshot": str(SNAP.date()),
        "bridge": bridge,
        "collections": coll,
        "rates": rates,
        "diagnosis": diag,
        "forecast_bias": bias,
        "capacity": cap,
        "pipeline_expected_inr": pipeline_inr,
        "pipeline_expected_cr": cr(pipeline_inr),
        "open_deals_valued": int(len(open_deals)),
        "unborn": {
            "run_rate_cr": cr(unborn["trailing_3m_run_rate_inr"]),
            "total_cr": cr(unborn["total_inr"]),
            "months": [{**r, "unborn_cr": cr(r["unborn_inr"])} for r in unborn["months"]],
        },
        "future_months": future_months,
        "future_cr": cr(future_inr),
        "landing_base_cr": cr(base_inr),
        "landing_low_cr": cr(low_inr),
        "landing_high_cr": cr(high_inr),
        "commit_inr": bridge["finance_inr"] + cap["remaining_active_quota_inr"],
        "commit_cr": cr(bridge["finance_inr"] + cap["remaining_active_quota_inr"]),
        "stretch_cr": cr(base_inr),
        "landing_base_inr": base_inr,
        "landing_low_inr": low_inr,
        "landing_high_inr": high_inr,
        "pod_forecast": pod_forecast,
        "gap_to_398_cr": cr(398e7 - base_inr),
        "score_validation": validation,
        "motion": motion,
        "crm_pipeline_snapshot_cr": 441.6056,
        "crm_pipeline_snapshot_deals": 2703,
    }
    # Pipeline snapshot cross-check is computed, not hardcoded, below.
    snap = frames["Pipeline Snapshots"]
    snap["snapshot_date"] = pd.to_datetime(snap["snapshot_date"])
    last = snap[snap["snapshot_date"] == SNAP]
    metrics["crm_pipeline_snapshot_cr"] = cr(last["open_value_inr"].sum())
    metrics["crm_pipeline_snapshot_deals"] = int(last["open_deals"].sum())

    (OUT / "metrics.json").write_text(json.dumps(metrics, indent=2, default=str))
    open_deals.groupby(["pod", "stage"])["expected_inr"].sum().reset_index().to_csv(OUT / "pipeline_expected_by_pod_stage.csv", index=False)
    print(json.dumps({
        "finance_cr": metrics["bridge"]["finance_cr"],
        "crm_raw_cr": metrics["bridge"]["crm_raw_cr"],
        "pipeline_cr": metrics["pipeline_expected_cr"],
        "unborn_cr": metrics["unborn"]["total_cr"],
        "base": metrics["landing_base_cr"],
        "low": metrics["landing_low_cr"],
        "high": metrics["landing_high_cr"],
        "months": metrics["future_months"],
        "pods": metrics["pod_forecast"],
        "validation": validation,
        "motion": motion,
        "cap_remaining": cr(cap["remaining_active_quota_inr"]),
        "attainment": cap["attainment_vs_active_quota"],
        "hire": cr(cap["offer_accepted_fy27_inr"]),
        "collections": coll,
        "bias": bias,
    }, indent=2, default=str))


if __name__ == "__main__":
    main()
