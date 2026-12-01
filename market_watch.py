"""
market_watch.py — LoaniQ Market Watch & Credit Benchmark Engine
Reads live data directly from LoaniQ_Market_Watch_Master.xlsx (quarterly editable)
and integrates across:
  1. Soft Eligibility Engine (Product benchmarks: ROI Min/Max Avg, FOIR, LTV, Tenure)
  2. Soft Dashboard & Final Approval Dashboard (Top 3 Banks, Top 3 NBFCs, Full Top 20 Match)
  3. Dedicated Market Watch Navigation Tab (Full Product_Benchmarks + Top 10 Banks & Top 10 NBFCs)
"""

from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import streamlit as st

PROJECT_DIR = Path(r"D:\My Projects\loaniq\BankStatementAnalyzer")

MARKET_WATCH_WORKBOOKS = [
    "LoaniQ_Market_Watch_Master.xlsx",
    "LoaniQ_Integrated_Market_Watch_Eligibility.xlsx",
]

# Maps app.py product keys -> Market Watch Excel product codes
APP_TO_MW_PRODUCT = {
    "Home Loan": "HL",
    "HL": "HL",
    "LAP": "LAP",
    "Loan Against Property": "LAP",
    "Personal Loan": "PL",
    "PL": "PL",
    "Business Loan": "UBL",
    "Unsecured Business Loan": "UBL",
    "UBL": "UBL",
}

MW_TO_DISPLAY_NAME = {
    "HL": "Home Loan (HL)",
    "LAP": "Loan Against Property (LAP)",
    "PL": "Personal Loan (PL)",
    "UBL": "Unsecured Business Loan (UBL)",
}

SHEET_MAP = {
    "HL": "HL_Top20",
    "LAP": "LAP_Top20",
    "PL": "PL_Top20",
    "UBL": "UBL_Top20",
}


def _q0(val: Decimal) -> Decimal:
    return val.quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def _q2(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _fmt_inr(amount: Any) -> str:
    if amount is None:
        return "—"
    dec = _q0(Decimal(str(amount)))
    sign = "-" if dec < 0 else ""
    return f"{sign}₹ {abs(int(dec)):,}"


def _resolve_mw_excel(custom_path: Optional[str] = None) -> Optional[Path]:
    candidates: List[Path] = []
    if custom_path:
        candidates.append(Path(custom_path))
    search_dirs = [PROJECT_DIR, Path(__file__).resolve().parent, Path.cwd()]
    for folder in search_dirs:
        for fname in MARKET_WATCH_WORKBOOKS:
            candidates.append(folder / fname)
    for p in candidates:
        if p.exists() and p.is_file():
            return p
    return None


def _to_numeric_or_na(val: Any) -> Optional[float]:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("%", "")
    if not s or "not available" in s.lower():
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _compute_benchmarks_from_lenders(lenders_df: pd.DataFrame) -> pd.DataFrame:
    """
    Computes live benchmarks from the 20 lenders per product so quarterly edits
    in LoaniQ_Market_Watch_Master.xlsx immediately update all calculations.
    """
    rows: List[Dict[str, Any]] = []
    for prod in ["HL", "LAP", "PL", "UBL"]:
        sub = lenders_df[lenders_df["product"] == prod]
        if sub.empty:
            continue
        segments = [
            ("Top 20 (10 Banks + 10 NBFCs)", sub),
            ("Top 10 Banks", sub[sub["lender_type"] == "Bank"]),
            ("Top 10 NBFCs", sub[sub["lender_type"] == "NBFC"]),
        ]
        for seg_name, seg_df in segments:
            if seg_df.empty:
                continue
            fc_vals = seg_df["foreclosure_num"].dropna()
            pp_vals = seg_df["part_payment_num"].dropna()
            rows.append(
                {
                    "product": prod,
                    "product_name": MW_TO_DISPLAY_NAME.get(prod, prod),
                    "segment": seg_name,
                    "lender_count": int(len(seg_df)),
                    "roi_min_benchmark_pct": round(float(seg_df["roi_min_pct"].mean()), 2),
                    "roi_max_benchmark_pct": round(float(seg_df["roi_max_pct"].mean()), 2),
                    "ltv_benchmark_pct": int(round(float(seg_df["ltv_max_pct"].mean()), 0)),
                    "foir_benchmark_pct": int(round(float(seg_df["foir_max_pct"].mean()), 0)),
                    "foreclosure_min_pct": round(float(fc_vals.min()), 2) if not fc_vals.empty else None,
                    "part_payment_min_pct": round(float(pp_vals.min()), 2) if not pp_vals.empty else None,
                    "max_tenure_benchmark_yrs": int(round(float(seg_df["max_tenure_yrs"].mean()), 0)),
                }
            )
    return pd.DataFrame(rows)


def load_market_watch_bundle(excel_path: Optional[str] = None) -> Dict[str, Any]:
    """
    Loads LoaniQ_Market_Watch_Master.xlsx and returns a dictionary with:
      - benchmarks_df: 12-row benchmark summary across HL, LAP, PL, UBL
      - lenders_df: 80-row Top 10 Banks + Top 10 NBFCs lender table
      - source_name: filename loaded
      - workbook_path: resolved path string
    """
    resolved = _resolve_mw_excel(excel_path)
    if resolved is None:
        return {
            "benchmarks_df": pd.DataFrame(),
            "lenders_df": pd.DataFrame(),
            "source_name": "Not Found",
            "workbook_path": None,
        }

    xl = pd.ExcelFile(resolved)
    lender_frames: List[pd.DataFrame] = []

    for prod, sheet in SHEET_MAP.items():
        if sheet not in xl.sheet_names:
            continue
        raw = pd.read_excel(xl, sheet_name=sheet, header=3)
        raw = raw[pd.to_numeric(raw["rank"], errors="coerce").notna()].copy()
        raw["rank"] = raw["rank"].astype(int)
        raw["product"] = prod
        raw["product_name"] = MW_TO_DISPLAY_NAME.get(prod, prod)
        raw["roi_min_pct"] = pd.to_numeric(raw["roi_min_pct"], errors="coerce")
        raw["roi_max_pct"] = pd.to_numeric(raw["roi_max_pct"], errors="coerce")
        raw["ltv_max_pct"] = pd.to_numeric(raw["ltv_max_pct"], errors="coerce").fillna(0).astype(int)
        raw["foir_max_pct"] = pd.to_numeric(raw["foir_max_pct"], errors="coerce").fillna(0).astype(int)
        raw["max_tenure_yrs"] = pd.to_numeric(raw["max_tenure_yrs"], errors="coerce").fillna(1).astype(int)

        raw["foreclosure_num"] = raw["foreclosure_pct"].apply(_to_numeric_or_na)
        raw["part_payment_num"] = raw["part_payment_pct"].apply(_to_numeric_or_na)
        raw["foreclosure_display"] = raw["foreclosure_num"].apply(
            lambda x: f"{x:.2f}%" if x is not None else "Details not available"
        )
        raw["part_payment_display"] = raw["part_payment_num"].apply(
            lambda x: f"{x:.2f}%" if x is not None else "Details not available"
        )
        raw["roi_range_display"] = raw.apply(
            lambda r: f"{r['roi_min_pct']:.2f}% – {r['roi_max_pct']:.2f}%", axis=1
        )
        raw["source_status_notes"] = raw["source_status_notes"].fillna("")
        lender_frames.append(raw)

    lenders_df = pd.concat(lender_frames, ignore_index=True) if lender_frames else pd.DataFrame()
    benchmarks_df = _compute_benchmarks_from_lenders(lenders_df) if not lenders_df.empty else pd.DataFrame()

    return {
        "benchmarks_df": benchmarks_df,
        "lenders_df": lenders_df,
        "source_name": resolved.name,
        "workbook_path": str(resolved),
    }


def get_mw_benchmark_for_product(
    mw_bundle: Dict[str, Any],
    app_product: str,
    segment: str = "Top 20 (10 Banks + 10 NBFCs)",
) -> Optional[Dict[str, Any]]:
    """Returns the Market Watch benchmark row for the given app product & segment."""
    bm_df = mw_bundle.get("benchmarks_df")
    if bm_df is None or bm_df.empty:
        return None
    mw_prod = APP_TO_MW_PRODUCT.get(app_product, "HL")
    sub = bm_df[(bm_df["product"] == mw_prod) & (bm_df["segment"] == segment)]
    if sub.empty:
        sub = bm_df[bm_df["product"] == mw_prod]
    return sub.iloc[0].to_dict() if not sub.empty else None


def _compute_ple_decimal(rate_pa: Decimal, tenure_years: int) -> Decimal:
    months = max(1, int(tenure_years) * 12)
    if rate_pa <= Decimal("0"):
        return _q2(Decimal("100000") / Decimal(months))
    monthly_rate = rate_pa / Decimal("1200")
    factor = (Decimal("1") + monthly_rate) ** months
    return _q2(Decimal("100000") * (monthly_rate * factor) / (factor - Decimal("1")))


def _loan_from_emi(eligible_emi: Decimal, roi_pa: Decimal, tenure_yrs: int) -> Decimal:
    if eligible_emi <= Decimal("0") or tenure_yrs <= 0:
        return Decimal("0")
    ple = _compute_ple_decimal(roi_pa, tenure_yrs)
    if ple <= Decimal("0"):
        return Decimal("0")
    return _q0((eligible_emi / ple) * Decimal("100000"))


def build_mw_lender_offers_for_eligibility(
    mw_bundle: Dict[str, Any],
    app_product: str,
    emp_type: str,
    monthly_income: Decimal,
    existing_emi: Decimal,
    eligible_emi_benchmark: Decimal,
    eff_tenure_yrs: int,
    collateral_value: Decimal = Decimal("0"),
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], pd.DataFrame, Optional[Dict[str, Any]]]:
    """
    Uses Market Watch Top 10 Banks & Top 10 NBFCs to compute:
      - top3_banks: Top 3 Banks sorted by lowest ROI with exact eligible loan amount
      - top3_nbfcs: Top 3 NBFCs sorted by lowest ROI with exact eligible loan amount
      - all20_df: Full 20-lender comparison table for the borrower
      - bm_row: Top 20 aggregate benchmark row
    """
    lenders_df = mw_bundle.get("lenders_df")
    bm_row = get_mw_benchmark_for_product(mw_bundle, app_product, "Top 20 (10 Banks + 10 NBFCs)")
    if lenders_df is None or lenders_df.empty:
        return [], [], pd.DataFrame(), bm_row

    mw_prod = APP_TO_MW_PRODUCT.get(app_product, "HL")
    sub = lenders_df[lenders_df["product"] == mw_prod].copy()
    is_secured = mw_prod in ("HL", "LAP")

    all_rows: List[Dict[str, Any]] = []
    for _, row in sub.iterrows():
        l_roi_min = Decimal(str(row["roi_min_pct"]))
        l_roi_max = Decimal(str(row["roi_max_pct"]))
        l_foir = Decimal(str(row["foir_max_pct"])) / Decimal("100")
        l_ltv = Decimal(str(row["ltv_max_pct"])) / Decimal("100")
        l_max_ten = int(row["max_tenure_yrs"])
        if mw_prod == "HL" and emp_type != "Salaried":
            l_max_ten = min(l_max_ten, 25)
        applied_ten = max(1, min(int(eff_tenure_yrs), l_max_ten))

        # Lender-specific available EMI using lender's FOIR norm (bounded conservatively if cash/thin-file)
        l_gross_emi = monthly_income * l_foir
        l_avail_emi = max(Decimal("0"), l_gross_emi - existing_emi)
        # Use minimum of lender-specific available EMI and soft/hard risk-adjusted EMI
        effective_emi = min(l_avail_emi, eligible_emi_benchmark) if eligible_emi_benchmark > Decimal("0") else l_avail_emi

        inc_loan = _loan_from_emi(effective_emi, l_roi_min, applied_ten)
        if is_secured and collateral_value > Decimal("0") and l_ltv > Decimal("0"):
            ltv_cap = _q0(collateral_value * l_ltv)
            final_loan = min(inc_loan, ltv_cap)
        else:
            final_loan = inc_loan

        ple_lender = _compute_ple_decimal(l_roi_min, applied_ten)
        est_emi = _q0((final_loan / Decimal("100000")) * ple_lender) if final_loan > Decimal("0") else Decimal("0")

        all_rows.append(
            {
                "Rank": int(row["rank"]),
                "Lender": row["lender_name"],
                "Category": row["lender_type"],
                "ROI Range": row["roi_range_display"],
                "Min ROI (%)": float(l_roi_min),
                "Max ROI (%)": float(l_roi_max),
                "FOIR (%)": int(row["foir_max_pct"]),
                "LTV (%)": int(row["ltv_max_pct"]),
                "Tenure": f"{applied_ten} Yrs",
                "applied_ten_yrs": applied_ten,
                "Max Eligible Loan": _fmt_inr(final_loan),
                "amount_num": int(final_loan),
                "Est. Starting EMI": _fmt_inr(est_emi),
                "Foreclosure": row["foreclosure_display"],
                "Part-Payment": row["part_payment_display"],
                "Notes": row["source_status_notes"],
            }
        )

    all20_df = pd.DataFrame(all_rows).sort_values(
        by=["Min ROI (%)", "amount_num"], ascending=[True, False]
    )

    banks_df = all20_df[all20_df["Category"] == "Bank"].head(3)
    nbfcs_df = all20_df[all20_df["Category"] == "NBFC"].head(3)

    top3_banks = [
        {
            "Lender": r["Lender"],
            "ROI (%)": f"{r['Min ROI (%)']:.2f}%",
            "ROI Range": r["ROI Range"],
            "Tenure": r["Tenure"],
            "FOIR / LTV": f"{r['FOIR (%)']}% / {r['LTV (%)']}%",
            "Max Eligible Loan": r["Max Eligible Loan"],
            "amount_num": r["amount_num"],
            "Foreclosure": r["Foreclosure"],
        }
        for _, r in banks_df.iterrows()
    ]

    top3_nbfcs = [
        {
            "Lender": r["Lender"],
            "ROI (%)": f"{r['Min ROI (%)']:.2f}%",
            "ROI Range": r["ROI Range"],
            "Tenure": r["Tenure"],
            "FOIR / LTV": f"{r['FOIR (%)']}% / {r['LTV (%)']}%",
            "Max Eligible Loan": r["Max Eligible Loan"],
            "amount_num": r["amount_num"],
            "Foreclosure": r["Foreclosure"],
        }
        for _, r in nbfcs_df.iterrows()
    ]

    return top3_banks, top3_nbfcs, all20_df, bm_row


def render_market_watch_tab(
    mw_bundle: Dict[str, Any],
    default_app_product: str = "Home Loan",
    active_eligibility_context: Optional[Dict[str, Any]] = None,
) -> None:
    """
    Renders the complete Market Watch tab in app.py:
      - KPI Strip across HL, LAP, PL, UBL (Top 20 Benchmarks)
      - Product_Benchmarks Table (Top 20, Top 10 Banks, Top 10 NBFCs)
      - Top 10 Banks & Top 10 NBFCs Interactive Explorer + Rate Comparison Chart
      - Live Borrower Eligibility Overlay (if Soft or Hard Eligibility has been run)
    """
    st.markdown("### Market Watch — Top 10 Banks, Top 10 NBFCs & Credit Benchmarks")
    src_name = mw_bundle.get("source_name", "LoaniQ_Market_Watch_Master.xlsx")
    st.caption(
        f"Live benchmark norms & lender rate cards sourced from `{src_name}` "
        "(10 Banks + 10 NBFCs per product). Update the Excel workbook quarterly and click **Reload Market Watch**."
    )

    bm_df = mw_bundle.get("benchmarks_df", pd.DataFrame())
    lenders_df = mw_bundle.get("lenders_df", pd.DataFrame())

    if bm_df.empty or lenders_df.empty:
        st.error(
            "Market Watch Excel workbook (`LoaniQ_Market_Watch_Master.xlsx`) was not found in the project folder. "
            "Place it in the same directory as `app.py` and click Reload."
        )
        return

    # KPI Strip (Top 20 Aggregate across HL, LAP, PL, UBL)
    top20 = bm_df[bm_df["segment"] == "Top 20 (10 Banks + 10 NBFCs)"].set_index("product")
    kpi_cols = st.columns(4)
    for idx, prod in enumerate(["HL", "LAP", "PL", "UBL"]):
        if prod in top20.index:
            r = top20.loc[prod]
            ltv_lbl = f"{int(r['ltv_benchmark_pct'])}% LTV" if int(r["ltv_benchmark_pct"]) > 0 else "Unsecured"
            kpi_cols[idx].metric(
                label=f"{prod} Benchmark (Top 20)",
                value=f"{r['roi_min_benchmark_pct']:.2f}% – {r['roi_max_benchmark_pct']:.2f}%",
                delta=f"FOIR {int(r['foir_benchmark_pct'])}% | {ltv_lbl} | {int(r['max_tenure_benchmark_yrs'])} Yrs",
            )

    sub_tabs = st.tabs(
        [
            "Product Benchmarks (All Products)",
            "Top 10 Banks & Top 10 NBFCs Explorer",
            "Borrower-Matched Lender Offers",
        ]
    )

    # TAB 1: Product_Benchmarks Matrix
    with sub_tabs[0]:
        disp_bm = bm_df[
            [
                "product",
                "segment",
                "lender_count",
                "roi_min_benchmark_pct",
                "roi_max_benchmark_pct",
                "ltv_benchmark_pct",
                "foir_benchmark_pct",
                "foreclosure_min_pct",
                "part_payment_min_pct",
                "max_tenure_benchmark_yrs",
            ]
        ].copy()
        disp_bm["roi_min_benchmark_pct"] = disp_bm["roi_min_benchmark_pct"].apply(lambda v: f"{v:.2f}%")
        disp_bm["roi_max_benchmark_pct"] = disp_bm["roi_max_benchmark_pct"].apply(lambda v: f"{v:.2f}%")
        disp_bm["ltv_benchmark_pct"] = disp_bm["ltv_benchmark_pct"].apply(
            lambda v: f"{int(v)}%" if int(v) > 0 else "0% (Unsecured)"
        )
        disp_bm["foir_benchmark_pct"] = disp_bm["foir_benchmark_pct"].apply(lambda v: f"{int(v)}%")
        disp_bm["foreclosure_min_pct"] = disp_bm["foreclosure_min_pct"].apply(
            lambda v: f"{v:.2f}%" if pd.notna(v) else "Details not available"
        )
        disp_bm["part_payment_min_pct"] = disp_bm["part_payment_min_pct"].apply(
            lambda v: f"{v:.2f}%" if pd.notna(v) else "Details not available"
        )
        disp_bm.columns = [
            "Product",
            "Segment",
            "Lenders",
            "ROI Min Avg (%)",
            "ROI Max Avg (%)",
            "LTV Norm (%)",
            "FOIR Norm (%)",
            "Foreclosure Min (%)",
            "Part-Payment Min (%)",
            "Tenure Norm (Yrs)",
        ]
        st.dataframe(disp_bm, use_container_width=True, hide_index=True)

    # TAB 2: Top 10 Banks & Top 10 NBFCs Explorer
    with sub_tabs[1]:
        default_mw_prod = APP_TO_MW_PRODUCT.get(default_app_product, "HL")
        prod_opts = ["HL", "LAP", "PL", "UBL"]
        f1, f2, f3 = st.columns([2, 2, 2])
        sel_prod = f1.selectbox(
            "Product Category",
            options=prod_opts,
            index=prod_opts.index(default_mw_prod) if default_mw_prod in prod_opts else 0,
            format_func=lambda p: MW_TO_DISPLAY_NAME.get(p, p),
            key="mw_tab_prod_sel",
        )
        sel_types = f2.multiselect(
            "Lender Type",
            options=["Bank", "NBFC"],
            default=["Bank", "NBFC"],
            key="mw_tab_type_sel",
        )
        max_roi = f3.slider(
            "Max Starting ROI (% p.a.)",
            min_value=7.0,
            max_value=20.0,
            value=20.0,
            step=0.25,
            key="mw_tab_roi_slider",
        )

        # Segment comparison cards for selected product
        seg_df = bm_df[bm_df["product"] == sel_prod]
        scols = st.columns(len(seg_df))
        for i, (_, sr) in enumerate(seg_df.iterrows()):
            with scols[i]:
                st.markdown(
                    f"""
                    <div class="offer-box">
                        <strong>{sr['segment']}</strong><br/>
                        ROI Avg: <strong>{sr['roi_min_benchmark_pct']:.2f}% – {sr['roi_max_benchmark_pct']:.2f}%</strong><br/>
                        LTV Norm: <strong>{int(sr['ltv_benchmark_pct'])}%</strong> &nbsp;|&nbsp;
                        FOIR Norm: <strong>{int(sr['foir_benchmark_pct'])}%</strong> &nbsp;|&nbsp;
                        Tenure: <strong>{int(sr['max_tenure_benchmark_yrs'])} Yrs</strong>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        filt_lenders = lenders_df[
            (lenders_df["product"] == sel_prod)
            & (lenders_df["lender_type"].isin(sel_types))
            & (lenders_df["roi_min_pct"] <= max_roi)
        ].copy()

        disp_l = filt_lenders[
            [
                "rank",
                "lender_name",
                "lender_type",
                "roi_range_display",
                "ltv_max_pct",
                "foir_max_pct",
                "foreclosure_display",
                "part_payment_display",
                "max_tenure_yrs",
                "source_status_notes",
            ]
        ].copy()
        disp_l["ltv_max_pct"] = disp_l["ltv_max_pct"].apply(lambda x: f"{int(x)}%")
        disp_l["foir_max_pct"] = disp_l["foir_max_pct"].apply(lambda x: f"{int(x)}%")
        disp_l["max_tenure_yrs"] = disp_l["max_tenure_yrs"].apply(lambda x: f"{int(x)} yrs")
        disp_l.columns = [
            "#",
            "Lender Name",
            "Type",
            "ROI Range (% p.a.)",
            "LTV Max",
            "FOIR Norm",
            "Foreclosure",
            "Part-Payment",
            "Max Tenure",
            "Policy & Rate Notes",
        ]
        st.dataframe(disp_l, use_container_width=True, hide_index=True)

        if not filt_lenders.empty:
            st.caption(f"ROI Min vs. ROI Max (% p.a.) — {MW_TO_DISPLAY_NAME.get(sel_prod, sel_prod)}")
            chart_df = filt_lenders[["lender_name", "roi_min_pct", "roi_max_pct"]].set_index("lender_name")
            st.bar_chart(chart_df)

    # TAB 3: Borrower-Matched Lender Offers (from Soft / Hard Eligibility)
    with sub_tabs[2]:
        if active_eligibility_context and isinstance(active_eligibility_context.get("mw_all20_df"), pd.DataFrame) and not active_eligibility_context["mw_all20_df"].empty:
            ctx = active_eligibility_context
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Applicant", ctx.get("applicant_name") or "Active Profile")
            c2.metric("Product", ctx.get("product_key", "—"))
            c3.metric("Net Eligible EMI", _fmt_inr(ctx.get("eligible_emi", 0)))
            c4.metric("Benchmark Eligible Loan", _fmt_inr(ctx.get("eligible_loan", 0)))

            show_match = ctx["mw_all20_df"][
                [
                    "Rank",
                    "Lender",
                    "Category",
                    "ROI Range",
                    "FOIR (%)",
                    "LTV (%)",
                    "Tenure",
                    "Max Eligible Loan",
                    "Est. Starting EMI",
                    "Foreclosure",
                    "Part-Payment",
                ]
            ]
            st.dataframe(show_match, use_container_width=True, hide_index=True)
        else:
            st.info(
                "Complete **Soft Eligibility** or **Hard Eligibility** under Finance IQ to see exact "
                "lender-by-lender eligible loan limits and EMIs across all 20 Banks & NBFCs here."
            )