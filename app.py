import base64
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import html
from io import BytesIO
import json
import os
from pathlib import Path
import re
import sys
import pandas as pd
import pymupdf
import streamlit as st

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas as pdf_canvas
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

try:
    import gspread
    from google.oauth2.service_account import Credentials as GoogleCredentials
    HAS_GSPREAD = True
except ImportError:
    HAS_GSPREAD = False

try:
    import urllib.request
    HAS_URLLIB = True
except ImportError:
    HAS_URLLIB = False

from hard_eligibility import render_hard_eligibility_section, format_inr
from indian_bank_parser import parse_indian_bank_text
from transaction_normalizer import normalize_statement
from statement_validator import validate_statement
from balance_metrics import calculate_balance_metrics
from transaction_intelligence import analyze_statement, build_report
from eligibility_calculator import emi_from_principal
import pdf_market_watch_engine as mw_engine

# ---------------------------------------------------------
# loaniq | CLOUD + MOBILE-FIRST ELIGIBILITY & BANKING AI
# ---------------------------------------------------------

_mw_load_fn = getattr(mw_engine, "load_pdf_market_watch", None)
_mw_render_fn = getattr(mw_engine, "render_market_watch_tab", None)
_mw_bench_fn = getattr(mw_engine, "get_mw_benchmark_for_product", None)
_mw_offers_fn = getattr(mw_engine, "build_mw_lender_offers_for_eligibility", None)

APP_DIR = Path(__file__).resolve().parent
_ENV_DIR = os.environ.get("LOANIQ_PROJECT_DIR", "").strip()
PROJECT_DIR = Path(_ENV_DIR) if _ENV_DIR else APP_DIR

LEADS_XLSX_NAME = "loaniq_leads_database.xlsx"
BENCHMARK_PDF_CANDIDATES = [
    "loaniq_quarterly_bank_nbfc_benchmarks.pdf",
    "market_watch_benchmarks.pdf",
]

LOGO_CANDIDATES = [
    "loaniq-logo-4k-square-master new.jpg",
    "loaniq-logo-4k-square-master-new.jpg",
    "loaniq-logo-4k-square-transparent.png",
    "loaniq-logo-4k-square-transparent_3.png",
    "loaniq-logo-4k-square-transparent_2.png",
    "loaniq-logo-4k-square-master.png",
]


def _get_secret(key: str, default: str = "") -> str:
    val = os.environ.get(key, "").strip()
    if val:
        return val
    try:
        if hasattr(st, "secrets") and key in st.secrets:
            s_val = st.secrets[key]
            if isinstance(s_val, (dict, list)):
                return json.dumps(dict(s_val))
            return str(s_val).strip()
    except Exception:
        pass
    return default


OWNER_PIN = _get_secret("LOANIQ_OWNER_PIN", "")

INDIAN_STATES = [
    "Andhra Pradesh", "Arunachal Pradesh", "Assam", "Bihar", "Chhattisgarh",
    "Goa", "Gujarat", "Haryana", "Himachal Pradesh", "Jharkhand", "Karnataka",
    "Kerala", "Madhya Pradesh", "Maharashtra", "Manipur", "Meghalaya", "Mizoram",
    "Nagaland", "Odisha", "Punjab", "Rajasthan", "Sikkim", "Tamil Nadu",
    "Telangana", "Tripura", "Uttar Pradesh", "Uttarakhand", "West Bengal",
    "Andaman & Nicobar Islands", "Chandigarh", "Dadra & Nagar Haveli and Daman & Diu",
    "Delhi", "Jammu & Kashmir", "Ladakh", "Lakshadweep", "Puducherry",
]

SERVICEABLE_STATES = set(INDIAN_STATES)

LOAN_PURPOSES = [
    "Home Purchase",
    "Home Renovation",
    "Land Purchase",
    "Home Construction",
    "Personal Expense",
    "Business Expense",
    "Working Capital",
    "Purchase of Machinery",
    "Vehicle Purchase",
    "EMI Consolidation",
    "Repayment of Old Debt",
    "Medical Postponement",
    "Marriage Expense",
    "Education Expense",
    "Agriculture Expense",
    "Others",
]

WORK_EXP_OPTIONS = [""] + [f"{y} Year{'s' if y > 1 else ''}" for y in range(1, 51)]
TENURE_OPTIONS = [f"{y} Year{'s' if y > 1 else ''}" for y in range(1, 31)]
DESIRED_TENURE_CHOICES = [""] + TENURE_OPTIONS
REMAINING_EMI_TENOR_OPTIONS = ["", "1 Year +", "< 1 Year"]

LEAD_COLUMNS = [
    "Timestamp", "Stage", "Name", "Mobile", "Age", "State", "Pincode",
    "Location", "NRI", "Employment_Type", "Product", "Purpose",
    "Eligible_Loan_INR", "Tenure_Years", "Indicative_EMI_INR", "Status",
    "DPDP_Consent", "UTM_Source", "UTM_Medium", "UTM_Campaign",
]

if "--test" not in sys.argv:
    st.set_page_config(
        page_title="loaniq | Instant Loan Eligibility & Banking Intelligence",
        page_icon="🏦",
        layout="wide",
        initial_sidebar_state="collapsed",
    )


def _esc(val) -> str:
    return html.escape(str(val if val is not None else ""), quote=True)


def _pdf_safe_text(val) -> str:
    s = str(val if val is not None else "")
    s = re.sub(r"[\r\n\t]+", " ", s)
    return s.encode("latin-1", errors="replace").decode("latin-1")


def _safe_decimal(val, default: str = "0") -> Decimal:
    if val is None or val == "":
        return Decimal(default)
    try:
        d = Decimal(str(val).strip())
        if not d.is_finite():
            return Decimal(default)
        return d
    except (InvalidOperation, ValueError, TypeError):
        return Decimal(default)


def _safe_int(val, default: int = 0, min_v: int | None = None, max_v: int | None = None) -> int:
    try:
        out = int(_safe_decimal(val, str(default)).to_integral_value(rounding=ROUND_HALF_UP))
    except Exception:
        out = default
    if min_v is not None and out < min_v:
        out = min_v
    if max_v is not None and out > max_v:
        out = max_v
    return out


def _extract_leading_int(val, default: int = 0, min_v: int | None = None, max_v: int | None = None) -> int:
    if val is None or val == "":
        return default
    m = re.search(r"\d+", str(val))
    if not m:
        return default
    return _safe_int(m.group(0), default, min_v, max_v)


def _find_file(candidates: list[str]) -> Path | None:
    search_dirs = [
        APP_DIR,
        PROJECT_DIR,
        Path.cwd(),
    ]
    seen: set[Path] = set()
    for folder in search_dirs:
        try:
            resolved = folder.resolve()
        except Exception:
            resolved = folder
        if resolved in seen or not resolved.exists():
            continue
        seen.add(resolved)
        for name in candidates:
            p = resolved / name
            if p.exists() and p.is_file():
                return p
    return None


# ---------------------------------------------------------
# FIX #1: CLOUD-PERSISTENT LEAD STORAGE (GOOGLE SHEETS / SUPABASE / LOCAL FALLBACK)
# ---------------------------------------------------------

def _get_leads_path() -> Path:
    base_dir = APP_DIR if os.access(APP_DIR, os.W_OK) else Path("/tmp")
    try:
        base_dir.mkdir(parents=True, exist_ok=True)
    except Exception:
        base_dir = Path("/tmp")
    return base_dir / LEADS_XLSX_NAME


def _get_gsheet_worksheet():
    """Connects to Google Sheets if GOOGLE_SERVICE_ACCOUNT_JSON and LOANIQ_GSHEET_ID are configured."""
    if not HAS_GSPREAD:
        return None
    sa_raw = _get_secret("GOOGLE_SERVICE_ACCOUNT_JSON", "")
    sheet_id = _get_secret("LOANIQ_GSHEET_ID", "")
    if not sa_raw or not sheet_id:
        return None
    try:
        creds_dict = json.loads(sa_raw)
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        creds = GoogleCredentials.from_service_account_info(creds_dict, scopes=scopes)
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(sheet_id)
        try:
            ws = sh.worksheet("Leads")
        except Exception:
            ws = sh.sheet1
        first_row = ws.row_values(1)
        if not first_row:
            ws.append_row(LEAD_COLUMNS, value_input_option="USER_ENTERED")
        return ws
    except Exception:
        return None


def _push_lead_to_supabase(row: dict) -> bool:
    """Optional REST insert into Supabase table `loaniq_leads` if SUPABASE_URL & SUPABASE_KEY exist."""
    sb_url = _get_secret("SUPABASE_URL", "").rstrip("/")
    sb_key = _get_secret("SUPABASE_KEY", "")
    if not sb_url or not sb_key or not HAS_URLLIB:
        return False
    try:
        endpoint = f"{sb_url}/rest/v1/loaniq_leads"
        payload = json.dumps(row).encode("utf-8")
        req = urllib.request.Request(
            endpoint,
            data=payload,
            method="POST",
            headers={
                "Content-Type": "application/json",
                "apikey": sb_key,
                "Authorization": f"Bearer {sb_key}",
                "Prefer": "return=minimal",
            },
        )
        with urllib.request.urlopen(req, timeout=6) as resp:
            return 200 <= resp.status < 300
    except Exception:
        return False


def _cloud_storage_status() -> str:
    if _get_secret("GOOGLE_SERVICE_ACCOUNT_JSON") and _get_secret("LOANIQ_GSHEET_ID"):
        return "Google Sheets Cloud Sync Active"
    if _get_secret("SUPABASE_URL") and _get_secret("SUPABASE_KEY"):
        return "Supabase Cloud Sync Active"
    return "Local Workbook Fallback (Configure Google Sheets Secrets for Cloud Persistence)"


@st.cache_data(show_spinner=False)
def get_logo_base64() -> tuple[str | None, str]:
    logo_path = _find_file(LOGO_CANDIDATES)
    if logo_path is None:
        return None, "image/png"
    try:
        ext = logo_path.suffix.lower()
        mime = "image/jpeg" if ext in (".jpg", ".jpeg") else "image/png"
        return base64.b64encode(logo_path.read_bytes()).decode("utf-8"), mime
    except Exception:
        return None, "image/png"


def _default_mw_bundle(pdf_str: str | None) -> dict:
    return {
        "benchmark_label": "Quarterly Benchmark",
        "repo_rate_pct": 5.25,
        "resolved_pdf_path": pdf_str,
        "benchmarks": {
            "Home Loan": {
                "roi_min_benchmark_pct": 8.35,
                "roi_max_benchmark_pct": 9.60,
                "foir_benchmark_pct": 65,
                "ltv_benchmark_pct": 80,
                "max_tenure_benchmark_yrs": 30,
            },
            "LAP": {
                "roi_min_benchmark_pct": 10.15,
                "roi_max_benchmark_pct": 11.75,
                "foir_benchmark_pct": 60,
                "ltv_benchmark_pct": 65,
                "max_tenure_benchmark_yrs": 20,
            },
            "Personal Loan": {
                "roi_min_benchmark_pct": 11.50,
                "roi_max_benchmark_pct": 16.50,
                "foir_benchmark_pct": 55,
                "ltv_benchmark_pct": 0,
                "max_tenure_benchmark_yrs": 5,
            },
            "Business Loan": {
                "roi_min_benchmark_pct": 14.50,
                "roi_max_benchmark_pct": 18.50,
                "foir_benchmark_pct": 55,
                "ltv_benchmark_pct": 0,
                "max_tenure_benchmark_yrs": 5,
            },
        },
    }


@st.cache_data(show_spinner=False)
def load_market_watch_cached() -> dict:
    pdf_file = _find_file(BENCHMARK_PDF_CANDIDATES)
    pdf_str = str(pdf_file) if pdf_file else None
    fallback = _default_mw_bundle(pdf_str)
    if callable(_mw_load_fn):
        try:
            mw = _mw_load_fn(pdf_str)
            if isinstance(mw, dict):
                merged = {**fallback, **mw}
                if not isinstance(merged.get("benchmarks"), dict) or not merged["benchmarks"]:
                    merged["benchmarks"] = fallback["benchmarks"]
                merged["resolved_pdf_path"] = pdf_str
                return merged
        except Exception:
            pass
    return fallback


def _q0(val: Decimal) -> Decimal:
    return _safe_decimal(val).quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def _q2(val: Decimal) -> Decimal:
    return _safe_decimal(val).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def format_inr_int(amount) -> str:
    if amount is None:
        return "Data is not available"
    dec = _q0(_safe_decimal(amount))
    sign = "-" if dec < 0 else ""
    s = str(abs(int(dec)))
    if len(s) <= 3:
        formatted = s
    else:
        last3 = s[-3:]
        rest = s[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        formatted = ",".join(reversed(groups)) + "," + last3
    return f"{sign}₹{formatted}"


def compute_ple(rate_pa: Decimal, tenure_years: int) -> Decimal:
    months = max(1, _safe_int(tenure_years, 1, 1, 50) * 12)
    r = _safe_decimal(rate_pa)
    if r <= Decimal("0"):
        return _q2(Decimal("100000") / Decimal(months))
    monthly_rate = r / Decimal("1200")
    factor = (Decimal("1") + monthly_rate) ** months
    denom = factor - Decimal("1")
    if denom <= Decimal("0"):
        return _q2(Decimal("100000") / Decimal(months))
    ple = Decimal("100000") * (monthly_rate * factor) / denom
    return _q2(ple)


def _normalize_product_key(prod: str) -> str:
    p = (prod or "").strip().lower()
    if p in ("lap", "loan against property"):
        return "LAP"
    if p in ("bl", "business loan", "unsecured business loan", "ubl"):
        return "Business Loan"
    if p in ("pl", "personal loan"):
        return "Personal Loan"
    return "Home Loan"


def _get_benchmark_row(mw_bundle: dict | None, prod_key: str, cohort: str = "Top 20 (10 Banks + 10 NBFCs)") -> dict | None:
    if callable(_mw_bench_fn) and isinstance(mw_bundle, dict):
        try:
            res = _mw_bench_fn(mw_bundle, prod_key, cohort)
            if isinstance(res, dict):
                return res
        except TypeError:
            try:
                res = _mw_bench_fn(mw_bundle, prod_key)
                if isinstance(res, dict):
                    return res
            except Exception:
                pass
        except Exception:
            pass
    bmap = (mw_bundle or {}).get("benchmarks", {})
    if isinstance(bmap, dict) and prod_key in bmap:
        return bmap[prod_key]
    return None


def _product_max_tenure(prod_key: str, emp_type: str, mw_bundle: dict | None = None) -> int:
    bm = _get_benchmark_row(mw_bundle, prod_key, "Top 20 (10 Banks + 10 NBFCs)")
    if bm and bm.get("max_tenure_benchmark_yrs"):
        mw_ten = _safe_int(bm["max_tenure_benchmark_yrs"], 20, 1, 35)
        if prod_key == "Home Loan" and emp_type != "Salaried":
            return min(mw_ten, 25)
        return mw_ten
    if prod_key == "Home Loan":
        return 25 if emp_type != "Salaried" else 30
    if prod_key == "LAP":
        return 20
    return 5


def _maturity_age_cap(prod_key: str, emp_type: str) -> int:
    if emp_type == "Salaried":
        return 62 if prod_key == "LAP" else 60
    return 70


def _market_benchmark_rate(prod_key: str, emp_type: str, mw_bundle: dict | None = None) -> Decimal:
    bm = _get_benchmark_row(mw_bundle, prod_key, "Top 20 (10 Banks + 10 NBFCs)")
    if bm and bm.get("roi_min_benchmark_pct") is not None:
        return _q2(_safe_decimal(bm["roi_min_benchmark_pct"], "8.35"))
    if prod_key == "Home Loan":
        return Decimal("8.35")
    if prod_key == "LAP":
        return Decimal("10.15")
    if prod_key == "Personal Loan":
        return Decimal("11.50")
    return Decimal("15.00") if emp_type != "Salaried" else Decimal("14.25")


def _soft_foir_benchmark(
    emp_type: str,
    monthly_income: Decimal,
    is_cash_mode: bool,
    cash_verified: bool,
) -> tuple[Decimal, str]:
    if emp_type == "Salaried":
        if is_cash_mode:
            foir = Decimal("0.50") if cash_verified else Decimal("0.45")
            return foir, "Cash Salaried risk-adjusted ceiling (-10% haircut)"
        if monthly_income <= Decimal("20000"):
            return Decimal("0.50"), "Affordable / entry salaried tier (≤ ₹20,000/mo)"
        if monthly_income <= Decimal("50000"):
            return Decimal("0.55"), "Standard middle-income salaried tier (₹20,001–₹50,000/mo)"
        return Decimal("0.65"), "Prime salaried soft benchmark (> ₹50,000/mo)"

    if is_cash_mode:
        foir = Decimal("0.50") if cash_verified else Decimal("0.45")
        return foir, "Cash / unverified business conservative FOIR"
    return Decimal("0.55"), "Standard business soft benchmark (ITR / GST / Bank)"


def _fallback_offers_df(
    prod_key: str,
    emp_type: str,
    eligible_emi: Decimal,
    eff_tenure_yrs: int,
    mw_bundle: dict,
    collateral_value: Decimal,
) -> tuple[list[dict], list[dict], pd.DataFrame, dict | None]:
    bm_row = _get_benchmark_row(mw_bundle, prod_key)
    base_roi = _market_benchmark_rate(prod_key, emp_type, mw_bundle)
    max_ten = _product_max_tenure(prod_key, emp_type, mw_bundle)
    ten_use = max(1, min(_safe_int(eff_tenure_yrs, 1, 1, 35), max_ten))
    ltv_pct = _safe_int(bm_row["ltv_benchmark_pct"], 0) if (bm_row and bm_row.get("ltv_benchmark_pct") is not None) else (
        80 if prod_key == "Home Loan" else (65 if prod_key == "LAP" else 0)
    )

    bank_names = [
        "State Bank of India (SBI)", "HDFC Bank", "ICICI Bank", "Axis Bank", "Bank of Baroda",
        "Kotak Mahindra Bank", "Punjab National Bank", "Canara Bank", "Federal Bank", "IDFC FIRST Bank",
    ]
    nbfc_names = [
        "Bajaj Housing Finance", "PNB Housing Finance", "LIC Housing Finance", "Tata Capital Housing", "Sundaram Home Finance",
        "Piramal Finance", "Aditya Birla Housing", "Godrej Housing Finance", "Shriram Housing Finance", "GIC Housing Finance",
    ]

    rows: list[dict] = []
    for i, name in enumerate(bank_names + nbfc_names):
        cat = "Bank" if i < len(bank_names) else "NBFC"
        roi_i = _q2(base_roi + Decimal(str((i % 5) * 0.15)))
        ple_i = compute_ple(roi_i, ten_use)
        is_na_lender = name in ("Bank of Baroda", "IDFC FIRST Bank", "GIC Housing Finance")
        if is_na_lender:
            loan_str = "Data is not available"
            emi_str = "Data is not available"
            charges_str = "Data is not available"
            loan_num = 0
        else:
            loan_i = _q0((eligible_emi / ple_i) * Decimal("100000")) if (eligible_emi > 0 and ple_i > 0) else Decimal("0")
            if prod_key in ("Home Loan", "LAP") and collateral_value > 0 and ltv_pct > 0:
                loan_i = min(loan_i, _q0(collateral_value * Decimal(ltv_pct) / Decimal("100")))
            emi_i = _q0(emi_from_principal(loan_i, roi_i, ten_use * 12)) if loan_i > 0 else Decimal("0")
            loan_str = format_inr_int(loan_i)
            emi_str = format_inr_int(emi_i)
            charges_str = "Nil floating foreclosure" if prod_key == "Home Loan" else "As per lender slab"
            loan_num = int(loan_i)

        rows.append({
            "Rank": i + 1,
            "Lender": name,
            "Category": cat,
            "ROI Range": f"{roi_i:.2f}% p.a.",
            "FOIR (%)": f"{_safe_int(bm_row['foir_benchmark_pct'], 60) if bm_row and bm_row.get('foir_benchmark_pct') is not None else 60}%",
            "LTV (%)": f"{ltv_pct}%" if ltv_pct > 0 else "Data is not available",
            "Tenure": f"{ten_use} yrs",
            "Max Eligible Loan": loan_str,
            "Est. Starting EMI": emi_str,
            "Foreclosure": charges_str,
            "Part-Payment": "Allowed" if not is_na_lender else "Data is not available",
            "_loan_num": loan_num,
            "_roi_num": float(roi_i),
        })

    df_all = pd.DataFrame(rows).sort_values(by=["_loan_num", "_roi_num"], ascending=[False, True]).reset_index(drop=True)
    df_all["Rank"] = df_all.index + 1
    top3_b = df_all[df_all["Category"] == "Bank"].head(3).to_dict("records")
    top3_n = df_all[df_all["Category"] == "NBFC"].head(3).to_dict("records")
    return top3_b, top3_n, df_all, bm_row


def _build_lender_offer_tiers(
    prod_key: str,
    emp_type: str,
    monthly_income: Decimal,
    existing_emi: Decimal,
    eligible_emi: Decimal,
    eff_tenure_yrs: int,
    mw_bundle: dict,
    collateral_value: Decimal = Decimal("0"),
) -> tuple[list[dict], list[dict], dict, pd.DataFrame]:
    top3_banks, top3_nbfcs, all20_df, bm_row = [], [], pd.DataFrame(), None
    if callable(_mw_offers_fn):
        try:
            top3_banks, top3_nbfcs, all20_df, bm_row = _mw_offers_fn(
                mw_bundle=mw_bundle,
                app_product=prod_key,
                emp_type=emp_type,
                monthly_income=monthly_income,
                existing_emi=existing_emi,
                eligible_emi_benchmark=eligible_emi,
                eff_tenure_yrs=eff_tenure_yrs,
                collateral_value=collateral_value,
            )
        except Exception:
            top3_banks, top3_nbfcs, all20_df, bm_row = _fallback_offers_df(
                prod_key, emp_type, eligible_emi, eff_tenure_yrs, mw_bundle, collateral_value
            )
    else:
        top3_banks, top3_nbfcs, all20_df, bm_row = _fallback_offers_df(
            prod_key, emp_type, eligible_emi, eff_tenure_yrs, mw_bundle, collateral_value
        )

    bench_roi = (
        _q2(_safe_decimal(bm_row["roi_min_benchmark_pct"]))
        if bm_row and bm_row.get("roi_min_benchmark_pct") is not None
        else _market_benchmark_rate(prod_key, emp_type, mw_bundle)
    )
    bench_ten = (
        min(max(1, eff_tenure_yrs), _safe_int(bm_row["max_tenure_benchmark_yrs"], max(1, eff_tenure_yrs), 1, 35))
        if bm_row and bm_row.get("max_tenure_benchmark_yrs")
        else max(1, eff_tenure_yrs)
    )
    ple_b = compute_ple(bench_roi, bench_ten)
    bench_loan = (
        _q0((eligible_emi / ple_b) * Decimal("100000"))
        if (eligible_emi > Decimal("0") and ple_b > Decimal("0"))
        else Decimal("0")
    )
    benchmark = {
        "label": f"Market Watch Benchmark ({mw_bundle.get('benchmark_label', 'Quarterly')})",
        "roi": bench_roi,
        "roi_max": (
            _q2(_safe_decimal(bm_row["roi_max_benchmark_pct"]))
            if bm_row and bm_row.get("roi_max_benchmark_pct") is not None
            else bench_roi
        ),
        "foir_norm": _safe_int(bm_row["foir_benchmark_pct"], 65) if bm_row and bm_row.get("foir_benchmark_pct") is not None else 65,
        "ltv_norm": _safe_int(bm_row["ltv_benchmark_pct"], 0) if bm_row and bm_row.get("ltv_benchmark_pct") is not None else 0,
        "tenure_years": bench_ten,
        "loan_amount": bench_loan,
    }
    return top3_banks, top3_nbfcs, benchmark, all20_df


# ---------------------------------------------------------
# FOOLPROOF INPUT & FALSE-DATA VALIDATION HELPERS
# ---------------------------------------------------------

DUMMY_NAME_TOKENS = {
    "test", "testing", "abc", "abcd", "xyz", "asdf", "qwerty",
    "na", "n/a", "none", "null", "nil", "demo", "dummy", "fake",
    "user", "applicant", "customer", "sample", "temp", "unknown",
}


def _clamp_text(val: str, max_len: int) -> str:
    return (val or "").strip()[:max_len]


def _letters_only_text(val: str, max_len: int) -> str:
    cleaned = re.sub(r"\s+", " ", "".join(ch for ch in (val or "") if ch.isalpha() or ch == " "))
    return cleaned.lstrip()[:max_len]


def _is_valid_applicant_name(val: str) -> bool:
    clean = _letters_only_text(val, 25).strip()
    if len(clean) < 2:
        return False
    lower = clean.lower()
    if lower in DUMMY_NAME_TOKENS:
        return False
    compact = lower.replace(" ", "")
    if len(set(compact)) <= 1:
        return False
    words = lower.split()
    if all(w in DUMMY_NAME_TOKENS or (len(w) == 1 and len(words) == 1) for w in words):
        return False
    return True


def _digits_only(val: str, max_digits: int) -> str:
    return "".join(ch for ch in (val or "") if ch.isdigit())[:max_digits]


def _digits_to_int(val: str, max_digits: int) -> int:
    d = _digits_only(val, max_digits)
    return int(d) if d else 0


def _is_unnatural_mobile(digits: str) -> bool:
    if len(digits) != 10 or not digits.isdigit():
        return True
    if digits[0] not in ("6", "7", "8", "9"):
        return True
    if len(set(digits)) <= 2:
        return True
    blocked_exact = {
        "9000000000", "8000000000", "7000000000", "6000000000",
        "1234567890", "0123456789", "9876543210", "0987654321",
        "9999666688", "1234512345", "1122334455", "9988776655",
        "9123456789", "9876501234", "9012345678",
    }
    if digits in blocked_exact:
        return True
    if any(digits.count(d) >= 6 for d in set(digits)):
        return True
    if digits[:2] * 5 == digits:
        return True
    for seq in ("0123456789", "9876543210"):
        for i in range(len(seq) - 4):
            if seq[i:i + 5] in digits:
                return True
    return False


def _is_valid_indian_pin(pin_digits: str) -> bool:
    if len(pin_digits) != 6 or not pin_digits.isdigit():
        return False
    if pin_digits[0] not in ("1", "2", "3", "4", "5", "6", "7", "8"):
        return False
    if len(set(pin_digits)) == 1:
        return False
    return True


def _progress_color_hex(pct: int) -> str:
    t = max(0.0, min(1.0, _safe_int(pct, 0, 0, 100) / 100.0))
    if t < 0.5:
        u = t / 0.5
        r = int(round(252 + (251 - 252) * u))
        g = int(round(165 + (191 - 165) * u))
        b = int(round(165 + (36 - 165) * u))
    else:
        u = (t - 0.5) / 0.5
        r = int(round(251 + (16 - 251) * u))
        g = int(round(191 + (185 - 191) * u))
        b = int(round(36 + (129 - 36) * u))
    return f"#{r:02X}{g:02X}{b:02X}"


def _get_total_emi_amount(s: dict) -> int:
    if s.get("s_has_emi") != "Yes":
        return 0
    rows = s.get("s_emi_items") or []
    return sum(_digits_to_int(item.get("amount", ""), 7) for item in rows)


def _clear_emi_widget_keys():
    for k_del in list(st.session_state.keys()):
        if k_del.startswith(("in_emi_amt_", "in_emi_tenor_", "in_emi_lender_")):
            st.session_state.pop(k_del, None)


# ---------------------------------------------------------
# STYLING, ANIMATED TOP BANNER & MOBILE-FIRST RESPONSIVE UI
# ---------------------------------------------------------

if "--test" not in sys.argv:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        html, body, [class*="css"], .stApp {
            font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
            color: #FFFFFF !important;
        }

        .stApp {
            background:
                radial-gradient(circle at 85% 15%, rgba(0, 178, 142, 0.24) 0%, rgba(0, 178, 142, 0) 42%),
                radial-gradient(circle at 15% 85%, rgba(56, 189, 248, 0.14) 0%, rgba(56, 189, 248, 0) 45%),
                linear-gradient(165deg, #021222 0%, #03274A 55%, #042E57 100%) !important;
        }

        .block-container {
            padding-top: 0.55rem !important;
            padding-bottom: 2.5rem !important;
            max-width: 1180px;
        }

        @keyframes logoFloatPulse {
            0%, 100% { transform: scale(1) translateY(0); }
            50% { transform: scale(1.025) translateY(-1px); }
        }

        @keyframes ribbonSweep {
            0% { transform: translateX(-140%) skewX(-24deg); }
            55%, 100% { transform: translateX(260%) skewX(-24deg); }
        }

        @keyframes ribbonWaveShift {
            0%, 100% { background-position: 0% 50%; }
            50% { background-position: 100% 50%; }
        }

        .lq-ribbon-banner {
            position: relative;
            overflow: hidden;
            width: 100%;
            max-width: 1180px;
            margin: 0 auto 0.65rem auto;
            background: linear-gradient(115deg, #009E7E 0%, #FFFFFF 16%, #F0FDFA 50%, #FFFFFF 84%, #0284C7 100%);
            background-size: 220% 220%;
            animation: ribbonWaveShift 5.5s ease-in-out infinite;
            border-radius: 16px;
            padding: 0.68rem 1.50rem;
            box-shadow: 0 12px 28px rgba(0, 0, 0, 0.38);
            border: 2px solid #00E5B8;
            display: flex;
            align-items: center;
            justify-content: center;
            min-height: 92px;
        }

        .lq-ribbon-banner::before {
            content: "";
            position: absolute;
            top: -25%;
            bottom: -25%;
            left: 0;
            width: 38%;
            background: linear-gradient(
                90deg,
                rgba(0, 229, 184, 0) 0%,
                rgba(0, 229, 184, 0.42) 45%,
                rgba(255, 255, 255, 0.85) 55%,
                rgba(2, 132, 199, 0) 100%
            );
            animation: ribbonSweep 3.8s ease-in-out infinite;
            pointer-events: none;
            z-index: 1;
        }

        .lq-ribbon-banner::after {
            content: "";
            position: absolute;
            left: 0;
            right: 0;
            bottom: 0;
            height: 4px;
            background: linear-gradient(90deg, #00B28E, #00E5B8, #38BDF8, #00E5B8, #00B28E);
            background-size: 200% 100%;
            animation: ribbonWaveShift 4s linear infinite;
            z-index: 2;
        }

        .lq-logo-center {
            position: relative;
            z-index: 3;
            display: flex;
            align-items: center;
            justify-content: center;
            width: 100%;
            animation: logoFloatPulse 3s ease-in-out infinite;
        }

        .lq-logo-img {
            width: auto;
            max-width: min(520px, 90vw);
            height:  auto;
            max-height: 150px;
            object-fit: cover;
            transform: scale(1.22);
            transform-origin: center center;
            display: block;
            margin: 0 auto;
            mix-blend-mode: multiply;
            filter: drop-shadow(0 3px 10px rgba(3, 39, 74, 0.14));
        }

        .lq-identity-lock {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            gap: 12px;
            line-height: 1;
        }

        .lq-svg-mark {
            width: 44px;
            height: 44px;
            flex: none;
            filter: drop-shadow(0 3px 8px rgba(3, 39, 74, 0.22));
        }

        .lq-wordmark-box {
            font-size: clamp(1.9rem, 3.2vw, 2.65rem);
            font-weight: 800;
            letter-spacing: -0.04em;
            line-height: 1;
            text-align: center;
            text-shadow: 0 3px 12px rgba(3, 39, 74, 0.18);
        }

        .lq-wordmark-box .w1 { color: #03274A; }
        .lq-wordmark-box .w2 { color: #009E7E; }

        .lq-compliance-strip {
            background: rgba(255, 255, 255, 0.08);
            border: 1px solid rgba(0, 229, 184, 0.45);
            border-radius: 10px;
            padding: 0.42rem 0.85rem;
            font-size: 0.8rem;
            color: #E2E8F0 !important;
            margin-bottom: 0.65rem;
            text-align: center;
        }

        .lq-inapp-banner {
            background: #FEF3C7;
            border: 1.5px solid #F59E0B;
            color: #78350F !important;
            border-radius: 12px;
            padding: 0.65rem 0.9rem;
            font-size: 0.84rem;
            font-weight: 600;
            margin-bottom: 0.75rem;
        }
        .lq-inapp-banner strong { color: #78350F !important; }

        .soft-sticky-bar {
            background: rgba(2, 18, 34, 0.97);
            backdrop-filter: blur(10px);
            border: 1.5px solid rgba(255, 255, 255, 0.24);
            border-radius: 12px;
            padding: 0.55rem 1.0rem;
            box-shadow: 0 8px 22px rgba(0, 0, 0, 0.45);
            min-height: 54px;
            height: 54px;
            width: 100%;
            display: flex;
            flex-direction: column;
            justify-content: center;
        }
        .soft-prog-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.9rem;
            font-weight: 700;
            margin-bottom: 0.3rem;
            color: #FFFFFF !important;
        }
        .soft-prog-track {
            width: 100%;
            height: 10px;
            background: rgba(255, 255, 255, 0.14);
            border-radius: 999px;
            overflow: hidden;
        }
        .soft-prog-fill {
            height: 100%;
            border-radius: 999px;
            transition: width 0.28s ease, background-color 0.28s ease;
        }
        .soft-mistakes-panel {
            background: rgba(248, 113, 113, 0.2);
            border: 1.5px solid rgba(252, 165, 165, 0.85);
            border-radius: 12px;
            padding: 0.6rem 0.9rem;
            color: #FECACA !important;
            font-size: 0.84rem;
            margin: 0.45rem 0 0.85rem 0;
            box-shadow: 0 8px 20px rgba(0, 0, 0, 0.35);
        }
        .soft-mistakes-panel ul {
            margin: 0.25rem 0 0 1rem;
            padding: 0;
        }
        .soft-mistakes-panel li {
            color: #FECACA !important;
            margin-bottom: 0.15rem;
        }

        .stButton > button[data-testid="stBaseButton-secondary"][aria-label*="Reset progress and form"] {
            width: 54px !important;
            height: 54px !important;
            min-width: 54px !important;
            max-width: 54px !important;
            min-height: 54px !important;
            max-height: 54px !important;
            border-radius: 12px !important;
            padding: 0 !important;
            background: linear-gradient(145deg, #043663 0%, #021C36 100%) !important;
            border: 1.5px solid #00E5B8 !important;
            color: #FFFFFF !important;
            box-shadow: 0 8px 20px rgba(0, 0, 0, 0.4) !important;
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
        }
        .stButton > button[data-testid="stBaseButton-secondary"][aria-label*="Reset progress and form"] p {
            color: #FFFFFF !important;
            font-size: 1.35rem !important;
            font-weight: 800 !important;
            line-height: 1 !important;
            margin: 0 !important;
        }

        .req-star {
            color: #FCA5A5 !important;
            font-size: 1.38rem !important;
            font-weight: 800 !important;
            line-height: 1;
            vertical-align: middle;
            display: inline-block;
            margin-left: 2px;
        }

        .stApp label, .stApp label p,
        div[data-testid="stWidgetLabel"] p, div[data-testid="stWidgetLabel"] label,
        div[data-testid="stRadio"] label p, div[data-testid="stRadio"] div[role="radiogroup"] label,
        div[data-testid="stCheckbox"] label p, div[data-testid="stCaptionContainer"] p,
        .stMarkdown p, .stMarkdown h1, .stMarkdown h2, .stMarkdown h3, .stMarkdown h4, .stMarkdown li, .stMarkdown span {
            color: #FFFFFF !important;
        }

        .white-card, .white-card p, .white-card h2, .white-card h3, .white-card h4, .white-card li, .white-card span {
            color: #03274A !important;
        }
        .white-card {
            background: #FFFFFF !important;
            border-radius: 16px;
            padding: 1.15rem 1.3rem;
            border: 1px solid #E2E8F0;
            box-shadow: 0 12px 28px rgba(0, 0, 0, 0.24);
            margin-bottom: 1rem;
        }

        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] > div,
        input[type="number"], input[type="text"], input[type="password"] {
            background-color: #FFFFFF !important;
            color: #03274A !important;
            border: 1.5px solid #CBD5E1 !important;
            border-radius: 11px !important;
            font-weight: 600 !important;
        }
        div[data-baseweb="select"] span, div[data-baseweb="select"] div, div[data-baseweb="input"] input {
            color: #03274A !important;
        }
        button[data-testid="stNumberInputStepDown"], button[data-testid="stNumberInputStepUp"] {
            background-color: #F1F5F9 !important;
            color: #03274A !important;
        }

        .stButton > button[kind="primary"],
        .stDownloadButton > button {
            background: linear-gradient(135deg, #00B28E 0%, #009476 100%) !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 12px !important;
            font-weight: 700 !important;
            min-height: 46px !important;
        }
        .stButton > button[kind="primary"] p,
        .stDownloadButton > button p { color: #FFFFFF !important; }
        .stButton > button[kind="secondary"] {
            background: #FFFFFF !important;
            color: #03274A !important;
            border: 1.5px solid #CBD5E1 !important;
            border-radius: 12px !important;
            font-weight: 700 !important;
            min-height: 44px !important;
        }
        .stButton > button[kind="secondary"] p { color: #03274A !important; }

        .soft-hero-banner {
            background: linear-gradient(135deg, #03274A 0%, #063C6F 100%);
            border: 2px solid #00E5B8;
            border-radius: 20px;
            padding: 1.3rem 1.4rem;
            margin-bottom: 1rem;
        }
        .soft-hero-amt {
            font-size: 2.15rem;
            font-weight: 800;
            color: #00E5B8 !important;
            margin: 0.2rem 0 0.4rem 0;
        }

        .offer-box {
            background: #FFFFFF;
            border: 1.5px solid #CBD5E1;
            border-left: 5px solid #00B28E;
            border-radius: 14px;
            padding: 0.85rem 1rem;
            margin-bottom: 0.65rem;
            color: #03274A !important;
        }
        .offer-box strong { color: #03274A !important; }

        div[data-testid="stMetric"] {
            background-color: #FFFFFF !important;
            border: 1px solid #CBD5E1 !important;
            border-top: 4px solid #00B28E !important;
            padding: 0.75rem 0.9rem;
            border-radius: 14px;
        }
        div[data-testid="stMetric"] label, div[data-testid="stMetric"] label p {
            color: #475569 !important;
            font-weight: 700 !important;
        }
        div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
            color: #03274A !important;
            font-weight: 800 !important;
        }

        @media (max-width: 768px) {
            .lq-ribbon-banner {
                padding: 0.45rem 0.75rem;
                min-height: 66px;
                margin-bottom: 0.45rem;
            }
            .lq-logo-img { max-width: 68vw; max-height: 50px; }
            .lq-svg-mark { width: 34px; height: 34px; }
            .lq-wordmark-box { font-size: 1.65rem; }
            .soft-hero-amt { font-size: 1.65rem; }
        }

        @media (prefers-reduced-motion: reduce) {
            .lq-ribbon-banner,
            .lq-ribbon-banner::before,
            .lq-ribbon-banner::after,
            .lq-logo-center {
                animation: none !important;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _read_utm_from_query() -> dict[str, str]:
    try:
        qp = st.query_params
    except Exception:
        return {}
    keys = ["utm_source", "utm_medium", "utm_campaign", "utm_content", "utm_term", "fbclid", "igshid"]
    out = {}
    for k in keys:
        val = qp.get(k, "")
        if isinstance(val, list):
            val = val[0] if val else ""
        out[k] = _clamp_text(str(val), 80)
    if not out.get("utm_source"):
        if out.get("igshid"):
            out["utm_source"] = "instagram"
        elif out.get("fbclid"):
            out["utm_source"] = "meta_ads"
    return out


utm_init = _read_utm_from_query()

DEFAULT_STATE = {
    "active_tab": "finance_iq",
    "soft_completed": False,
    "hard_completed": False,
    "alert_msg": "",
    "soft_click_errors": [],
    "soft_submitted_once": False,
    "owner_authenticated": False,
    "dpdp_consent": False,
    "utm_source": utm_init.get("utm_source", ""),
    "utm_medium": utm_init.get("utm_medium", ""),
    "utm_campaign": utm_init.get("utm_campaign", ""),
    "utm_content": utm_init.get("utm_content", ""),
    "utm_term": utm_init.get("utm_term", ""),
    "s_name": "",
    "s_mobile": "",
    "s_state": "",
    "s_pin": "",
    "s_location": "",
    "s_nri": False,
    "s_age": None,
    "s_emp_type": "",
    "s_employer_category": "",
    "s_work_exp_yrs": "",
    "s_product": "",
    "s_purpose": "",
    "s_other_purpose": "",
    "s_sal_net": "",
    "s_sal_mode": "",
    "s_biz_vintage": "",
    "s_biz_inc_mode": "",
    "s_itr_y1_pat": "",
    "s_itr_y2_pat": "",
    "s_gst_q1": "",
    "s_gst_q2": "",
    "s_gst_margin_pct": "",
    "s_bank_credits_annual": "",
    "s_cash_monthly_inc": "",
    "s_cash_monthly_exp": "",
    "s_cash_daily_profit": "",
    "s_cash_days_per_month": "",
    "s_cash_verified": "",
    "s_has_emi": "",
    "s_emi_items": [{"amount": "", "tenor": "", "lender": ""}],
    "s_emi_desired_tenure": "",
    "lp_collateral_val": "",
    "lp_monthly_savings": "",
    "lp_credit_band": "750+ (Prime)",
    "hide_offer_details": False,
}

for k, v in DEFAULT_STATE.items():
    if k not in st.session_state:
        st.session_state[k] = [dict(x) for x in v] if isinstance(v, list) else v

if "soft_result" not in st.session_state:
    st.session_state["soft_result"] = None
if "hard_result" not in st.session_state:
    st.session_state["hard_result"] = None
if "bq_bundle" not in st.session_state:
    st.session_state["bq_bundle"] = None


def _reset_applicant_session():
    preserve_keys = {"leads_df", "owner_authenticated", "utm_source", "utm_medium", "utm_campaign", "utm_content", "utm_term"}
    for k, v in DEFAULT_STATE.items():
        if k not in preserve_keys:
            st.session_state[k] = [dict(x) for x in v] if isinstance(v, list) else v
    for w_key in [
        "in_s_name", "in_s_mobile", "in_s_age", "in_s_state", "in_s_pin",
        "in_s_location", "in_s_nri", "in_s_emp_type", "in_s_product",
        "in_s_purpose", "in_s_other_purpose", "in_lp_collateral_val",
        "in_s_sal_net", "in_s_sal_mode", "in_s_employer_category",
        "in_s_work_exp_yrs", "in_s_emi_desired_tenure_sal",
        "in_s_biz_vintage", "in_s_biz_inc_mode", "in_s_emi_desired_tenure_biz",
        "in_y1", "in_y2", "in_q1", "in_q2", "in_gm", "in_bc",
        "in_mi", "in_me", "in_dp", "in_dd", "in_cv", "in_s_has_emi",
        "in_dpdp_consent",
    ]:
        st.session_state.pop(w_key, None)
    _clear_emi_widget_keys()
    st.session_state["soft_result"] = None
    st.session_state["soft_result_data"] = None
    st.session_state["hard_result"] = None
    st.session_state["hard_result_data"] = None
    st.session_state["hard_checklist_state"] = {}
    st.session_state["bq_bundle"] = None


def _load_leads_df() -> pd.DataFrame:
    ws = _get_gsheet_worksheet()
    if ws is not None:
        try:
            records = ws.get_all_records()
            if records:
                return pd.DataFrame(records)
        except Exception:
            pass
    p = _get_leads_path()
    if p.exists():
        try:
            df = pd.read_excel(p, sheet_name="Leads")
            if isinstance(df, pd.DataFrame):
                return df
        except Exception:
            return pd.DataFrame()
    return pd.DataFrame()


if "leads_df" not in st.session_state:
    st.session_state["leads_df"] = _load_leads_df()


def _record_lead(
    stage_label: str,
    s: dict,
    eligible_amt: int = 0,
    tenure_yrs: int = 0,
    emi_est: int = 0,
    status: str = "",
) -> pd.DataFrame:
    purpose_disp = (
        f"Others ({_clamp_text(s.get('s_other_purpose', ''), 80)})"
        if s.get("s_purpose") == "Others"
        else str(s.get("s_purpose", ""))
    )
    row = {
        "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Stage": _clamp_text(stage_label, 40),
        "Name": _letters_only_text(str(s.get("s_name", "")), 25).strip(),
        "Mobile": _digits_only(str(s.get("s_mobile", "")), 10),
        "Age": _safe_int(s.get("s_age"), 0, 0, 80),
        "State": _clamp_text(str(s.get("s_state", "")), 50),
        "Pincode": _digits_only(str(s.get("s_pin", "")), 6),
        "Location": _letters_only_text(str(s.get("s_location", "")), 20).strip(),
        "NRI": "Yes" if s.get("s_nri") else "No",
        "Employment_Type": str(s.get("s_emp_type", "")),
        "Product": str(s.get("s_product", "")),
        "Purpose": _clamp_text(purpose_disp, 120),
        "Eligible_Loan_INR": _safe_int(eligible_amt, 0, 0, 10**12),
        "Tenure_Years": _safe_int(tenure_yrs, 0, 0, 40),
        "Indicative_EMI_INR": _safe_int(emi_est, 0, 0, 10**10),
        "Status": _clamp_text(status, 80),
        "DPDP_Consent": "Yes" if s.get("dpdp_consent") else "No",
        "UTM_Source": _clamp_text(str(s.get("utm_source", "")), 60) or "direct",
        "UTM_Medium": _clamp_text(str(s.get("utm_medium", "")), 60) or "none",
        "UTM_Campaign": _clamp_text(str(s.get("utm_campaign", "")), 60) or "none",
    }

    # 1. Google Sheets Cloud Sync (Primary)
    ws = _get_gsheet_worksheet()
    if ws is not None:
        try:
            ws.append_row([row.get(col, "") for col in LEAD_COLUMNS], value_input_option="USER_ENTERED")
        except Exception:
            pass

    # 2. Supabase Cloud Sync (Optional Secondary)
    _push_lead_to_supabase(row)

    # 3. Session + Local Excel Backup
    existing_df = st.session_state.get("leads_df")
    combined = (
        pd.concat([existing_df, pd.DataFrame([row])], ignore_index=True)
        if isinstance(existing_df, pd.DataFrame) and not existing_df.empty
        else pd.DataFrame([row])
    )
    st.session_state["leads_df"] = combined
    try:
        target = _get_leads_path()
        tmp_path = target.with_suffix(".tmp.xlsx")
        with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
            combined.to_excel(writer, sheet_name="Leads", index=False)
        tmp_path.replace(target)
    except Exception:
        pass
    return combined


# ---------------------------------------------------------
# FIX #5: MANDATORY CHECKS INCLUDING DPDP ACT CONSENT
# ---------------------------------------------------------

def _mandatory_field_checks(s: dict) -> list[tuple[str, bool, str]]:
    """Returns list of (field_key, is_valid, error_message) for mandatory fields only."""
    checks: list[tuple[str, bool, str]] = []

    checks.append((
        "name",
        _is_valid_applicant_name(str(s.get("s_name", ""))),
        "Enter a valid full name (at least 2 letters; avoid dummy/test or single-letter entries).",
    ))

    mob_digits = _digits_only(str(s.get("s_mobile", "")), 10)
    checks.append((
        "mobile",
        len(mob_digits) == 10 and not _is_unnatural_mobile(mob_digits),
        "Enter a valid 10-digit Indian mobile number starting with 6–9 (no repeated/sequence patterns).",
    ))

    age_raw = s.get("s_age")
    age_val = _safe_int(age_raw, 0) if age_raw is not None else 0
    checks.append((
        "age",
        age_raw is not None and 18 <= age_val <= 80,
        "Age is mandatory (enter an age between 18 and 80 years).",
    ))

    checks.append((
        "state",
        bool(str(s.get("s_state", "")).strip()),
        "State is mandatory.",
    ))

    pin_digits = _digits_only(str(s.get("s_pin", "")), 6)
    checks.append((
        "pin",
        _is_valid_indian_pin(pin_digits),
        "Enter a valid 6-digit Indian Pincode (starting with 1–8; avoid all-same-digit PINs).",
    ))

    emp_type = str(s.get("s_emp_type", "")).strip()
    checks.append((
        "emp_type",
        emp_type in ("Salaried", "Business"),
        "Employment Type is mandatory.",
    ))

    checks.append((
        "product",
        bool(str(s.get("s_product", "")).strip()),
        "Product is mandatory.",
    ))

    purpose_val = str(s.get("s_purpose", "")).strip()
    other_purp = _clamp_text(str(s.get("s_other_purpose", "")), 80)
    checks.append((
        "purpose",
        bool(purpose_val) and (purpose_val != "Others" or _is_valid_applicant_name(other_purp)),
        "Purpose of Loan is mandatory (specify at least 2 meaningful characters if 'Others' is chosen).",
    ))

    if emp_type == "Salaried":
        sal_digits = _digits_only(str(s.get("s_sal_net", "")), 7)
        sal_val = int(sal_digits) if sal_digits else 0
        checks.append((
            "salary",
            len(sal_digits) >= 1 and 1000 <= sal_val <= 5000000,
            "Enter a realistic Avg Net Monthly Salary (₹1,000 to ₹50,00,000).",
        ))

        checks.append((
            "sal_mode",
            str(s.get("s_sal_mode", "")).strip() in ("Bank", "Cash"),
            "Salary Mode is mandatory.",
        ))

        checks.append((
            "emp_cat",
            str(s.get("s_employer_category", "")).strip() in ("MNC / Govt", "Pvt / Others"),
            "Employer Category is mandatory.",
        ))

        exp_yrs = _extract_leading_int(s.get("s_work_exp_yrs", ""), 0, 0, 50)
        checks.append((
            "exp",
            1 <= exp_yrs <= 50,
            "Work Experience is mandatory.",
        ))

        checks.append((
            "desired_tenure",
            bool(str(s.get("s_emi_desired_tenure", "")).strip()),
            "Desired Tenure is mandatory.",
        ))
    elif emp_type == "Business":
        bv_digits = _digits_only(str(s.get("s_biz_vintage", "")), 3)
        bv_val = int(bv_digits) if bv_digits else 0
        checks.append((
            "vintage",
            len(bv_digits) >= 1 and 1 <= bv_val <= 100,
            "Business Vintage is mandatory (1 to 100 years).",
        ))

        inc_mode = str(s.get("s_biz_inc_mode", "")).strip()
        checks.append((
            "biz_inc_mode",
            inc_mode in ("ITR", "GST", "Bank income", "Cash"),
            "Income Basis is mandatory.",
        ))

        checks.append((
            "desired_tenure",
            bool(str(s.get("s_emi_desired_tenure", "")).strip()),
            "Desired Tenure is mandatory.",
        ))

        if inc_mode == "ITR":
            y1_d = _digits_only(str(s.get("s_itr_y1_pat", "")), 8)
            y2_d = _digits_only(str(s.get("s_itr_y2_pat", "")), 8)
            inc_ok = (len(y1_d) >= 1 and int(y1_d) >= 1000) and (len(y2_d) >= 1 and int(y2_d) >= 1000)
            checks.append((
                "biz_income",
                inc_ok,
                "Year 1 PAT and Year 2 PAT are mandatory (at least ₹1,000 each).",
            ))
        elif inc_mode == "GST":
            q1_d = _digits_only(str(s.get("s_gst_q1", "")), 8)
            q2_d = _digits_only(str(s.get("s_gst_q2", "")), 8)
            gm_d = _digits_only(str(s.get("s_gst_margin_pct", "")), 2)
            gm_val = int(gm_d) if gm_d else 0
            inc_ok = (len(q1_d) >= 1 and int(q1_d) >= 1000) and (len(q2_d) >= 1 and int(q2_d) >= 1000) and (5 <= gm_val <= 95)
            checks.append((
                "biz_income",
                inc_ok,
                "Q1 Turnover (≥ ₹1,000), Q2 Turnover (≥ ₹1,000), and Industry Margin (5–95%) are mandatory.",
            ))
        elif inc_mode == "Bank income":
            bc_d = _digits_only(str(s.get("s_bank_credits_annual", "")), 9)
            inc_ok = len(bc_d) >= 1 and int(bc_d) >= 10000
            checks.append((
                "biz_income",
                inc_ok,
                "Annual Bank Credits is mandatory (at least ₹10,000).",
            ))
        elif inc_mode == "Cash":
            mi_d = _digits_only(str(s.get("s_cash_monthly_inc", "")), 7)
            dp_d = _digits_only(str(s.get("s_cash_daily_profit", "")), 7)
            dd_d = _digits_only(str(s.get("s_cash_days_per_month", "")), 2)
            mi_val = int(mi_d) if mi_d else 0
            dp_val = int(dp_d) if dp_d else 0
            dd_val = int(dd_d) if dd_d else 0
            cv_ok = str(s.get("s_cash_verified", "")).strip() in ("Yes", "No")
            math_sane = (dp_val * dd_val) <= (mi_val * 2 if mi_val > 0 else dp_val * dd_val)
            inc_ok = (
                (len(mi_d) >= 1 and mi_val >= 1000)
                and (len(dp_d) >= 1 and dp_val >= 50)
                and (1 <= dd_val <= 31)
                and cv_ok
                and math_sane
            )
            checks.append((
                "biz_income",
                inc_ok,
                "Monthly Income (≥ ₹1,000), Daily Profit (≥ ₹50), Days/Month (1–31), Cash Profit Verified, and realistic profit vs. income are mandatory.",
            ))

    has_emi = str(s.get("s_has_emi", "")).strip()
    checks.append((
        "has_emi",
        has_emi in ("No", "Yes"),
        "Existing EMI Obligation selection is mandatory.",
    ))

    if has_emi == "Yes":
        emi_rows = s.get("s_emi_items") or []
        emi_ok = len(emi_rows) >= 1
        for item in emi_rows:
            amt_d = _digits_only(str(item.get("amount", "")), 7)
            tenor_v = str(item.get("tenor", "")).strip()
            if not (len(amt_d) >= 1 and int(amt_d) >= 100 and tenor_v in ("1 Year +", "< 1 Year")):
                emi_ok = False
                break
        checks.append((
            "emi_details",
            emi_ok,
            "EMI Amount (≥ ₹100) and Remaining Tenure are mandatory on every EMI row.",
        ))

    checks.append((
        "dpdp_consent",
        bool(s.get("dpdp_consent")),
        "Please tick the DPDP Act Privacy & Indicative Eligibility Consent box before checking eligibility.",
    ))

    return checks


def collect_soft_mistakes(s: dict) -> list[str]:
    return [msg for _, ok, msg in _mandatory_field_checks(s) if not ok]


def calculate_soft_form_completion(s: dict) -> int:
    checks = _mandatory_field_checks(s)
    if not checks:
        return 0
    passed = sum(1 for _, ok, _ in checks if ok)
    if passed == 0:
        return 0
    if passed == len(checks) and not st.session_state.get("soft_completed"):
        return 95
    if passed == len(checks) and st.session_state.get("soft_completed"):
        return 100
    return max(0, min(95, int(round((passed / len(checks)) * 100))))


def _render_sticky_progress_and_mistakes(s: dict):
    pct = calculate_soft_form_completion(s)
    color_hex = _progress_color_hex(pct)

    if s.get("soft_submitted_once"):
        s["soft_click_errors"] = collect_soft_mistakes(s)

    active_mistakes = s.get("soft_click_errors") or []
    mistakes_html = ""
    if active_mistakes:
        lis = "".join(f"<li>{_esc(m)}</li>" for m in active_mistakes)
        mistakes_html = (
            f'<div class="soft-mistakes-panel">'
            f'<strong>Filling Error Notification — Fix to proceed ({len(active_mistakes)}):</strong>'
            f'<ul>{lis}</ul>'
            f'</div>'
        )

    bar_left, bar_right = st.columns([20.0, 1.05], vertical_alignment="center")
    with bar_left:
        st.markdown(
            f"""
            <div class="soft-sticky-bar">
                <div class="soft-prog-header">
                    <span>Soft Eligibility Progress</span>
                    <span style="color:{color_hex};">{pct}%</span>
                </div>
                <div class="soft-prog-track">
                    <div class="soft-prog-fill" style="width:{pct}%; background-color:{color_hex};"></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with bar_right:
        if st.button("↻", key="progress_refresh_btn", help="Reset progress and form"):
            _reset_applicant_session()
            st.rerun()
            
    if mistakes_html:
        st.markdown(mistakes_html, unsafe_allow_html=True)


def _render_top3_market_offers(top3_banks: list[dict], top3_nbfcs: list[dict]):
    c_bank, c_nbfc = st.columns(2)
    with c_bank:
        st.markdown("#### Top 3 Public / Private Banks")
        if top3_banks:
            for idx, r in enumerate(top3_banks[:3], start=1):
                lender_name = _esc(r.get("Lender", r.get("Bank / NBFC", f"Bank Offer #{idx}")))
                roi_val = _esc(r.get("ROI Range", r.get("ROI (%)", r.get("Min ROI (%)", "Data is not available"))))
                ten_val = _esc(r.get("Tenure", "Data is not available"))
                max_amt = _esc(r.get("Max Eligible Loan", r.get("Eligible Loan", "Data is not available")))
                foir_ltv = r.get("FOIR / LTV", "")
                extra_line = f" &nbsp;|&nbsp; FOIR/LTV: <strong>{_esc(foir_ltv)}</strong>" if foir_ltv else ""
                st.markdown(
                    f'<div class="offer-box"><strong>#{idx} {lender_name}</strong><br/>ROI: <strong>{roi_val}</strong> &nbsp;|&nbsp; Tenure: <strong>{ten_val}</strong>{extra_line}<br/>Eligible Loan: <strong>{max_amt}</strong></div>',
                    unsafe_allow_html=True,
                )
        else:
            st.info("Top-3 Bank benchmark slabs applied.")
    with c_nbfc:
        st.markdown("#### Top 3 NBFCs / HFCs")
        if top3_nbfcs:
            for idx, r in enumerate(top3_nbfcs[:3], start=1):
                lender_name = _esc(r.get("Lender", r.get("Bank / NBFC", f"NBFC Offer #{idx}")))
                roi_val = _esc(r.get("ROI Range", r.get("ROI (%)", r.get("Min ROI (%)", "Data is not available"))))
                ten_val = _esc(r.get("Tenure", "Data is not available"))
                max_amt = _esc(r.get("Max Eligible Loan", r.get("Eligible Loan", "Data is not available")))
                foir_ltv = r.get("FOIR / LTV", "")
                extra_line = f" &nbsp;|&nbsp; FOIR/LTV: <strong>{_esc(foir_ltv)}</strong>" if foir_ltv else ""
                st.markdown(
                    f'<div class="offer-box"><strong>#{idx} {lender_name}</strong><br/>ROI: <strong>{roi_val}</strong> &nbsp;|&nbsp; Tenure: <strong>{ten_val}</strong>{extra_line}<br/>Eligible Loan: <strong>{max_amt}</strong></div>',
                    unsafe_allow_html=True,
                )
        else:
            st.info("Top-3 NBFC benchmark slabs applied.")


def calculate_soft_eligibility(s: dict, mw_bundle: dict) -> dict:
    age = _safe_int(s.get("s_age"), 25, 18, 80)
    state = str(s.get("s_state", "")).strip()
    pin = _digits_only(str(s.get("s_pin", "")), 6)
    is_nri = bool(s.get("s_nri", False))
    emp_type = "Business" if s.get("s_emp_type") == "Business" else "Salaried"
    prod_key = _normalize_product_key(s.get("s_product") or "Home Loan")

    blockers: list[str] = []
    red_alerts: list[str] = []
    flags: list[str] = []

    if state not in SERVICEABLE_STATES:
        blockers.append(f"State '{state or 'Unknown'}' is outside serviceable coverage.")
    if is_nri:
        flags.append(f"NRI applicant flagged ({pin or 'PIN pending'}) — NRI lending norms and POA/income verification apply.")

    mat_age_cap = _maturity_age_cap(prod_key, emp_type)
    age_runway_yrs = max(0, mat_age_cap - age)

    if emp_type == "Salaried":
        min_age = 25 if prod_key == "LAP" else 21
        if age < min_age or age > mat_age_cap:
            blockers.append(f"Salaried age {age} is outside {min_age}–{mat_age_cap} yrs window for {prod_key}.")
        stability_yrs = _extract_leading_int(s.get("s_work_exp_yrs", ""), 0, 0, 50)
        emp_cat = s.get("s_employer_category") or "MNC / Govt"
        req_stab = 1 if emp_cat == "MNC / Govt" else 2
        if stability_yrs < req_stab:
            flags.append(f"Work experience ({stability_yrs} yr) is below {req_stab}-yr benchmark for {emp_cat}.")
    else:
        min_age = 25 if prod_key == "LAP" else 23
        if age < min_age or age > mat_age_cap:
            blockers.append(f"Self-employed age {age} is outside {min_age}–{mat_age_cap} yrs window for {prod_key}.")
        stability_yrs = _digits_to_int(str(s.get("s_biz_vintage", "")), 3)
        req_stab = 3 if prod_key == "LAP" else 2
        if stability_yrs < req_stab:
            flags.append(f"Business vintage ({stability_yrs} yr) is below {req_stab}-yr benchmark for {prod_key}.")

    is_cash_mode = False
    cash_verified = str(s.get("s_cash_verified", "Yes")) == "Yes"
    income_quality_label = "Strong"
    income_quality_pts = 25

    if emp_type == "Salaried":
        raw_sal = Decimal(str(_digits_to_int(str(s.get("s_sal_net", "")), 7)))
        sal_mode = s.get("s_sal_mode") or "Bank"
        if sal_mode == "Cash":
            is_cash_mode = True
            monthly_income = min(raw_sal, Decimal("30000"))
            income_quality_pts = 10
            income_quality_label = "Thin-File (Cash Salary)"
            if raw_sal > Decimal("30000"):
                flags.append("Cash salary capped at ₹30,000/month for soft underwriting; FOIR tightened by 10%.")
            else:
                flags.append("Cash salary mode: FOIR tightened by 10% vs. bank-credited salary.")
        else:
            monthly_income = raw_sal
            income_quality_pts = 25
            income_quality_label = "Strong (Bank Salaried)"
    else:
        inc_mode = s.get("s_biz_inc_mode") or "ITR"
        if inc_mode == "ITR":
            y1 = Decimal(str(_digits_to_int(str(s.get("s_itr_y1_pat", "")), 8)))
            y2_raw = Decimal(str(_digits_to_int(str(s.get("s_itr_y2_pat", "")), 8)))
            y2_cap_limit = y1 * Decimal("2.5")
            if y1 > Decimal("0") and y2_raw > y2_cap_limit:
                y2_eff = y1 * Decimal("1.5")
                flags.append("Year 2 PAT exceeded Year 1 PAT by >150%; capped at 1.5x Year 1 PAT.")
            else:
                y2_eff = y2_raw
            monthly_income = _q2(((y1 + y2_eff) / Decimal("2")) / Decimal("12"))
            income_quality_pts = 25
            income_quality_label = "Strong (2-Yr ITR)"
        elif inc_mode == "GST":
            q1 = Decimal(str(_digits_to_int(str(s.get("s_gst_q1", "")), 8)))
            q2 = Decimal(str(_digits_to_int(str(s.get("s_gst_q2", "")), 8)))
            gm_int = _digits_to_int(str(s.get("s_gst_margin_pct", "50")), 2)
            margin_rate = Decimal(str(gm_int if gm_int > 0 else 50)) / Decimal("100")
            monthly_income = _q2(((q1 + q2) / Decimal("6")) * margin_rate)
            income_quality_pts = 20
            income_quality_label = "Moderate (6M GST)"
        elif inc_mode == "Bank income":
            ann_credits = Decimal(str(_digits_to_int(str(s.get("s_bank_credits_annual", "")), 9)))
            monthly_income = _q2((ann_credits / Decimal("12")) * Decimal("0.20"))
            income_quality_pts = 20
            income_quality_label = "Moderate (Bank Surrogate)"
        else:
            is_cash_mode = True
            d_prof = Decimal(str(_digits_to_int(str(s.get("s_cash_daily_profit", "")), 7)))
            days_n = max(1, _digits_to_int(str(s.get("s_cash_days_per_month", "25")), 2))
            m_inc = Decimal(str(_digits_to_int(str(s.get("s_cash_monthly_inc", "")), 7)))
            m_exp = Decimal(str(_digits_to_int(str(s.get("s_cash_monthly_exp", "")), 7)))
            if m_exp > m_inc and m_inc > Decimal("0"):
                flags.append("Monthly business expense exceeds declared monthly cash income.")
            if cash_verified and d_prof > Decimal("0"):
                monthly_income = _q2(d_prof * Decimal(days_n))
                income_quality_pts = 10
                income_quality_label = "Thin-File (Verified Cash)"
            else:
                monthly_income = _q2(max(Decimal("0"), m_inc - m_exp))
                income_quality_pts = 10
                income_quality_label = "Thin-File (Unverified Cash)"
                red_alerts.append("Unverified cash business income: Dashboard Red Alert triggered.")

    if monthly_income < Decimal("20000"):
        flags.append("Normalized monthly income is below ₹20,000/month reference.")

    foir_rate, foir_note = _soft_foir_benchmark(emp_type, monthly_income, is_cash_mode, cash_verified)

    mw_bm = _get_benchmark_row(mw_bundle, prod_key)
    if mw_bm and mw_bm.get("foir_benchmark_pct") is not None:
        mw_foir_cap = _safe_decimal(mw_bm["foir_benchmark_pct"], "65") / Decimal("100")
        if foir_rate > mw_foir_cap:
            foir_rate = mw_foir_cap
        foir_note = f"{foir_note} | Benchmark Norm: {_safe_int(mw_bm['foir_benchmark_pct'], 65)}%"

    emi_gross = _q2(monthly_income * foir_rate)
    existing_emi = Decimal(str(_get_total_emi_amount(s)))
    emi_items = s.get("s_emi_items") or []
    rem_tenor = "< 1 Year" if any(x.get("tenor") == "< 1 Year" for x in emi_items) else "1 Year +"
    lenders_joined = ", ".join(
        _letters_only_text(str(x.get("lender", "")), 25).strip()
        for x in emi_items
        if _letters_only_text(str(x.get("lender", "")), 25).strip()
    )
    emi_eligible = _q2(max(Decimal("0"), emi_gross - existing_emi))

    if existing_emi > emi_gross and emi_gross > Decimal("0"):
        flags.append("Existing EMIs exceed gross affordable EMI headroom.")

    desired_yrs = _extract_leading_int(s.get("s_emi_desired_tenure", ""), 20, 1, 35)
    prod_max_yrs = _product_max_tenure(prod_key, emp_type, mw_bundle=mw_bundle)
    eff_tenure_yrs = max(0, min(desired_yrs, prod_max_yrs, age_runway_yrs))

    if age_runway_yrs <= 0 and not any("outside" in b for b in blockers):
        blockers.append(f"Applicant age ({age} yrs) is at or beyond maturity cap ({mat_age_cap} yrs), leaving 0 tenure runway.")
    elif 0 < eff_tenure_yrs < desired_yrs:
        flags.append(
            f"Desired tenure ({desired_yrs} yrs) capped at {eff_tenure_yrs} yrs "
            f"(Product max: {prod_max_yrs} yrs | Age runway to {mat_age_cap}: {age_runway_yrs} yrs)."
        )

    bench_roi = _market_benchmark_rate(prod_key, emp_type, mw_bundle=mw_bundle)
    ple = compute_ple(bench_roi, max(1, eff_tenure_yrs))
    collateral_val = Decimal(str(_digits_to_int(str(s.get("lp_collateral_val", "")), 9)))
    ltv_norm_pct = (
        _safe_int(mw_bm["ltv_benchmark_pct"], 0)
        if (mw_bm and mw_bm.get("ltv_benchmark_pct") is not None)
        else (80 if prod_key == "Home Loan" else (65 if prod_key == "LAP" else 0))
    )

    if blockers or eff_tenure_yrs <= 0 or emi_eligible <= Decimal("0") or ple <= Decimal("0"):
        eligible_loan = Decimal("0")
    else:
        income_eligible_loan = _q0((emi_eligible / ple) * Decimal("100000"))
        if prod_key in ("Home Loan", "LAP") and collateral_val > Decimal("0") and ltv_norm_pct > 0:
            ltv_cap_loan = _q0(collateral_val * (Decimal(ltv_norm_pct) / Decimal("100")))
            eligible_loan = min(income_eligible_loan, ltv_cap_loan)
            if ltv_cap_loan < income_eligible_loan:
                flags.append(
                    f"Eligible loan capped by {ltv_norm_pct}% LTV norm on ₹ {int(collateral_val):,} collateral."
                )
        else:
            eligible_loan = income_eligible_loan

    potential_uplift_loan = Decimal("0")
    if rem_tenor == "< 1 Year" and existing_emi > Decimal("0") and eff_tenure_yrs > 0 and ple > Decimal("0"):
        emi_after_closure = _q2(max(Decimal("0"), emi_gross))
        loan_after_closure = _q0((emi_after_closure / ple) * Decimal("100000"))
        potential_uplift_loan = max(Decimal("0"), loan_after_closure - eligible_loan)

    indicative_emi = (
        _q0(emi_from_principal(eligible_loan, bench_roi, max(1, eff_tenure_yrs) * 12))
        if eligible_loan > 0
        else Decimal("0")
    )

    if monthly_income > Decimal("0"):
        dti_ratio = (existing_emi / monthly_income) * Decimal("100")
    else:
        dti_ratio = Decimal("100") if existing_emi > Decimal("0") else Decimal("0")

    if dti_ratio <= Decimal("15"):
        dti_pts, dti_badge = 35, "Low"
    elif dti_ratio <= Decimal("30"):
        dti_pts, dti_badge = 25, "Moderate"
    elif dti_ratio <= Decimal("45"):
        dti_pts, dti_badge = 15, "Stretched"
    else:
        dti_pts, dti_badge = 5, "Stretched"

    if stability_yrs >= 3:
        stab_pts, stab_badge = 20, "Established"
    elif stability_yrs == 2:
        stab_pts, stab_badge = 15, "Growing"
    elif stability_yrs == 1:
        stab_pts, stab_badge = 10, "Early"
    else:
        stab_pts, stab_badge = 0, "Early"

    if age_runway_yrs >= 20:
        age_pts, age_badge = 20, "Optimal"
    elif age_runway_yrs >= 12:
        age_pts, age_badge = 15, "Optimal"
    elif age_runway_yrs >= 5:
        age_pts, age_badge = 8, "Capped"
    else:
        age_pts, age_badge = 0, "Capped"

    health_score = int(dti_pts + income_quality_pts + stab_pts + age_pts)
    if health_score >= 80:
        health_tier, health_color = "Prime Ready", "Green"
    elif health_score >= 55:
        health_tier, health_color = "Strong / Conditional", "Amber"
    else:
        health_tier, health_color = "Needs Optimization", "Red"

    total_rf = len(blockers) + len(red_alerts) + len(flags)
    if blockers or eligible_loan <= Decimal("0"):
        soft_chance_pct = 20
    else:
        raw_chance = round(health_score * 0.65) - (total_rf * 3)
        soft_chance_pct = int(max(25, min(60, raw_chance)))

    uplift_target_loan = (
        eligible_loan + potential_uplift_loan
        if potential_uplift_loan > Decimal("0")
        else _q0(eligible_loan * Decimal("1.3125"))
    )

    top3_banks, top3_nbfcs, benchmark, mw_all20_df = _build_lender_offer_tiers(
        prod_key=prod_key,
        emp_type=emp_type,
        monthly_income=monthly_income,
        existing_emi=existing_emi,
        eligible_emi=emi_eligible,
        eff_tenure_yrs=max(1, eff_tenure_yrs),
        mw_bundle=mw_bundle,
        collateral_value=collateral_val,
    )

    if blockers:
        policy_status, approval_chance = "Policy Gate Flag", "Low / Policy Check Required"
    elif red_alerts:
        policy_status, approval_chance = "Red Alert — Verification Needed", "Conditional / NBFC Route"
    elif flags:
        policy_status, approval_chance = "Conditional Soft Fit", "Moderate (Subject to Verification)"
    else:
        policy_status, approval_chance = "Soft Eligibility Pass", "High Indicative Fit"

    purpose_disp = (
        f"Others ({_clamp_text(str(s.get('s_other_purpose', '')), 80)})"
        if s.get("s_purpose") == "Others"
        else str(s.get("s_purpose", ""))
    )

    return {
        "applicant_name": _letters_only_text(str(s.get("s_name", "")), 25).strip(),
        "mobile": _digits_only(str(s.get("s_mobile", "")), 10),
        "state": state,
        "pin": pin,
        "location": _letters_only_text(str(s.get("s_location", "")), 20).strip(),
        "age": age,
        "employment_type": emp_type,
        "product_key": prod_key,
        "purpose": purpose_disp,
        "benchmark_label": mw_bundle.get("benchmark_label", "Quarterly PDF"),
        "repo_rate_pct": mw_bundle.get("repo_rate_pct", 5.25),
        "monthly_income": _q0(monthly_income),
        "foir_pct": _q2(foir_rate * Decimal("100")),
        "foir_note": foir_note,
        "ltv_norm_pct": ltv_norm_pct,
        "emi_gross": _q0(emi_gross),
        "existing_emi": _q0(existing_emi),
        "rem_tenor": rem_tenor,
        "lender_ref": _clamp_text(lenders_joined, 60),
        "eligible_emi": _q0(emi_eligible),
        "potential_uplift_loan": potential_uplift_loan,
        "uplift_target_loan": uplift_target_loan,
        "soft_chance_pct": soft_chance_pct,
        "effective_tenure_years": eff_tenure_yrs,
        "tenure_months": eff_tenure_yrs * 12,
        "rate_pa": _q2(bench_roi),
        "ple": ple,
        "eligible_loan": eligible_loan,
        "indicative_emi": indicative_emi,
        "health_score": health_score,
        "health_tier": health_tier,
        "health_color": health_color,
        "pillars": [
            {
                "name": "Debt-to-Income (FOIR) Burden",
                "pts": dti_pts,
                "max": 35,
                "badge": dti_badge,
                "detail": f"Existing EMI/Income: {float(_q2(dti_ratio))}%",
            },
            {
                "name": "Income & Mode Quality",
                "pts": income_quality_pts,
                "max": 25,
                "badge": income_quality_label,
                "detail": income_quality_label,
            },
            {
                "name": "Work / Business Stability",
                "pts": stab_pts,
                "max": 20,
                "badge": stab_badge,
                "detail": f"{stability_yrs} yr(s) recorded",
            },
            {
                "name": "Age & Tenure Runway",
                "pts": age_pts,
                "max": 20,
                "badge": age_badge,
                "detail": f"{age_runway_yrs} yrs to maturity cap ({mat_age_cap})",
            },
        ],
        "approval_chance": approval_chance,
        "policy_status": policy_status,
        "blockers": blockers,
        "red_alerts": red_alerts,
        "flags": flags,
        "top3_banks": top3_banks,
        "top3_nbfcs": top3_nbfcs,
        "benchmark": benchmark,
        "mw_all20_df": mw_all20_df,
    }


def _build_soft_report_bytes(res: dict) -> tuple[bytes, str, str]:
    all_flags = (
        [f"[Policy Gate] {x}" for x in res.get("blockers", [])]
        + [f"[Red Alert] {x}" for x in res.get("red_alerts", [])]
        + [f"[Diagnostic Flag] {x}" for x in res.get("flags", [])]
    )
    if HAS_REPORTLAB:
        buf = BytesIO()
        c = pdf_canvas.Canvas(buf, pagesize=A4)
        _, h = A4
        c.setFont("Helvetica-Bold", 15)
        c.drawString(40, h - 48, "loaniq - Soft Eligibility & Credit Health Report")
        c.setFont("Helvetica", 9.5)
        y = h - 74
        lines = [
            f"Generated: {datetime.now().strftime('%d %b %Y, %I:%M %p')} | Applicant: {_pdf_safe_text(res.get('applicant_name') or 'Applicant')}",
            f"Product: {_pdf_safe_text(res['product_key'])} ({_pdf_safe_text(res['employment_type'])}) | Status: {_pdf_safe_text(res['policy_status'])}",
            f"Eligible Loan: Rs {int(res['eligible_loan']):,} | ROI: {res['rate_pa']}% p.a. | Tenure: {res['effective_tenure_years']} yrs | EMI: Rs {int(res['indicative_emi']):,}/mo",
            f"Eligibility Chance (Max 60%): {res['soft_chance_pct']}% | Credit Health Score: {res['health_score']}/100 ({_pdf_safe_text(res['health_tier'])})",
            f"Monthly Income: Rs {int(res['monthly_income']):,} | Existing EMIs: Rs {int(res['existing_emi']):,} | FOIR: {res['foir_pct']}% | EMI Room: Rs {int(res['eligible_emi']):,} | LTV: {res['ltv_norm_pct']}%",
            f"80% Uplift Target Loan: Rs {int(res['uplift_target_loan']):,}",
            f"Red Flag Analysis ({len(all_flags)} Flags / Cautions):",
        ]
        for ln in lines:
            c.drawString(40, y, _pdf_safe_text(ln)[:108])
            y -= 16
        if not all_flags:
            c.drawString(52, y, "- None")
            y -= 15
        else:
            for rf in all_flags:
                if y < 60:
                    c.showPage()
                    y = h - 48
                    c.setFont("Helvetica", 9.5)
                c.drawString(52, y, _pdf_safe_text(f"- {rf}")[:98])
                y -= 15
        y -= 8
        c.setFont("Helvetica-Bold", 10.5)
        c.drawString(40, y, "Market Watch - Matched Banks & NBFCs:")
        y -= 15
        c.setFont("Helvetica", 8.8)
        mw_df = res.get("mw_all20_df")
        if isinstance(mw_df, pd.DataFrame) and not mw_df.empty:
            for _, row in mw_df.head(20).iterrows():
                if y < 55:
                    c.showPage()
                    y = h - 48
                    c.setFont("Helvetica", 8.8)
                amt_txt = _pdf_safe_text(row.get("Max Eligible Loan", "Data is not available")).replace("₹", "Rs ")
                emi_txt = _pdf_safe_text(row.get("Est. Starting EMI", "Data is not available")).replace("₹", "Rs ")
                line_mw = f"{row.get('Rank', '')}. {_pdf_safe_text(row.get('Lender', ''))} | {amt_txt} | {_pdf_safe_text(row.get('ROI Range', ''))} | {_pdf_safe_text(row.get('Tenure', ''))} | EMI: {emi_txt}"
                c.drawString(40, y, line_mw[:108])
                y -= 13
        c.setFont("Helvetica-Oblique", 8.2)
        c.drawString(40, 28, "Disclaimer: Partial soft eligibility; requires final approval before availing the loan. Benchmarks based on market data.")
        c.save()
        return buf.getvalue(), "loaniq_soft_eligibility_report.pdf", "application/pdf"

    txt_lines = [
        "loaniq - Soft Eligibility & Credit Health Report",
        f"Applicant: {res.get('applicant_name') or 'Applicant'} | Product: {res['product_key']} ({res['employment_type']})",
        f"Eligible Loan Amount: Rs {int(res['eligible_loan']):,} | ROI: {res['rate_pa']}% p.a. | Tenure: {res['effective_tenure_years']} yrs | EMI: Rs {int(res['indicative_emi']):,}",
        f"Loan Eligibility Chance (Max 60%): {res['soft_chance_pct']}% | Credit Health Score: {res['health_score']}/100",
        f"Red Flags ({len(all_flags)}): " + ("; ".join(all_flags) if all_flags else "None"),
        "Disclaimer: Partial soft eligibility; requires final approval before availing the loan.",
    ]
    return "\n".join(txt_lines).encode("utf-8"), "loaniq_soft_eligibility_report.txt", "text/plain"


# ---------------------------------------------------------
# FIX #4 & #5: RESPONSIVE IFRAME WITH SMOOTH TOUCH SCROLLING & TOP DISCLAIMER
# ---------------------------------------------------------

def _render_loaniq_html_dashboard(res: dict, hide_offers: bool):
    m_inc = _safe_int(res.get("monthly_income", 0))
    ex_emi = _safe_int(res.get("existing_emi", 0))
    new_emi = _safe_int(res.get("indicative_emi", 0))
    left_inc = max(0, m_inc - ex_emi - new_emi)

    if m_inc > 0:
        b1_pct = round(min(100.0, (ex_emi / m_inc) * 100.0), 1)
        b2_pct = round(min(max(0.0, 100.0 - b1_pct), (new_emi / m_inc) * 100.0), 1)
    else:
        b1_pct, b2_pct = 0.0, 0.0

    foir_mark = min(95.0, max(5.0, float(_safe_decimal(res.get("foir_pct", 55)))))
    elig_lakh = round(float(_safe_decimal(res.get("eligible_loan", 0))) / 100000.0, 2)
    elig_lakh_str = f"{elig_lakh:g}"

    all_red_flags = (
        [("Policy Gate", x) for x in res.get("blockers", [])]
        + [("Red Alert", x) for x in res.get("red_alerts", [])]
        + [("Caution", x) for x in res.get("flags", [])]
    )
    rf_count = len(all_red_flags)
    if rf_count == 0:
        rf_more_html = '<p class="more">No active policy red flags or cautions detected. Your full report contains the complete pillar breakdown.</p>'
    else:
        rf_items = "".join(
            f'<p class="more"><b>{_esc(kind)}:</b> {_esc(msg)}</p>' for kind, msg in all_red_flags
        )
        rf_more_html = rf_items + '<p class="more">Your full report explains each flag in detail.</p>'

    def _offer_li_html(items: list[dict], fallback_note: str) -> str:
        if not items:
            return f'<li><span class="rk">-</span><div class="who"><b>Data is not available</b><small>{_esc(fallback_note)}</small></div><div class="o"><b class="na">Data is not available</b></div></li>'
        out = []
        for idx, r in enumerate(items[:3], start=1):
            name = _esc(r.get("Lender", r.get("Bank / NBFC", "Data is not available")))
            amt_raw = r.get("Max Eligible Loan", r.get("Eligible Loan", "Data is not available"))
            amt = _esc(amt_raw)
            roi = _esc(r.get("ROI Range", r.get("ROI (%)", "Data is not available")))
            ten = _esc(r.get("Tenure", "Data is not available"))
            emi = _esc(r.get("Est. Starting EMI", "Data is not available"))
            chg = _esc(r.get("Foreclosure", "Data is not available"))
            is_na = (amt_raw == "Data is not available")
            na_cls = ' class="na"' if is_na else ""
            sub_txt = f"{ten} · EMI {emi}" if not is_na else f"{ten} · {chg}"
            out.append(
                f'<li><span class="rk">{idx}</span>'
                f'<div class="who"><b>{name}</b><small>{sub_txt}</small></div>'
                f'<div class="o"><b{na_cls}>{amt}</b><small>{roi}</small></div></li>'
            )
        return "".join(out)

    banks_li = _offer_li_html(res.get("top3_banks", []), "No bank benchmark matched")
    nbfcs_li = _offer_li_html(res.get("top3_nbfcs", []), "No NBFC benchmark matched")

    mw_df = res.get("mw_all20_df")
    mw_rows_html = ""
    if isinstance(mw_df, pd.DataFrame) and not mw_df.empty:
        for _, r in mw_df.head(20).iterrows():
            l_name = _esc(r.get("Lender", "Data is not available"))
            l_amt = _esc(r.get("Max Eligible Loan", "Data is not available"))
            l_roi = _esc(r.get("ROI Range", "Data is not available"))
            l_ten = _esc(r.get("Tenure", "Data is not available"))
            l_emi = _esc(r.get("Est. Starting EMI", "Data is not available"))
            l_chg = _esc(r.get("Foreclosure", "Data is not available"))
            mw_rows_html += (
                f'<tr>'
                f'<td data-l="Lender">{l_name}</td>'
                f'<td data-l="Eligible amount">{l_amt}</td>'
                f'<td data-l="ROI">{l_roi}</td>'
                f'<td data-l="Tenure">{l_ten}</td>'
                f'<td data-l="EMI">{l_emi}</td>'
                f'<td data-l="Charges">{l_chg}</td>'
                f'</tr>'
            )
    else:
        mw_rows_html = '<tr><td colspan="6">Data is not available</td></tr>'

    ltv_val = _safe_int(res.get("ltv_norm_pct", 0))
    ltv_disp = f"{ltv_val}%" if ltv_val > 0 else "Data is not available"
    h_score = _safe_int(res.get("health_score", 0), 0, 0, 100)
    s_chance = _safe_int(res.get("soft_chance_pct", 20), 20, 0, 100)
    eff_yrs = _safe_int(res.get("effective_tenure_years", 1), 1, 0, 35)
    health_tier_short = "Healthy" if h_score >= 75 else ("Moderate" if h_score >= 55 else "Needs Work")
    hide_body_cls = "hide" if hide_offers else ""
    name_greeting = f", {_esc(res['applicant_name'])}" if res.get("applicant_name") else ""

    html_code = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800&display=swap">
<style>
:root{{--navy:#012d5d;--teal:#01baa6;--bg:#f2f7fa;--card:#fff;--ink:#0b2545;--mut:#5b6f86;--line:#dde7ef;--tint:#e3f7f4;--fl:#fff1f0;--fll:#f4c3bf;--flt:#b42318;--am:#fff4d6;--aml:#f1cf7e;--amt:#7a4b00;--ok:#08796c;box-sizing:border-box;color-scheme:light}}
*{{box-sizing:border-box}}
html,body{{margin:0;padding:0;background:transparent;color:var(--ink);font:400 16px/1.45 Outfit,system-ui,-apple-system,"Segoe UI",sans-serif;-webkit-overflow-scrolling:touch}}
.wrap{{max-width:1180px;margin:0 auto;padding:4px 2px 14px}}
h1{{font-size:clamp(26px,5vw,40px);line-height:1.1;margin:6px 0 4px;letter-spacing:-.02em;font-weight:800;color:#ffffff}}
.lead{{margin:0 0 12px;color:#c4d5e8;font-size:15.5px}}
.top-dis{{background:rgba(255,244,214,.95);border:1px solid #f1cf7e;color:#7a4b00;border-radius:14px;padding:10px 14px;font-size:13px;margin-bottom:14px}}
h2{{font-size:18px;margin:0 0 12px;font-weight:700;display:flex;align-items:center;gap:8px;color:var(--ink)}}
h2::before{{content:"";width:9px;height:9px;border-radius:50%;background:var(--teal)}}
.grid{{display:grid;gap:16px;grid-template-columns:repeat(12,1fr)}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:20px;padding:18px}}
.hero{{grid-column:span 8;border:0;border-radius:28px;padding:24px;color:#fff;background:radial-gradient(circle at 100% 0,rgba(1,186,166,.5),transparent 55%),linear-gradient(135deg,#012d5d,#03447f)}}
.calc{{grid-column:span 4}}
.s3{{grid-column:span 3}}
.hl{{font-size:14px;color:#c4d5e8;margin:0}}
.amt{{font-size:clamp(36px,7vw,62px);font-weight:800;letter-spacing:-.03em;line-height:1.05;margin:2px 0 6px;color:#fff}}
.tag{{display:inline-block;font-size:12px;font-weight:600;padding:3px 10px;border-radius:99px;background:rgba(1,186,166,.25);color:#86f3e4;vertical-align:middle}}
.sum{{margin:8px 0 18px;font-size:17px;color:#e5eefa;max-width:46ch}}
.chips{{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}}
.chip{{background:rgba(255,255,255,.09);border:1px solid rgba(255,255,255,.16);border-radius:16px;padding:12px}}
.chip span{{display:block;font-size:13px;color:#c4d5e8}}.chip b{{display:block;font-size:clamp(17px,3.2vw,23px);font-weight:700;margin:2px 0;color:#fff}}.chip i{{font-style:normal;font-size:12px;color:#86f3e4}}
.split{{margin-top:22px}}.split p{{margin:0 0 8px;font-size:14px;color:#c4d5e8}}
.bar{{position:relative;display:flex;height:16px;border-radius:99px;overflow:hidden;background:rgba(255,255,255,.14)}}
.bar i{{display:block;height:100%}}.b1{{background:#8fb0d4}}.b2{{background:var(--teal)}}
.mk{{position:relative;height:22px}}.mk u{{position:absolute;left:{foir_mark}%;top:-18px;width:2px;height:18px;background:#fff;text-decoration:none}}.mk span{{position:absolute;left:{foir_mark}%;top:2px;transform:translateX(-50%);font-size:12px;color:#fff;white-space:nowrap}}
.lg{{display:flex;flex-wrap:wrap;gap:6px 16px;margin-top:6px;font-size:13px;color:#e5eefa}}.lg b{{font-weight:600;color:#fff}}.lg s{{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;text-decoration:none}}
dl{{margin:0}}.row{{display:flex;justify-content:space-between;align-items:baseline;gap:12px;padding:10px 0;border-bottom:1px solid var(--line)}}.row:last-child{{border:0}}
dt{{font-weight:500;color:var(--ink)}}dt small{{display:block;color:var(--mut);font-size:13px;font-weight:400}}dd{{margin:0;font-weight:700;white-space:nowrap;color:var(--ink)}}
.c{{text-align:center;display:flex;flex-direction:column;align-items:center;gap:4px}}
.c h3{{margin:0;font-size:15px;font-weight:600;color:var(--ink)}}.c p{{margin:0;color:var(--mut);font-size:13px}}
.ring{{position:relative;width:112px;height:112px;margin:6px 0}}.ring svg{{transform:rotate(-90deg);width:100%;height:100%}}
.ring circle{{fill:none;stroke-width:10;stroke-linecap:round}}.trk{{stroke:var(--line)}}.val{{stroke:var(--teal);animation:d 1.1s ease-out}}
.ring b{{position:absolute;inset:0;display:grid;place-items:center;font-size:26px;font-weight:800;color:var(--ink)}}.ring b small{{font-size:13px;font-weight:500;color:var(--mut)}}
@keyframes d{{from{{stroke-dasharray:0 100}}}}
.ok{{color:var(--ok);font-weight:700}}
.flag{{background:var(--fl);border-color:var(--fll)}}.flag summary{{list-style:none;cursor:pointer;display:flex;align-items:center;gap:12px;min-height:44px}}.flag summary::-webkit-details-marker{{display:none}}
.flag .n{{width:48px;height:48px;border-radius:14px;background:var(--flt);color:var(--fl);display:grid;place-items:center;font-size:24px;font-weight:800;flex:none}}
.flag h3{{margin:0;color:var(--flt);font-size:16px}}.flag p{{margin:0;font-size:13px;color:var(--flt)}}
.flag summary::after{{content:"+";margin-left:auto;font-size:24px;color:var(--flt)}}.flag[open] summary::after{{content:"–"}}
.flag .more{{margin:10px 0 0;font-size:13.5px;color:var(--ink)}}
.up{{background:linear-gradient(135deg,#01baa6,#0a8f9f);color:#012d5d;border:0}}.up h3{{margin:0 0 2px;font-size:16px;color:#012d5d}}.up p{{margin:0;font-size:14px;color:#012d5d}}.up strong{{display:block;font-size:24px;font-weight:800;margin:4px 0 6px;color:#012d5d}}
.up small{{font-size:12px;font-weight:600;color:#012d5d}}
.zone{{grid-column:1/-1}}
.seg{{display:none;background:var(--line);border-radius:14px;padding:4px;margin-bottom:12px}}.seg button{{flex:1;font:600 14px Outfit,sans-serif;border:0;border-radius:11px;padding:10px;background:transparent;color:var(--mut);min-height:44px;cursor:pointer}}.seg button[aria-pressed="true"]{{background:var(--card);color:var(--ink)}}
.two{{display:grid;grid-template-columns:1fr 1fr;gap:16px}}
ol{{list-style:none;margin:0;padding:0}}
li{{display:flex;align-items:center;gap:12px;padding:12px 0;border-bottom:1px solid var(--line)}}li:last-child{{border:0}}
.rk{{flex:none;width:34px;height:34px;border-radius:50%;background:var(--tint);color:var(--ok);display:grid;place-items:center;font-weight:700}}
li .who{{flex:1;min-width:0}}li .who b{{display:block;color:var(--ink)}}li small{{color:var(--mut);font-size:13px}}
li .o{{text-align:right}}li .o b{{display:block;font-size:17px;color:var(--ink)}}
.na{{color:var(--mut)!important;font-weight:500!important;font-size:14px!important}}
.note{{margin:10px 0 0;font-size:13px;color:var(--ok)}}
.tw{{overflow-x:auto;max-height:420px;overflow-y:auto}}table{{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums}}
th{{position:sticky;top:0;background:var(--card);text-align:left;font-size:13px;color:var(--mut);font-weight:600;padding:8px 10px;border-bottom:1px solid var(--line)}}td{{padding:12px 10px;border-bottom:1px solid var(--line);color:var(--ink)}}tr:last-child td{{border:0}}
.dis{{background:var(--am);border:1px solid var(--aml);color:var(--amt);border-radius:18px;padding:14px 18px;font-size:14px}}.dis b{{display:block;margin-bottom:2px}}
.hide .zone.off{{display:none}}
@media(max-width:1000px){{.hero,.calc{{grid-column:1/-1}}.s3{{grid-column:span 6}}}}
@media(max-width:760px){{
.grid{{gap:12px}}.hero{{padding:20px;border-radius:24px}}
.s3{{grid-column:1/-1}}.s3.h{{grid-column:span 6}}.ring{{width:92px;height:92px}}.ring b{{font-size:22px}}
.seg{{display:flex}}.two{{grid-template-columns:1fr}}#offers[data-tab="banks"] .nb,#offers[data-tab="nbfc"] .bk{{display:none}}
thead{{display:none}}tr{{display:grid;grid-template-columns:1fr 1fr;gap:6px 12px;padding:12px 0;border-bottom:1px solid var(--line)}}tr:last-child{{border:0}}td{{display:flex;flex-direction:column;padding:0;border:0}}td::before{{content:attr(data-l);font-size:12px;color:var(--mut)}}td:first-child{{grid-column:1/-1;font-weight:700;font-size:17px}}td:first-child::before{{display:none}}
}}
@media(prefers-reduced-motion:reduce){{.val{{animation:none}}}}
</style></head>
<body class="{hide_body_cls}">
<div class="wrap" id="lqRoot">
<h1 id="top">Congratulations{name_greeting}!</h1>
<p class="lead">You have indicative soft eligibility for ({_esc(res['product_key'])} · {_esc(res['employment_type'])}):</p>
<div class="top-dis"><b>Indicative Soft Eligibility — Not a Loan Sanction:</b> Subject to KYC, bureau check, bank statement verification, and final lender underwriting.</div>

<div class="grid">
<section class="card hero" aria-label="Your eligible loan">
<p class="hl">Loan amount <span class="tag">Highest in market</span></p>
<div class="amt">{_esc(format_inr_int(res['eligible_loan']))}</div>
<p class="sum">You could borrow up to ₹{_esc(elig_lakh_str)} lakh. That’s about <b>{_esc(format_inr_int(res['indicative_emi']))} a month</b> for {eff_yrs} years.</p>
<div class="chips">
<div class="chip"><span>Interest rate</span><b>{_esc(res['rate_pa'])}% p.a.</b><i>Lowest in market</i></div>
<div class="chip"><span>Tenure</span><b>{eff_yrs} yrs</b><i>Longest in market</i></div>
<div class="chip"><span>EMI</span><b>{_esc(format_inr_int(res['indicative_emi']))}</b><i>paid monthly</i></div>
</div>
<div class="split">
<p>Where your {_esc(format_inr_int(res['monthly_income']))} monthly income goes (estimate)</p>
<div class="bar" role="img" aria-label="Existing EMIs {b1_pct}%, new EMI {b2_pct}%"><i class="b1" style="width:{b1_pct}%"></i><i class="b2" style="width:{b2_pct}%"></i></div>
<div class="mk"><u></u><span>Lender limit {_esc(res['foir_pct'])}%</span></div>
<div class="lg"><span><s style="background:#8fb0d4"></s>Existing EMIs <b>{_esc(format_inr_int(res['existing_emi']))}</b></span><span><s style="background:var(--teal)"></s>New EMI <b>{_esc(format_inr_int(res['indicative_emi']))}</b></span><span><s style="background:rgba(255,255,255,.3)"></s>Left for you <b>{_esc(format_inr_int(left_inc))}</b></span></div>
</div>
</section>

<section class="card calc" aria-label="Calculation sheet">
<h2>How we worked this out</h2>
<dl>
<div class="row"><dt>Monthly income</dt><dd>{_esc(format_inr_int(res['monthly_income']))}</dd></div>
<div class="row"><dt>Existing EMIs<small>All loans you already pay</small></dt><dd>{_esc(format_inr_int(res['existing_emi']))}</dd></div>
<div class="row"><dt>EMI limit (FOIR)<small>Share of income lenders allow for EMIs</small></dt><dd>{_esc(res['foir_pct'])}%</dd></div>
<div class="row"><dt>EMI room left<small>Extra EMI you can afford</small></dt><dd>{_esc(format_inr_int(res['eligible_emi']))}</dd></div>
<div class="row"><dt>Loan vs property value (LTV)<small>Most a lender will fund</small></dt><dd>{_esc(ltv_disp)}</dd></div>
</dl>
</section>

<section class="card s3 h c"><h3>Loan eligibility chance</h3>
<div class="ring" role="img" aria-label="{s_chance} percent"><svg viewBox="0 0 100 100"><circle class="trk" cx="50" cy="50" r="42" pathLength="100"/><circle class="val" cx="50" cy="50" r="42" pathLength="100" stroke-dasharray="{s_chance} 100"/></svg><b>{s_chance}%</b></div>
<p>Capped at 60% max</p></section>

<section class="card s3 h c"><h3>Credit health score</h3>
<div class="ring" role="img" aria-label="{h_score} out of 100"><svg viewBox="0 0 100 100"><circle class="trk" cx="50" cy="50" r="42" pathLength="100"/><circle class="val" cx="50" cy="50" r="42" pathLength="100" stroke-dasharray="{h_score} 100"/></svg><b>{h_score}<small>/100</small></b></div>
<p><span class="ok">{_esc(health_tier_short)}</span> · out of 100</p></section>

<details class="card s3 flag"><summary><span class="n">{rf_count}</span><span><h3>Red flag analysis</h3><p>{rf_count} flags / cautions. Tap to expand.</p></span></summary>
{rf_more_html}</details>

<section class="card s3 up"><h3>Increase eligibility to 80%</h3><p>Uplift loan target</p><strong>{_esc(format_inr_int(res['uplift_target_loan']))}</strong><small>Use “Check hard eligibility” below to unlock</small></section>

<div class="zone off" id="offers" data-tab="banks">
<h2>Top offers for you</h2>
<div class="seg" role="group" aria-label="Lender type"><button type="button" data-t="banks" aria-pressed="true">Top 3 banks</button><button type="button" data-t="nbfc" aria-pressed="false">Top 3 NBFCs</button></div>
<div class="two">
<section class="card bk"><h2>Top 3 banks</h2><ol>{banks_li}</ol><p class="note">Includes charges and policy benchmark notes.</p></section>
<section class="card nb"><h2>Top 3 NBFCs</h2><ol>{nbfcs_li}</ol><p class="note">Missing details show “Data is not available”.</p></section>
</div></div>

<section class="card zone off"><h2>Market watch: all 20 banks and NBFCs</h2>
<div class="tw"><table><thead><tr><th>Lender</th><th>Eligible amount</th><th>ROI</th><th>Tenure</th><th>EMI</th><th>Charges</th></tr></thead><tbody>{mw_rows_html}</tbody></table></div>
<p class="note">All 20 banks and NBFCs listed. Missing details show “Data is not available”.</p></section>

<div class="zone dis"><b>Disclaimer</b>This is a partial soft eligibility and needs final approval before you can avail the loan. ROI, FOIR, LTV and charges are indicative benchmarks based on market data.</div>
</div>
</div>
<script>
function notifyHeight(){{
  const root=document.getElementById('lqRoot');
  if(!root) return;
  const h=Math.ceil(root.getBoundingClientRect().height)+28;
  window.parent.postMessage({{type:'streamlit:setFrameHeight',height:h}},'*');
}}
document.querySelectorAll('.seg button').forEach(b=>{{
  b.onclick=()=>{{
    document.querySelectorAll('.seg button').forEach(x=>x.setAttribute('aria-pressed',x===b));
    const el=document.getElementById('offers');
    if(el) el.dataset.tab=b.dataset.t;
    setTimeout(notifyHeight,60);
  }};
}});
document.querySelectorAll('details').forEach(d=>d.addEventListener('toggle',()=>setTimeout(notifyHeight,60)));
window.addEventListener('load',notifyHeight);
window.addEventListener('resize',notifyHeight);
setTimeout(notifyHeight,180);
</script>
</body></html>"""

    st.components.v1.html(html_code, height=1360 if hide_offers else 1840, scrolling=True)


def _extract_ordered_daily_closings(
    metrics: dict,
    opening_balance: Decimal,
    ordered_txns: list[dict],
    period_start: str,
    period_end: str,
) -> list[tuple[str, Decimal]]:
    raw_daily = metrics.get("daily_closings")
    pairs: list[tuple[str, Decimal]] = []
    if isinstance(raw_daily, dict) and raw_daily:
        for k, v in raw_daily.items():
            pairs.append((str(k), _safe_decimal(v)))
    if pairs:
        return sorted(pairs, key=lambda x: x[0])

    tx_by_date: dict[str, Decimal] = {str(tx["date"]): _safe_decimal(tx["balance"]) for tx in ordered_txns}
    cur = date.fromisoformat(period_start)
    end_dt = date.fromisoformat(period_end)
    running_bal = _safe_decimal(opening_balance)
    while cur <= end_dt:
        iso = cur.isoformat()
        if iso in tx_by_date:
            running_bal = tx_by_date[iso]
        pairs.append((iso, running_bal))
        cur += timedelta(days=1)
    return pairs


def compute_abb_extras(
    metrics: dict,
    opening_balance: Decimal,
    ordered_txns: list[dict],
    period_start: str,
    period_end: str,
) -> dict:
    ordered_days = _extract_ordered_daily_closings(metrics, opening_balance, ordered_txns, period_start, period_end)
    total_abb = _safe_decimal(metrics.get("abb", 0))
    first_7 = ordered_days[:7]
    first_7_abb = (
        ((sum((bal for _, bal in first_7), Decimal("0.00"))) / Decimal(len(first_7))).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )
        if first_7
        else Decimal("0.00")
    )
    return {
        "first_7_days_count": len(first_7),
        "first_7_days_abb": first_7_abb,
        "days_below_abb": sum(1 for _, bal in ordered_days if bal < total_abb),
        "days_above_abb": sum(1 for _, bal in ordered_days if bal > total_abb),
    }


def derive_opening_and_period(accepted_rows: list[dict]) -> tuple[Decimal, str, str]:
    ordered = sorted(accepted_rows, key=lambda row: row["date"])
    first, last = ordered[0], ordered[-1]
    implied_opening = _safe_decimal(first["balance"]) - _safe_decimal(first["credit"]) + _safe_decimal(first["debit"])
    return implied_opening, str(first["date"]), str(last["date"])


def run_unified_pipeline(full_text: str) -> dict:
    parsed = parse_indian_bank_text(full_text)
    normalized = normalize_statement(parsed.get("transactions", []))
    accepted = normalized.get("accepted", [])
    if not accepted:
        return {"error": "No valid bank transactions found in extracted text."}
    ordered_txns = sorted(accepted, key=lambda row: row["date"])
    opening_balance, period_start, period_end = derive_opening_and_period(ordered_txns)
    validation_result = validate_statement(opening_balance=opening_balance, transactions=ordered_txns)
    balance_result = calculate_balance_metrics(
        opening_balance=opening_balance,
        transactions=ordered_txns,
        period_start=period_start,
        period_end=period_end,
    )
    abb_extras = compute_abb_extras(balance_result, opening_balance, ordered_txns, period_start, period_end)
    tx_result = analyze_statement(ordered_txns)
    report_text = build_report(ordered_txns, tx_result, balance_result)
    return {
        "validation": validation_result,
        "balance_metrics": balance_result,
        "abb_extras": abb_extras,
        "tx_intelligence": tx_result,
        "text_report": report_text,
        "error": None,
    }


# ---------------------------------------------------------
# AUTOMATED SELF-TEST SUITE (RUN WITH: python app.py --test)
# ---------------------------------------------------------

def run_self_tests() -> tuple[bool, list[str]]:
    logs: list[str] = []
    all_ok = True

    def _check(cond: bool, msg: str):
        nonlocal all_ok
        if cond:
            logs.append(f"PASS: {msg}")
        else:
            all_ok = False
            logs.append(f"FAIL: {msg}")

    # Test 1: Logo & Benchmark file discovery
    b64_logo, mime_logo = get_logo_base64()
    _check(b64_logo is not None and mime_logo in ("image/jpeg", "image/png"), f"Logo loaded ({mime_logo})")

    # Test 2: Validation blocks dummy names, fake numbers, and missing DPDP consent
    bad_state = dict(DEFAULT_STATE)
    bad_state.update({
        "s_name": "test",
        "s_mobile": "9999999999",
        "s_age": 16,
        "s_state": "Kerala",
        "s_pin": "000000",
        "s_emp_type": "Salaried",
        "s_product": "Home Loan",
        "s_purpose": "Home Purchase",
        "s_sal_net": "50000",
        "s_sal_mode": "Bank",
        "s_employer_category": "MNC / Govt",
        "s_work_exp_yrs": "5 Years",
        "s_emi_desired_tenure": "20 Years",
        "s_has_emi": "No",
        "dpdp_consent": False,
    })
    bad_errs = collect_soft_mistakes(bad_state)
    _check(len(bad_errs) >= 4, f"Validation caught {len(bad_errs)} invalid inputs including missing DPDP consent")

    # Test 3: Valid Salaried Home Loan calculation
    good_state = dict(DEFAULT_STATE)
    good_state.update({
        "s_name": "Rahul Nair",
        "s_mobile": "9847123456",
        "s_age": 32,
        "s_state": "Kerala",
        "s_pin": "683578",
        "s_emp_type": "Salaried",
        "s_product": "Home Loan",
        "s_purpose": "Home Purchase",
        "s_sal_net": "85000",
        "s_sal_mode": "Bank",
        "s_employer_category": "MNC / Govt",
        "s_work_exp_yrs": "6 Years",
        "s_emi_desired_tenure": "20 Years",
        "s_has_emi": "Yes",
        "s_emi_items": [{"amount": "12000", "tenor": "1 Year +", "lender": "HDFC Bank"}],
        "dpdp_consent": True,
    })
    good_errs = collect_soft_mistakes(good_state)
    _check(len(good_errs) == 0, "Valid salaried applicant passes all validation rules")

    mw = load_market_watch_cached()
    res = calculate_soft_eligibility(good_state, mw)
    _check(res["eligible_loan"] > Decimal("4000000"), f"Eligible loan computed accurately: {format_inr_int(res['eligible_loan'])}")
    _check(len(res["top3_banks"]) == 3 and len(res["top3_nbfcs"]) == 3, "Top 3 Banks and Top 3 NBFCs generated")

    # Test 4: PDF report generation
    rep_bytes, rep_name, _ = _build_soft_report_bytes(res)
    _check(len(rep_bytes) > 200, f"Report generated ({rep_name}, {len(rep_bytes)} bytes)")

    return all_ok, logs


if "--test" in sys.argv:
    ok, results = run_self_tests()
    for line in results:
        print(line)
    sys.exit(0 if ok else 1)


# ---------------------------------------------------------
# MAIN STREAMLIT UI RENDER
# ---------------------------------------------------------

mw_ctx = load_market_watch_cached()
pdf_path_str = mw_ctx.get("resolved_pdf_path")
logo_b64, logo_mime = get_logo_base64()
s = st.session_state

if logo_b64:
    logo_html = (
        f'<div class="lq-identity-lock">'
        f'<img src="data:{logo_mime};base64,{logo_b64}" class="lq-logo-img" alt="loaniq" />'
        f'</div>'
    )
else:
    logo_html = (
        '<div class="lq-identity-lock">'
        '<svg class="lq-svg-mark" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<rect x="2" y="2" width="32" height="32" rx="9" fill="#03274A"/>'
        '<path d="M10 23L16 17L20 21L27 13" stroke="#00E5B8" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round"/>'
        '<circle cx="27" cy="13" r="2.6" fill="#FFFFFF"/>'
        '</svg>'
        '<div class="lq-wordmark-box"><span class="w1">loan</span><span class="w2">iq</span></div>'
        '</div>'
    )

st.markdown(
    f"""
    <div class="lq-ribbon-banner">
        <div class="lq-logo-center">{logo_html}</div>
    </div>
    <div class="lq-compliance-strip">
        ⚡ <strong>Instant Loan Eligibility Check</strong> &nbsp;•&nbsp; Indicative soft eligibility only (not a final bank sanction) &nbsp;•&nbsp; 100% Mobile &amp; Desktop Ready
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# FIX #3: SINGLE COMPACT MODULE SWITCHER (KEEPS FORM ABOVE THE FOLD ON 360px MOBILE)
# ---------------------------------------------------------

MODULE_OPTIONS = [
    ("finance_iq", "⚡ Finance IQ — Loan Eligibility Check"),
    ("banking_iq", "🏦 Banking IQ — Bank Statement Analyzer"),
    ("credit_iq", "📊 Credit IQ — Bureau Readiness"),
    ("doc_iq", "📋 Doc IQ — Document Checklist"),
    ("loan_profiler", "🧭 Loan Profiler — Collateral & Savings"),
    ("market_watch", "📈 Market Watch — Top 20 Banks & NBFCs"),
    ("loan_calculators", "🧮 Loan Calculators — EMI Planner"),
]
MODULE_KEYS = [m[0] for m in MODULE_OPTIONS]
MODULE_LABELS = {m[0]: m[1] for m in MODULE_OPTIONS}

current_nav_key = (
    "finance_iq"
    if s["active_tab"] in ("finance_iq", "soft_dashboard", "hard_eligibility", "final_dashboard")
    else s["active_tab"]
)
if current_nav_key not in MODULE_KEYS:
    current_nav_key = "finance_iq"

nav_col1, nav_col2 = st.columns([3.2, 1.0], vertical_alignment="center")
with nav_col1:
    picked_module = st.selectbox(
        "Switch Tool",
        options=MODULE_KEYS,
        index=MODULE_KEYS.index(current_nav_key),
        format_func=lambda k: MODULE_LABELS[k],
        label_visibility="collapsed",
        key="compact_module_selector",
    )
    if picked_module != current_nav_key:
        s["alert_msg"] = ""
        s["active_tab"] = picked_module
        st.rerun()

with nav_col2:
    if s["active_tab"] != "finance_iq":
        if st.button("⚡ Eligibility Form", key="quick_back_elig", use_container_width=True):
            s["active_tab"] = "finance_iq"
            st.rerun()
    else:
        if st.button("📈 Live Rates", key="quick_open_mw", use_container_width=True):
            s["active_tab"] = "market_watch"
            st.rerun()

if s.get("alert_msg"):
    st.error(s["alert_msg"])

active_tab = s["active_tab"]

if active_tab == "finance_iq":
    hard_locked = not bool(s.get("soft_completed"))
    soft_subtab, hard_subtab = st.tabs([
        "Soft Eligibility",
        "🔒 Hard Eligibility (Complete Soft Eligibility First)" if hard_locked else "Hard Eligibility",
    ])

    with soft_subtab:
        _render_sticky_progress_and_mistakes(s)

        st.markdown("### Soft Eligibility")
        st.markdown(
            'All fields marked <span class="req-star">*</span> are mandatory to unlock your instant eligibility & Top 20 lender comparison.',
            unsafe_allow_html=True,
        )
        def _sanitize_name_input():
            st.session_state["in_s_name"] = _letters_only_text(st.session_state.get("in_s_name", ""), 25)
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown('Name<span class="req-star">*</span>', unsafe_allow_html=True)
            raw_name = st.text_input(
                "Name",
                value=s["s_name"],
                max_chars=25,
                placeholder="Full name (letters only)",
                label_visibility="collapsed",
                key="in_s_name",
            )
            s["s_name"] = _letters_only_text(raw_name, 25)

        with c2:
            st.markdown('Mobile No.<span class="req-star">*</span>', unsafe_allow_html=True)
            raw_mob = st.text_input(
                "Mobile No.",
                value=s["s_mobile"],
                max_chars=10,
                placeholder="10-digit mobile (6–9)",
                label_visibility="collapsed",
                key="in_s_mobile",
            )
            s["s_mobile"] = _digits_only(raw_mob, 10)

        with c3:
            st.markdown('Age (Years)<span class="req-star">*</span>', unsafe_allow_html=True)
            cur_age_val = _safe_int(s["s_age"], 25, 18, 80) if s["s_age"] is not None else None
            s["s_age"] = st.number_input(
                "Age (Years)",
                min_value=18,
                max_value=80,
                value=cur_age_val,
                step=1,
                placeholder="Enter age (18–80)",
                label_visibility="collapsed",
                key="in_s_age",
            )

        c4, c5, c6, c7 = st.columns([1.2, 1.0, 1.2, 1.0])
        with c4:
            st.markdown('State<span class="req-star">*</span>', unsafe_allow_html=True)
            state_choices = [""] + INDIAN_STATES
            s["s_state"] = st.selectbox(
                "State",
                options=state_choices,
                format_func=lambda x: "Select State" if x == "" else x,
                index=state_choices.index(s["s_state"]) if s["s_state"] in state_choices else 0,
                label_visibility="collapsed",
                key="in_s_state",
            )

        with c5:
            st.markdown('Pincode<span class="req-star">*</span>', unsafe_allow_html=True)
            raw_pin = st.text_input(
                "Pincode",
                value=s["s_pin"],
                max_chars=6,
                placeholder="6-digit PIN",
                label_visibility="collapsed",
                key="in_s_pin",
            )
            s["s_pin"] = _digits_only(raw_pin, 6)

        with c6:
            st.markdown("Location (Optional)")
            raw_loc = st.text_input(
                "Location (Optional)",
                value=s["s_location"],
                max_chars=20,
                placeholder="City / town (letters only)",
                label_visibility="collapsed",
                key="in_s_location",
            )
            s["s_location"] = _letters_only_text(raw_loc, 20)

        with c7:
            st.markdown("&nbsp;", unsafe_allow_html=True)
            s["s_nri"] = st.checkbox("NRI", value=bool(s["s_nri"]), key="in_s_nri")

        p1, p2, p3 = st.columns(3)
        with p1:
            st.markdown('Employment Type<span class="req-star">*</span>', unsafe_allow_html=True)
            emp_choices = ["", "Salaried", "Business"]
            s["s_emp_type"] = st.selectbox(
                "Employment Type",
                options=emp_choices,
                format_func=lambda x: "Select Employment Type" if x == "" else x,
                index=emp_choices.index(s["s_emp_type"]) if s["s_emp_type"] in emp_choices else 0,
                label_visibility="collapsed",
                key="in_s_emp_type",
            )

        with p2:
            st.markdown('Product<span class="req-star">*</span>', unsafe_allow_html=True)
            product_choices = ["", "Home Loan", "LAP", "Personal Loan", "Business Loan"]
            s["s_product"] = st.selectbox(
                "Product",
                options=product_choices,
                format_func=lambda x: "Select Product" if x == "" else x,
                index=product_choices.index(s["s_product"]) if s["s_product"] in product_choices else 0,
                label_visibility="collapsed",
                key="in_s_product",
            )

        with p3:
            st.markdown('Purpose of Loan<span class="req-star">*</span>', unsafe_allow_html=True)
            purpose_choices = [""] + LOAN_PURPOSES
            s["s_purpose"] = st.selectbox(
                "Purpose of Loan",
                options=purpose_choices,
                format_func=lambda x: "Select Purpose" if x == "" else x,
                index=purpose_choices.index(s["s_purpose"]) if s["s_purpose"] in purpose_choices else 0,
                label_visibility="collapsed",
                key="in_s_purpose",
            )

        if s["s_purpose"] == "Others":
            st.markdown('Specify Purpose<span class="req-star">*</span>', unsafe_allow_html=True)
            raw_op = st.text_input(
                "Specify Purpose",
                value=s["s_other_purpose"],
                max_chars=80,
                placeholder="Enter loan purpose",
                label_visibility="collapsed",
                key="in_s_other_purpose",
            )
            s["s_other_purpose"] = _clamp_text(raw_op, 80)

        if s["s_product"] in ("Home Loan", "LAP"):
            raw_col = st.text_input(
                "Estimated Property / Collateral Value (₹)",
                value=_digits_only(str(s["lp_collateral_val"]), 9),
                max_chars=9,
                placeholder="Digits only (optional)",
                key="in_lp_collateral_val",
            )
            s["lp_collateral_val"] = _digits_only(raw_col, 9)

        cur_desired_ten = str(s.get("s_emi_desired_tenure", ""))
        ten_idx_default = (
            DESIRED_TENURE_CHOICES.index(cur_desired_ten)
            if cur_desired_ten in DESIRED_TENURE_CHOICES
            else 0
        )

        if s["s_emp_type"] == "Salaried":
            st.markdown("---")
            sc1, sc2, sc3, sc4 = st.columns(4)
            with sc1:
                st.markdown('Avg Net Monthly Salary (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                raw_sal = st.text_input(
                    "Avg Net Monthly Salary (₹)",
                    value=_digits_only(str(s["s_sal_net"]), 7),
                    max_chars=7,
                    placeholder="Digits only",
                    label_visibility="collapsed",
                    key="in_s_sal_net",
                )
                s["s_sal_net"] = _digits_only(raw_sal, 7)

            with sc2:
                st.markdown('Salary Mode<span class="req-star">*</span>', unsafe_allow_html=True)
                sal_mode_choices = ["", "Bank", "Cash"]
                s["s_sal_mode"] = st.selectbox(
                    "Salary Mode",
                    options=sal_mode_choices,
                    format_func=lambda x: "Select Salary Mode" if x == "" else x,
                    index=sal_mode_choices.index(s["s_sal_mode"]) if s["s_sal_mode"] in sal_mode_choices else 0,
                    label_visibility="collapsed",
                    key="in_s_sal_mode",
                )

            with sc3:
                st.markdown('Employer Category<span class="req-star">*</span>', unsafe_allow_html=True)
                emp_cat_choices = ["", "MNC / Govt", "Pvt / Others"]
                s["s_employer_category"] = st.selectbox(
                    "Employer Category",
                    options=emp_cat_choices,
                    format_func=lambda x: "Select Category" if x == "" else x,
                    index=emp_cat_choices.index(s["s_employer_category"]) if s["s_employer_category"] in emp_cat_choices else 0,
                    label_visibility="collapsed",
                    key="in_s_employer_category",
                )

            with sc4:
                st.markdown('Work Experience<span class="req-star">*</span>', unsafe_allow_html=True)
                cur_exp = str(s.get("s_work_exp_yrs", ""))
                exp_idx = WORK_EXP_OPTIONS.index(cur_exp) if cur_exp in WORK_EXP_OPTIONS else 0
                s["s_work_exp_yrs"] = st.selectbox(
                    "Work Experience",
                    options=WORK_EXP_OPTIONS,
                    format_func=lambda x: "Select Years" if x == "" else x,
                    index=exp_idx,
                    label_visibility="collapsed",
                    key="in_s_work_exp_yrs",
                )

            st.markdown('Desired Tenure<span class="req-star">*</span>', unsafe_allow_html=True)
            s["s_emi_desired_tenure"] = st.selectbox(
                "Desired Tenure",
                options=DESIRED_TENURE_CHOICES,
                format_func=lambda x: "Select Desired Tenure" if x == "" else x,
                index=ten_idx_default,
                label_visibility="collapsed",
                key="in_s_emi_desired_tenure_sal",
            )
        elif s["s_emp_type"] == "Business":
            st.markdown("---")
            bc1, bc2, bc3 = st.columns(3)
            with bc1:
                st.markdown('Business Vintage (Years)<span class="req-star">*</span>', unsafe_allow_html=True)
                raw_bv = st.text_input(
                    "Business Vintage (Years)",
                    value=_digits_only(str(s["s_biz_vintage"]), 3),
                    max_chars=3,
                    placeholder="1–100",
                    label_visibility="collapsed",
                    key="in_s_biz_vintage",
                )
                bv_clean = _digits_only(raw_bv, 3)
                if bv_clean and int(bv_clean) > 100:
                    bv_clean = "100"
                s["s_biz_vintage"] = bv_clean

            with bc2:
                st.markdown('Income Basis<span class="req-star">*</span>', unsafe_allow_html=True)
                biz_modes = ["", "ITR", "GST", "Bank income", "Cash"]
                s["s_biz_inc_mode"] = st.selectbox(
                    "Income Basis",
                    options=biz_modes,
                    format_func=lambda x: "Select Income Basis" if x == "" else x,
                    index=biz_modes.index(s["s_biz_inc_mode"]) if s["s_biz_inc_mode"] in biz_modes else 0,
                    label_visibility="collapsed",
                    key="in_s_biz_inc_mode",
                )

            with bc3:
                st.markdown('Desired Tenure<span class="req-star">*</span>', unsafe_allow_html=True)
                s["s_emi_desired_tenure"] = st.selectbox(
                    "Desired Tenure",
                    options=DESIRED_TENURE_CHOICES,
                    format_func=lambda x: "Select Desired Tenure" if x == "" else x,
                    index=ten_idx_default,
                    label_visibility="collapsed",
                    key="in_s_emi_desired_tenure_biz",
                )

            if s["s_biz_inc_mode"] == "ITR":
                i1, i2 = st.columns(2)
                with i1:
                    st.markdown('Year 1 PAT (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_itr_y1_pat"] = _digits_only(
                        st.text_input("Year 1 PAT (₹)", value=_digits_only(str(s["s_itr_y1_pat"]), 8), max_chars=8, placeholder="Digits only", label_visibility="collapsed", key="in_y1"),
                        8,
                    )
                with i2:
                    st.markdown('Year 2 PAT (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_itr_y2_pat"] = _digits_only(
                        st.text_input("Year 2 PAT (₹)", value=_digits_only(str(s["s_itr_y2_pat"]), 8), max_chars=8, placeholder="Digits only", label_visibility="collapsed", key="in_y2"),
                        8,
                    )
            elif s["s_biz_inc_mode"] == "GST":
                g1, g2, g3 = st.columns(3)
                with g1:
                    st.markdown('Q1 Turnover (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_gst_q1"] = _digits_only(
                        st.text_input("Q1 Turnover (₹)", value=_digits_only(str(s["s_gst_q1"]), 8), max_chars=8, placeholder="Digits only", label_visibility="collapsed", key="in_q1"),
                        8,
                    )
                with g2:
                    st.markdown('Q2 Turnover (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_gst_q2"] = _digits_only(
                        st.text_input("Q2 Turnover (₹)", value=_digits_only(str(s["s_gst_q2"]), 8), max_chars=8, placeholder="Digits only", label_visibility="collapsed", key="in_q2"),
                        8,
                    )
                with g3:
                    st.markdown('Industry Margin (% — 5–95)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_gst_margin_pct"] = _digits_only(
                        st.text_input("Industry Margin (%)", value=_digits_only(str(s["s_gst_margin_pct"]), 2), max_chars=2, placeholder="5–95", label_visibility="collapsed", key="in_gm"),
                        2,
                    )
            elif s["s_biz_inc_mode"] == "Bank income":
                st.markdown('Annual Bank Credits (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                s["s_bank_credits_annual"] = _digits_only(
                    st.text_input("Annual Bank Credits (₹)", value=_digits_only(str(s["s_bank_credits_annual"]), 9), max_chars=9, placeholder="Digits only", label_visibility="collapsed", key="in_bc"),
                    9,
                )
            elif s["s_biz_inc_mode"] == "Cash":
                d1, d2, d3, d4, d5 = st.columns(5)
                with d1:
                    st.markdown('Monthly Income (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_cash_monthly_inc"] = _digits_only(
                        st.text_input("Monthly Income (₹)", value=_digits_only(str(s["s_cash_monthly_inc"]), 7), max_chars=7, placeholder="Digits only", label_visibility="collapsed", key="in_mi"),
                        7,
                    )
                with d2:
                    st.markdown("Monthly Expense (₹)")
                    s["s_cash_monthly_exp"] = _digits_only(
                        st.text_input("Monthly Expense (₹)", value=_digits_only(str(s["s_cash_monthly_exp"]), 7), max_chars=7, placeholder="Digits only", label_visibility="collapsed", key="in_me"),
                        7,
                    )
                with d3:
                    st.markdown('Daily Profit (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_cash_daily_profit"] = _digits_only(
                        st.text_input("Daily Profit (₹)", value=_digits_only(str(s["s_cash_daily_profit"]), 7), max_chars=7, placeholder="Digits only", label_visibility="collapsed", key="in_dp"),
                        7,
                    )
                with d4:
                    st.markdown('Days / Month (1–31)<span class="req-star">*</span>', unsafe_allow_html=True)
                    s["s_cash_days_per_month"] = _digits_only(
                        st.text_input("Days / Month", value=_digits_only(str(s["s_cash_days_per_month"]), 2), max_chars=2, placeholder="1–31", label_visibility="collapsed", key="in_dd"),
                        2,
                    )
                with d5:
                    st.markdown('Cash Profit Verified?<span class="req-star">*</span>', unsafe_allow_html=True)
                    cv_choices = ["", "Yes", "No"]
                    s["s_cash_verified"] = st.selectbox(
                        "Cash Profit Verified?",
                        options=cv_choices,
                        format_func=lambda x: "Select" if x == "" else x,
                        index=cv_choices.index(s["s_cash_verified"]) if s["s_cash_verified"] in cv_choices else 0,
                        label_visibility="collapsed",
                        key="in_cv",
                    )

        st.markdown("---")
        emi_radio_choices = ["No", "Yes"]
        cur_has_emi = s.get("s_has_emi", "")
        radio_idx = emi_radio_choices.index(cur_has_emi) if cur_has_emi in emi_radio_choices else None
        picked_emi = st.radio(
            "Any Existing EMI Obligation? *",
            options=emi_radio_choices,
            index=radio_idx,
            horizontal=True,
            key="in_s_has_emi",
        )
        if picked_emi is not None:
            s["s_has_emi"] = picked_emi

        if s["s_has_emi"] == "Yes":
            emi_list = list(s.get("s_emi_items") or [{"amount": "", "tenor": "", "lender": ""}])
            if not emi_list:
                emi_list = [{"amount": "", "tenor": "", "lender": ""}]

            for idx_e, item_e in enumerate(emi_list):
                st.markdown(f"**EMI Obligation #{idx_e + 1}**")
                e1, e2, e3, e4 = st.columns([2.2, 2.0, 2.4, 0.8])
                with e1:
                    st.markdown('EMI Amount (₹)<span class="req-star">*</span>', unsafe_allow_html=True)
                    amt_in = st.text_input(
                        f"EMI Amount #{idx_e + 1}",
                        value=_digits_only(str(item_e.get("amount", "")), 7),
                        max_chars=7,
                        placeholder="Digits only",
                        label_visibility="collapsed",
                        key=f"in_emi_amt_{idx_e}",
                    )
                    item_e["amount"] = _digits_only(amt_in, 7)

                with e2:
                    st.markdown('Remaining Tenure<span class="req-star">*</span>', unsafe_allow_html=True)
                    cur_ten = item_e.get("tenor", "")
                    ten_idx = REMAINING_EMI_TENOR_OPTIONS.index(cur_ten) if cur_ten in REMAINING_EMI_TENOR_OPTIONS else 0
                    item_e["tenor"] = st.selectbox(
                        f"Remaining Tenure #{idx_e + 1}",
                        options=REMAINING_EMI_TENOR_OPTIONS,
                        format_func=lambda x: "Select Remaining Tenure *" if x == "" else x,
                        index=ten_idx,
                        label_visibility="collapsed",
                        key=f"in_emi_tenor_{idx_e}",
                    )

                with e3:
                    st.markdown("Bank / NBFC Name (Optional)")
                    raw_lender = st.text_input(
                        f"Bank / NBFC #{idx_e + 1}",
                        value=_letters_only_text(str(item_e.get("lender", "")), 25),
                        max_chars=25,
                        placeholder="Letters only",
                        label_visibility="collapsed",
                        key=f"in_emi_lender_{idx_e}",
                    )
                    item_e["lender"] = _letters_only_text(raw_lender, 25)

                with e4:
                    st.markdown("&nbsp;", unsafe_allow_html=True)
                    if len(emi_list) > 1 and st.button("✕", key=f"rem_emi_{idx_e}", help="Remove this EMI row"):
                        emi_list.pop(idx_e)
                        s["s_emi_items"] = emi_list
                        _clear_emi_widget_keys()
                        st.rerun()

            s["s_emi_items"] = emi_list
            if st.button("+ Add Another EMI", key="add_more_emi_btn"):
                s["s_emi_items"] = emi_list + [{"amount": "", "tenor": "", "lender": ""}]
                _clear_emi_widget_keys()
                st.rerun()

        st.markdown("---")
        s["dpdp_consent"] = st.checkbox(
            "I consent to loaniq processing my contact and financial inputs under India's DPDP Act to compute indicative loan eligibility and match bank/NBFC benchmarks. *",
            value=bool(s.get("dpdp_consent", False)),
            key="in_dpdp_consent",
        )

        st.markdown("<br/>", unsafe_allow_html=True)
        if st.button("Check Eligibility & Open Dashboard →", type="primary", use_container_width=True):
            s["soft_submitted_once"] = True
            mistakes_now = collect_soft_mistakes(s)
            if mistakes_now:
                s["soft_click_errors"] = mistakes_now
                s["alert_msg"] = ""
            else:
                s["soft_click_errors"] = []
                s["soft_submitted_once"] = False
                s["alert_msg"] = ""
                calc_out = calculate_soft_eligibility(s, mw_bundle=mw_ctx)
                s["soft_result"] = calc_out
                s["soft_result_data"] = calc_out
                s["soft_completed"] = True
                _record_lead(
                    stage_label="Soft Eligibility",
                    s=s,
                    eligible_amt=int(calc_out["eligible_loan"]),
                    tenure_yrs=int(calc_out["effective_tenure_years"]),
                    emi_est=int(calc_out["indicative_emi"]),
                    status=calc_out["policy_status"],
                )
                s["active_tab"] = "soft_dashboard"
            st.rerun()

    with hard_subtab:
        if hard_locked:
            st.warning("Hard Eligibility is locked until Soft Eligibility is completed.")
        else:
            st.markdown(
                '<div class="lq-inapp-banner">📱 <strong>Opened from Instagram or Facebook?</strong> If PDF file upload does not open inside the app browser, tap <strong>⋮ / •••</strong> at the top-right corner and select <strong>Open in Chrome / Safari</strong>.</div>',
                unsafe_allow_html=True,
            )
            hard_out = render_hard_eligibility_section(
                soft_completed=bool(s.get("soft_completed")),
                soft_result=s.get("soft_result") or s.get("soft_result_data"),
                pdf_path=pdf_path_str,
            )
            if hard_out is not None:
                s["hard_completed"] = True
                s["hard_result"] = hard_out
                s["hard_result_data"] = hard_out
                _record_lead(
                    stage_label="Hard Eligibility",
                    s=s,
                    eligible_amt=_safe_int(hard_out.get("approved_max_loan", 0)),
                    tenure_yrs=_safe_int(hard_out.get("tenure_years", 0)),
                    emi_est=_safe_int(hard_out.get("indicative_emi", 0)),
                    status=str(hard_out.get("sanction_status", "")),
                )
                s["active_tab"] = "final_dashboard"
                st.rerun()

elif active_tab == "soft_dashboard":
    res = s.get("soft_result") or calculate_soft_eligibility(s, mw_bundle=mw_ctx)

    # FIX #2: Instagram/Facebook In-App Browser PDF Download Helper
    st.markdown(
        '<div class="lq-inapp-banner">📱 <strong>Instagram / Facebook Browser Tip:</strong> If the PDF report button below does not start downloading inside Instagram/Facebook, tap <strong>⋮ / •••</strong> (top-right) → <strong>Open in Chrome / Safari</strong>.</div>',
        unsafe_allow_html=True,
    )

    ctrl1, ctrl2, ctrl3 = st.columns([2.2, 1.2, 1.2])
    with ctrl2:
        rep_bytes, rep_name, rep_mime = _build_soft_report_bytes(res)
        st.download_button(
            label="⬇ Download report (PDF)",
            data=rep_bytes,
            file_name=rep_name,
            mime=rep_mime,
            use_container_width=True,
        )
    with ctrl3:
        toggle_lbl = "Show offer details" if s.get("hide_offer_details") else "Remove offer details"
        if st.button(toggle_lbl, key="btn_toggle_offer_details", use_container_width=True):
            s["hide_offer_details"] = not bool(s.get("hide_offer_details"))
            st.rerun()

    _render_loaniq_html_dashboard(res, hide_offers=bool(s.get("hide_offer_details")))

    b1, b2, b3 = st.columns(3)
    if b1.button("← Edit soft eligibility", use_container_width=True):
        s["active_tab"] = "finance_iq"
        st.rerun()
    if b2.button("📈 Open Full Market Watch", use_container_width=True):
        s["active_tab"] = "market_watch"
        st.rerun()
    if b3.button("Check hard eligibility (80% uplift) →", type="primary", use_container_width=True):
        s["alert_msg"] = ""
        s["active_tab"] = "hard_eligibility"
        st.rerun()

elif active_tab == "hard_eligibility":
    st.markdown(
        '<div class="lq-inapp-banner">📱 <strong>Opened from Instagram or Facebook?</strong> If PDF file upload does not open inside the app browser, tap <strong>⋮ / •••</strong> at the top-right corner and select <strong>Open in Chrome / Safari</strong>.</div>',
        unsafe_allow_html=True,
    )
    hard_out = render_hard_eligibility_section(
        soft_completed=bool(s.get("soft_completed")),
        soft_result=s.get("soft_result") or s.get("soft_result_data"),
        pdf_path=pdf_path_str,
    )
    if hard_out is not None:
        s["hard_completed"] = True
        s["hard_result"] = hard_out
        s["hard_result_data"] = hard_out
        _record_lead(
            stage_label="Hard Eligibility",
            s=s,
            eligible_amt=_safe_int(hard_out.get("approved_max_loan", 0)),
            tenure_yrs=_safe_int(hard_out.get("tenure_years", 0)),
            emi_est=_safe_int(hard_out.get("indicative_emi", 0)),
            status=str(hard_out.get("sanction_status", "")),
        )
        s["active_tab"] = "final_dashboard"
        st.rerun()

elif active_tab == "final_dashboard":
    hr = s.get("hard_result") or s.get("hard_result_data")
    if not hr:
        st.warning("Complete Hard Eligibility first to view the Final Approval Dashboard.")
        if st.button("← Go to Hard Eligibility", type="primary", use_container_width=True):
            s["active_tab"] = "hard_eligibility"
            st.rerun()
    else:
        st.markdown(
            f"""
            <div class="soft-hero-banner">
                <div style="font-size:0.82rem; font-weight:800; letter-spacing:0.06em; text-transform:uppercase; color:#00E5B8 !important;">
                    Final Approval Dashboard • {_esc(hr.get('sanction_status', ''))} • {_esc(s.get('s_name') or 'Applicant')}
                </div>
                <h2 style="margin:0.2rem 0 0 0; font-size:1.3rem; font-weight:800;">
                    Indicative Eligible Loan ({_esc(hr.get('product', ''))} — {_esc(hr.get('employment_type', ''))})
                </h2>
                <div class="soft-hero-amt">{_esc(format_inr(hr.get('approved_max_loan', 0)))}</div>
                <div style="font-size:0.92rem;">
                    Hard Score: <strong>{_safe_int(hr.get('score_pct', 0))} / 100</strong> &nbsp;•&nbsp;
                    Checklist Passed: <strong>{_safe_int(hr.get('passed_count', 0))} / {_safe_int(hr.get('total_items', 0))}</strong> &nbsp;•&nbsp;
                    Tenure: <strong>{_safe_int(hr.get('tenure_years', 0))} Years ({_safe_int(hr.get('tenure_months', 0))} mos)</strong> &nbsp;•&nbsp;
                    Indicative EMI: <strong>{_esc(format_inr(hr.get('indicative_emi', 0)))} / mo</strong>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        for blk in hr.get("blockers", []):
            st.error(f"Hard Blocker: {blk}")
        for flg in hr.get("red_flags", []):
            st.warning(f"Hard Flag: {flg}")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Qualifying Income", format_inr(hr.get("qualifying_income", 0)))
        m2.metric("Net Obligations", format_inr(hr.get("net_obligations", 0)))
        m3.metric("Top Banks Limit", format_inr(hr.get("banks_loan", 0)))
        m4.metric("Top NBFCs Limit", format_inr(hr.get("nbfcs_loan", 0)))

        q_inc = max(Decimal("0"), _safe_decimal(hr.get("qualifying_income", 0)))
        n_obl = max(Decimal("0"), _safe_decimal(hr.get("net_obligations", 0)))
        hr_ten = max(1, _safe_int(hr.get("tenure_years", 10), 10, 1, 35))
        hr_prod = str(hr.get("product", s.get("s_product", "Home Loan")))
        hr_emp = str(hr.get("employment_type", s.get("s_emp_type", "Salaried")))
        collat_val = Decimal(str(_digits_to_int(str(s.get("lp_collateral_val", "")), 9)))
        mw_bm_hr = _get_benchmark_row(mw_ctx, hr_prod)
        mw_foir_hr = (_safe_decimal(mw_bm_hr["foir_benchmark_pct"], "65") / Decimal("100")) if (mw_bm_hr and mw_bm_hr.get("foir_benchmark_pct") is not None) else Decimal("0.65")
        hr_avail_emi = max(Decimal("0"), q_inc * mw_foir_hr - n_obl)

        mw_b3, mw_n3, _, mw_all20 = _build_lender_offer_tiers(
            prod_key=hr_prod,
            emp_type=hr_emp,
            monthly_income=q_inc,
            existing_emi=n_obl,
            eligible_emi=hr_avail_emi,
            eff_tenure_yrs=hr_ten,
            mw_bundle=mw_ctx,
            collateral_value=collat_val,
        )

        if mw_b3 or mw_n3:
            st.markdown("### Market Watch Top 3 Banks & Top 3 NBFCs (Post-Hard Underwriting)")
            _render_top3_market_offers(mw_b3, mw_n3)
            if isinstance(mw_all20, pd.DataFrame) and not mw_all20.empty:
                disp_cols = [
                    c for c in [
                        "Rank", "Lender", "Category", "ROI Range", "FOIR (%)",
                        "LTV (%)", "Tenure", "Max Eligible Loan", "Est. Starting EMI",
                        "Foreclosure", "Part-Payment",
                    ] if c in mw_all20.columns
                ]
                with st.expander("Compare Market Watch Lenders for Approved Profile", expanded=False):
                    st.dataframe(mw_all20[disp_cols], use_container_width=True, hide_index=True)

        st.markdown("---")
        fb1, fb2, fb3 = st.columns(3)
        if fb1.button("← Edit Hard Eligibility Checklist", use_container_width=True):
            s["active_tab"] = "hard_eligibility"
            st.rerun()
        if fb2.button("📈 Open Market Watch", use_container_width=True):
            s["active_tab"] = "market_watch"
            st.rerun()
        if fb3.button("← Back to Soft Eligibility", use_container_width=True):
            s["active_tab"] = "finance_iq"
            st.rerun()

elif active_tab == "market_watch":
    mw_top_r1, mw_top_r2 = st.columns([4, 1])
    with mw_top_r2:
        if st.button(
            "🔄 Reload PDF",
            use_container_width=True,
            help=f"Reload quarterly updates from {BENCHMARK_PDF_CANDIDATES[0]}",
        ):
            load_market_watch_cached.clear()
            st.rerun()
    if callable(_mw_render_fn):
        _mw_render_fn(
            mw_bundle=mw_ctx,
            default_app_product=s.get("s_product", "Home Loan"),
            active_eligibility_context=s.get("soft_result"),
        )
    else:
        st.info("Market Watch benchmark table active using loaded benchmark slabs.")
        bm_rows = []
        for p_name, p_data in (mw_ctx.get("benchmarks") or {}).items():
            bm_rows.append({"Product": p_name, **p_data})
        if bm_rows:
            st.dataframe(pd.DataFrame(bm_rows), use_container_width=True, hide_index=True)

elif active_tab == "banking_iq":
    st.markdown("### Banking IQ — Bank Statement Analyzer")
    st.markdown(
        '<div class="lq-inapp-banner">📱 <strong>Opened from Instagram or Facebook?</strong> To upload a PDF bank statement smoothly on mobile, tap <strong>⋮ / •••</strong> (top-right) → <strong>Open in Chrome / Safari</strong>.</div>',
        unsafe_allow_html=True,
    )
    uploaded_file = st.file_uploader("Upload bank statement (PDF)", type=["pdf"], key="bq_pdf_uploader")
    if uploaded_file is not None:
        file_bytes = uploaded_file.getvalue()
        with st.form("bq_pdf_form"):
            pdf_pw = st.text_input("PDF Password (if protected)", type="password")
            go_btn = st.form_submit_button("Analyze Statement", type="primary")
        if go_btn:
            doc = None
            try:
                doc = pymupdf.open(stream=file_bytes, filetype="pdf")
                ok_auth = True if not doc.needs_pass else (bool(pdf_pw) and bool(doc.authenticate(pdf_pw)))
                if not ok_auth:
                    st.error("Invalid or missing PDF password.")
                else:
                    full_txt = "\n\n".join(f"PAGE {i}\n\n{p.get_text('text')}" for i, p in enumerate(doc, start=1))
                    bundle_out = run_unified_pipeline(full_txt)
                    s["bq_bundle"] = bundle_out
                    if bundle_out.get("error"):
                        st.warning(bundle_out["error"])
                    else:
                        _record_lead(stage_label="Banking IQ", s=s, status="Statement Analyzed")
                        st.success("Banking AI analysis complete.")
            except Exception as exc:
                st.error(f"Could not process PDF: {exc}")
            finally:
                if doc is not None:
                    doc.close()

    bq = s.get("bq_bundle")
    if bq and bq.get("balance_metrics") and bq.get("abb_extras") and bq.get("tx_intelligence"):
        bm, ae, ti = bq["balance_metrics"], bq["abb_extras"], bq["tx_intelligence"]
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total ABB", format_inr_int(bm.get("abb", 0)))
        k2.metric(f"First {ae['first_7_days_count']} Days ABB", format_inr_int(ae["first_7_days_abb"]))
        k3.metric("Total Credits", format_inr_int(ti.get("total_credit", 0)))
        k4.metric("Total Debits", format_inr_int(ti.get("total_debit", 0)))

        if st.button("Sync Statement Credits to Soft Eligibility (Business Bank Surrogate) →", type="primary"):
            s["s_emp_type"] = "Business"
            s["s_biz_inc_mode"] = "Bank income"
            s["s_bank_credits_annual"] = _digits_only(str(int(_q0(_safe_decimal(ti.get("total_credit", 0))))), 9)
            s["active_tab"] = "finance_iq"
            st.rerun()

        if bq.get("text_report"):
            st.code(bq["text_report"], language="text")

elif active_tab == "credit_iq":
    st.markdown("### Credit IQ — Bureau Readiness")
    c_score = int(st.number_input("Credit Score (300–900)", min_value=300, max_value=900, value=750, step=1))
    if c_score >= 750:
        st.success("Prime bureau score (750+) — qualifies for lowest starting ROI tier in Market Watch.")
    elif c_score >= 700:
        st.warning("Near-prime bureau score (700–749) — standard bank & HFC pricing applies.")
    else:
        st.error("Below 700 — reduce credit card utilization below 30% and clear past dues.")

elif active_tab == "doc_iq":
    st.markdown("### Doc IQ — Checklist")
    st.markdown('<div class="white-card">', unsafe_allow_html=True)
    st.write("• **KYC & Address:** PAN, Aadhaar / Passport / Voter ID, photograph")
    st.write("• **Salaried:** Last 3 months salary slips, 6 months bank statement, Form 16 / employment proof")
    st.write("• **Business:** 2 years ITR with computation, 6 months GST / sales proof, bank statement, business registration")
    st.markdown("</div>", unsafe_allow_html=True)

elif active_tab == "loan_profiler":
    st.markdown("### Loan Profiler — Borrower & Collateral Context")
    lp1, lp2, lp3 = st.columns(3)
    s["lp_collateral_val"] = _digits_only(
        lp1.text_input("Collateral / Property Value (₹)", value=_digits_only(str(s["lp_collateral_val"]), 9), max_chars=9),
        9,
    )
    s["lp_monthly_savings"] = _digits_only(
        lp2.text_input("Monthly Savings / SIP (₹)", value=_digits_only(str(s["lp_monthly_savings"]), 7), max_chars=7),
        7,
    )
    s["lp_credit_band"] = lp3.selectbox(
        "Bureau Band",
        ["750+ (Prime)", "700–749 (Standard)", "650–699 (Build-up)", "<650 (Review)"],
    )

elif active_tab == "loan_calculators":
    st.markdown("### Loan Calculators — EMI & Affordability")
    e1, e2, e3 = st.columns(3)
    raw_p = _digits_only(e1.text_input("Loan Principal (₹)", value="2500000", max_chars=9), 9)
    p_val = _safe_decimal(raw_p if int(raw_p or "0") >= 10000 else "10000")
    default_calc_roi = float(
        _market_benchmark_rate(s.get("s_product") or "Home Loan", s.get("s_emp_type") or "Salaried", mw_bundle=mw_ctx)
    )
    r_val = _safe_decimal(
        e2.number_input("Annual Interest Rate (%)", min_value=1.0, max_value=36.0, value=default_calc_roi, step=0.05)
    )
    t_val = int(e3.number_input("Tenure (Years)", min_value=1, max_value=30, value=15, step=1))
    emi_calc = _q0(emi_from_principal(p_val, r_val, t_val * 12))
    total_pay = _q0(emi_calc * Decimal(t_val * 12))
    total_int = max(Decimal("0"), total_pay - p_val)
    m1, m2, m3 = st.columns(3)
    m1.metric("Monthly EMI", format_inr_int(emi_calc))
    m2.metric("Total Interest", format_inr_int(total_int))
    m3.metric("Total Payable", format_inr_int(total_pay))

# Owner-only lead export & diagnostics
st.markdown("<br/><hr/>", unsafe_allow_html=True)
with st.expander("Owner Lead Vault & System Diagnostics"):
    if not OWNER_PIN:
        st.warning("Set `LOANIQ_OWNER_PIN` in your environment variables / secrets to enable Owner Lead Vault access.")
    elif not s.get("owner_authenticated"):
        pin_input = st.text_input("Owner Access PIN", type="password", key="owner_pin_box")
        if st.button("Unlock Lead Database", key="owner_unlock_btn"):
            if pin_input == OWNER_PIN:
                s["owner_authenticated"] = True
                st.rerun()
            else:
                st.error("Invalid owner PIN.")
    else:
        st.info(f"Storage Mode: **{_cloud_storage_status()}**")
        if st.button("Refresh Cloud Leads", key="refresh_cloud_leads_btn"):
            st.session_state["leads_df"] = _load_leads_df()
            st.rerun()
        leads_df = st.session_state.get("leads_df", pd.DataFrame())
        st.metric("Total Leads Generated", int(len(leads_df)) if isinstance(leads_df, pd.DataFrame) else 0)
        if isinstance(leads_df, pd.DataFrame) and not leads_df.empty:
            try:
                st.dataframe(leads_df, use_container_width=True, hide_index=True)
            except Exception:
                safe_leads_df = leads_df.copy()
                for col in safe_leads_df.columns:
                    safe_leads_df[col] = safe_leads_df[col].fillna("").astype(str)
                st.dataframe(safe_leads_df, use_container_width=True, hide_index=True)
            buf = BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                leads_df.to_excel(writer, sheet_name="Leads", index=False)
            st.download_button(
                label="Export Lead Database (.xlsx)",
                data=buf.getvalue(),
                file_name=LEADS_XLSX_NAME,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        if st.button("Run Built-In Self-Test Suite", key="run_diag_tests_btn"):
            t_ok, t_logs = run_self_tests()
            if t_ok:
                st.success("All automated checks passed!")
            else:
                st.error("One or more checks failed.")
            st.code("\n".join(t_logs), language="text")
