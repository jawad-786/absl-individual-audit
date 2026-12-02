# ==============================================================================
# ABSLI GROUP FUND FACTSHEET AUDIT ENGINE (PRODUCTION VERSION)
# Strict 11 Active Group Schemes | Dynamic Monthly File/Sheet Support
# ==============================================================================
import io
import re
import openpyxl
import pandas as pd
import pypdf
import streamlit as st

# ==============================================================================
# BLOCK 1: PAGE CONFIG & EXECUTIVE UI THEME
# ==============================================================================
st.set_page_config(
    page_title="ABSLI Group Factsheet Audit Engine",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.4rem;
            padding-bottom: 2rem;
        }
        .hero-banner {
            background: linear-gradient(135deg, #c4122f 0%, #7d091d 100%);
            padding: 22px 28px;
            border-radius: 12px;
            color: #ffffff;
            margin-bottom: 18px;
            box-shadow: 0 6px 18px rgba(196, 18, 47, 0.22);
            border: 1px solid rgba(255, 255, 255, 0.14);
        }
        .hero-banner h1 {
            margin: 0;
            font-size: 25px;
            font-weight: 800;
            letter-spacing: 0.2px;
            color: #ffffff;
        }
        .hero-banner p {
            margin: 6px 0 0 0;
            font-size: 13.5px;
            opacity: 0.92;
            color: #fdecee;
        }
        .kpi-card {
            background: rgba(128, 128, 128, 0.06);
            border: 1px solid rgba(128, 128, 128, 0.2);
            border-top: 3px solid #c4122f;
            border-radius: 10px;
            padding: 12px 14px;
            text-align: center;
            margin-bottom: 8px;
        }
        .kpi-label {
            font-size: 11.5px;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            opacity: 0.78;
            margin-bottom: 4px;
        }
        .kpi-value {
            font-size: 20px;
            font-weight: 800;
        }
        .kpi-sub {
            font-size: 11px;
            opacity: 0.72;
            margin-top: 2px;
        }
        .scheme-strip {
            background: rgba(196, 18, 47, 0.07);
            border: 1px solid rgba(196, 18, 47, 0.28);
            border-left: 5px solid #c4122f;
            border-radius: 10px;
            padding: 14px 18px;
            margin: 10px 0 16px 0;
        }
        .scheme-strip-title {
            font-size: 17px;
            font-weight: 800;
            margin-bottom: 6px;
        }
        .scheme-strip-meta {
            font-size: 13px;
            opacity: 0.9;
            display: flex;
            flex-wrap: wrap;
            gap: 18px;
        }
        div[data-testid="stButton"] button {
            height: 42px;
            font-weight: 700;
            border-radius: 8px;
        }
        .nav-btn-wrap {
            padding-top: 26px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="hero-banner">
        <h1>🛡️ ABSLI Group Fund Factsheet Audit Engine</h1>
        <p>Automated Monthly Reconciliation across 11 Active Group Schemes — NAV, AUM & Pie-Chart Breakup, 3-Way MMI, Holdings, Asset Allocation, Ratings, Sectors, Duration & Returns</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# BLOCK 2: STRICT 11 ACTIVE GROUP SCHEMES DIRECTORY
# ==============================================================================
APPROVED_GROUP_SCHEMES = [
    {
        "order": 1,
        "code": "GR-PROTECTOR",
        "name": "Group Secure Fund",
        "sfin": "ULGF00212/06/01BSLGSECURE109",
        "perf_names": ["SECURE FUND", "GROUP SECURE FUND"],
    },
    {
        "order": 2,
        "code": "GR-STABLE",
        "name": "Group Stable Fund",
        "sfin": "ULGF00312/06/01BSLGSTABLE109",
        "perf_names": ["STABLE FUND", "GROUP STABLE FUND"],
    },
    {
        "order": 3,
        "code": "GR-GROWTH",
        "name": "Group Growth Fund",
        "sfin": "ULGF00112/06/01BSLGGROWTH109",
        "perf_names": ["GROWTH FUND", "GROUP GROWTH FUND"],
    },
    {
        "order": 4,
        "code": "GR-ADVANTAGE",
        "name": "Group Growth Advantage Fund",
        "sfin": "ULGF01026/11/07BSLIGGRADV109",
        "perf_names": ["GROWTH ADVANTAGE", "GROWTH ADVANTAGE FUND", "GROUP GROWTH ADVANTAGE FUND"],
    },
    {
        "order": 5,
        "code": "GR-MMFUND",
        "name": "Group Money Market Fund",
        "sfin": "ULGF00824/08/04BSLIGRMMKT109",
        "perf_names": ["MONEY MARKET FUND", "GROUP MONEY MARKET FUND"],
    },
    {
        "order": 6,
        "code": "GR-DEBTFUND",
        "name": "Group Short Term Debt Fund",
        "sfin": "ULGF01322/09/08BSLGSHTDBT109",
        "perf_names": ["SHORT TERM DEBT FUND", "GROUP SHORT TERM DEBT FUND"],
    },
    {
        "order": 7,
        "code": "GR-INC-ADV",
        "name": "Group Income Advantage Fund",
        "sfin": "ULGF01425/02/10BSLGINCADV109",
        "perf_names": ["INCOME ADVANTAGE FUND", "GROUP INCOME ADVANTAGE FUND"],
    },
    {
        "order": 8,
        "code": "GR-GILT",
        "name": "Group Gilt Fund",
        "sfin": "ULGF00630/05/03BSLIGRGILT109",
        "perf_names": ["GILT FUND", "GROUP GILT FUND"],
    },
    {
        "order": 9,
        "code": "GR-BOND",
        "name": "Group Bond Fund",
        "sfin": "ULGF00530/05/03BSLIGRBOND109",
        "perf_names": ["BOND FUND", "GROUP BOND FUND"],
    },
    {
        "order": 10,
        "code": "GR-FIF",
        "name": "Group Fixed Interest Fund",
        "sfin": "ULGF00416/07/02BSLGFIXINT109",
        "perf_names": ["FIXED INTEREST FUND", "GROUP FIXED INTEREST FUND"],
    },
    {
        "order": 11,
        "code": "GRCAPPROTECT",
        "name": "Group Capital Protection Fund",
        "sfin": "ULGF02311/07/25BSLCAPPRTC109",
        "perf_names": ["CAPITAL PROTECTION FUND", "GROUP CAPITAL PROTECTION FUND"],
    },
]

SFIN_META = {x["sfin"]: x for x in APPROVED_GROUP_SCHEMES}
CODE_META = {x["code"]: x for x in APPROVED_GROUP_SCHEMES}
APPROVED_SFINS = set(SFIN_META.keys())
PUBLISHED_PERIODS = [
    "1 month",
    "6 months",
    "1 Year",
    "2 Years",
    "3 Years",
    "4 Years",
    "5 Years",
    "Since Inception",
]


def safe_float(val):
    if val is None:
        return None
    try:
        s = str(val).replace(",", "").replace("%", "").replace("₹", "").replace("`", "").strip()
        if s in ["", "-", "nan", "None", "N/A"]:
            return None
        return float(s)
    except Exception:
        return None


def scheme_label(sfin):
    meta = SFIN_META.get(sfin)
    if not meta:
        return sfin
    return f"{meta['code']} — {meta['name']}"


def color_status_cells(val):
    if not isinstance(val, str):
        return ""
    v = val.upper().strip()
    if any(k in v for k in ["MISMATCH", "NOT IN PDF", "FAIL", "MISSING"]):
        return "background-color: #fde8e8; color: #9b1c1c; font-weight: 700;"
    if any(k in v for k in ["PASS", "MATCH"]):
        return "background-color: #def7ec; color: #03543f; font-weight: 700;"
    if any(k in v for k in ["PENDING", "WARNING"]):
        return "background-color: #fef3c7; color: #92400e; font-weight: 700;"
    return ""


def apply_status_style(df, status_cols):
    if df.empty:
        return df
    if isinstance(status_cols, str):
        status_cols = [status_cols]
    valid_cols = [c for c in status_cols if c in df.columns]
    if not valid_cols:
        return df
    styler = df.style
    if hasattr(styler, "map"):
        return styler.map(color_status_cells, subset=valid_cols)
    return styler.applymap(color_status_cells, subset=valid_cols)


def render_summary_pills(df, status_col="Audit Status"):
    if df.empty or status_col not in df.columns:
        return
    vals = df[status_col].astype(str).str.upper()
    total = len(vals)
    passed = int(vals.str.contains("PASS|MATCH").sum())
    failed = int(vals.str.contains("MISMATCH|NOT IN PDF|FAIL|MISSING").sum())
    pending = total - passed - failed
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Audited Rows", total)
    c2.metric("✅ Passed", passed)
    c3.metric("❌ Mismatches", failed)
    c4.metric("⏳ Pending", pending)


# ==============================================================================
# BLOCK 3: SIDEBAR UPLOADERS & SETTINGS
# ==============================================================================
with st.sidebar:
    st.markdown("### 📂 Monthly Audit Files")
    st.caption("File ya sheet ka naam har mahine change hone par bhi auto-detect hoga.")
    uploaded_pdf = st.file_uploader("1. Group Factsheet PDF", type=["pdf"])
    uploaded_master = st.file_uploader("2. Group Master Factsheet (.xlsx)", type=["xlsx"])
    uploaded_nav = st.file_uploader("3. NAV Workbook (NAV / Birla Nav .xlsx)", type=["xlsx"])
    uploaded_aum = st.file_uploader("4. AUM Breakup / Net Assets (.xlsx)", type=["xlsx"])
    uploaded_ytm = st.file_uploader("5. Yield & Duration Report (.xlsx)", type=["xlsx"])
    uploaded_perf = st.file_uploader("6. Group Performance Sheet (.xlsx)", type=["xlsx"])

    st.divider()
    tolerance = st.slider(
        "Tolerance Threshold (± %)",
        min_value=0.00,
        max_value=0.10,
        value=0.02,
        step=0.01,
        help="Default 0.02% rounding tolerance for percentage & unit comparisons.",
    )


# ==============================================================================
# BLOCK 4: DATA EXTRACTORS & PARSERS (CACHED)
# ==============================================================================
@st.cache_data(show_spinner=False)
def extract_pdf_data(pdf_bytes):
    schemes_pdf = {}
    perf_pages_text = []
    if not pdf_bytes:
        return schemes_pdf, ""

    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    for page_idx, page in enumerate(reader.pages):
        text = page.extract_text() or ""

        if "PERFORMANCE AT A GLANCE" in text.upper() or (
            "RETURNS" in text.upper() and "SINCE INCEPTION" in text.upper()
        ):
            perf_pages_text.append(text)

        sfins_raw = re.findall(r"ULGF\d{3}\d{2}/\d{2}/\d{2}[A-Za-z0-9]+?109", text)
        if not sfins_raw:
            continue

        valid_sfins = [s for s in set(sfins_raw) if s in APPROVED_SFINS]
        if len(valid_sfins) != 1:
            continue

        has_portfolio_markers = any(
            m in text.upper() for m in ["PORTFOLIO AS ON", "FUND SNAPSHOT", "ASSET ALLOCATION"]
        )
        if not has_portfolio_markers:
            continue

        sfin = valid_sfins[0]
        meta = SFIN_META[sfin]

        # 1. Extract Bottom Triplet: "<AUM> Cr <4-dec NAV> <2-dec Duration>" (handles '318.43Cr' without space)
        aum_val, nav_val, dur_val = None, None, None
        m_triplet = re.search(
            r"([0-9,]+\.[0-9]{2})\s*Cr\s+(\d{1,4}\.\d{4})(?:\s+(\d{1,2}\.\d{2}))?",
            text,
            re.IGNORECASE,
        )
        if m_triplet:
            aum_val = safe_float(m_triplet.group(1))
            nav_val = safe_float(m_triplet.group(2))
            if m_triplet.group(3):
                dur_val = safe_float(m_triplet.group(3))

        # Fallbacks if PDF places values inline next to labels
        if aum_val is None:
            m_aum = re.search(
                r"Asset\s+held.*?:[\s₹`]*([0-9,]+\.[0-9]{1,2})\s*Cr", text, re.IGNORECASE
            )
            if m_aum:
                aum_val = safe_float(m_aum.group(1))
        if nav_val is None:
            cands = [safe_float(x) for x in re.findall(r"\b\d{1,4}\.\d{4}\b", text)]
            cands = [x for x in cands if x is not None]
            if cands:
                nav_val = cands[-1]
        if dur_val is None:
            m_dur = re.search(
                r"Modified\s+Duration\s*[:\-]?\s*(\d{1,2}\.\d{1,2})", text, re.IGNORECASE
            )
            if m_dur:
                dur_val = safe_float(m_dur.group(1))

        # 2. Extract All 3 MMI Checkpoints from PDF
        # (a) Asset Allocation Table MMI (%)
        m_mmi_tbl = re.search(r"(?:^|\n)\s*MMI\s+(\d{1,3}\.\d{2})\s*%", text)
        mmi_tbl_pct = safe_float(m_mmi_tbl.group(1)) if m_mmi_tbl else None

        # (b) Red Banner: "MMI, Deposits, TREPS & Others: 2.40%"
        m_mmi_ban = re.search(
            r"MMI,\s*Deposits,\s*TREPS\s*&\s*Others\s*:\s*(\d{1,3}\.\d{2})\s*%",
            text,
            re.IGNORECASE,
        )
        mmi_banner_pct = safe_float(m_mmi_ban.group(1)) if m_mmi_ban else None

        # (c) MMI in Crores: "MMI - ₹ 239.64 in Crores"
        m_mmi_cr = re.search(
            r"MMI\s*-\s*[₹`]?\s*([0-9,]+\.[0-9]{2})\s*in\s*Crores", text, re.IGNORECASE
        )
        mmi_cr_val = safe_float(m_mmi_cr.group(1)) if m_mmi_cr else None

        # 3. Extract Rating Profile Pie-Chart Sequence
        rating_map_pdf = {}
        m_rat_block = re.search(
            r"Rating\s+Profile\s+((?:[\d\.\s%]+?\n)+)\s*((?:(?:SOVEREIGN|SOV|AAA\(SO\)|AAA|AA\+|AA-|AA|A1\+|A\+|P1\+|UNRATED)\s*)+)",
            text,
            re.IGNORECASE,
        )
        if m_rat_block:
            pcts_r = [float(x) for x in re.findall(r"(\d{1,3}\.\d{2})\s*%", m_rat_block.group(1))]
            codes_r = re.findall(
                r"(?:SOVEREIGN|SOV|AAA\(SO\)|AAA|AA\+|AA-|AA|A1\+|A\+|P1\+|UNRATED)",
                m_rat_block.group(2).upper(),
            )
            if len(pcts_r) == len(codes_r):
                for c_code, p_val in zip(codes_r, pcts_r):
                    norm_c = "SOV" if c_code == "SOVEREIGN" else c_code
                    rating_map_pdf[norm_c] = p_val

        # 4. Extract AUM Pie-Chart Values ("7994.40 (80%)", "2009.30 (20%)")
        pie_pairs = []
        m_pie_sec = re.search(r"AUM\s*\(In\s*Cr\).*", text, re.IGNORECASE | re.DOTALL)
        if m_pie_sec:
            for m_p in re.finditer(
                r"([0-9,]+\.[0-9]{2})\s*\(\s*(\d{1,3})\s*%\s*\)", m_pie_sec.group(0)
            ):
                pie_pairs.append((safe_float(m_p.group(1)), int(m_p.group(2))))

        fm_match = re.search(r"Fund\s+Manager:\s*([^\r\n|]+)", text, re.IGNORECASE)
        fm_val = fm_match.group(1).strip() if fm_match else "N/A"

        schemes_pdf[sfin] = {
            "page": page_idx + 1,
            "sfin": sfin,
            "code": meta["code"],
            "fund_name": meta["name"],
            "aum_val": aum_val,
            "nav_val": nav_val,
            "mod_duration": dur_val,
            "mmi_tbl_pct": mmi_tbl_pct,
            "mmi_banner_pct": mmi_banner_pct,
            "mmi_cr_val": mmi_cr_val,
            "rating_map": rating_map_pdf,
            "pie_pairs": pie_pairs,
            "fund_manager": fm_val,
            "page_text": text,
        }

    return schemes_pdf, "\n".join(perf_pages_text)


@st.cache_data(show_spinner=False)
def parse_master_sheets(master_bytes):
    parsed = {}
    if not master_bytes:
        return parsed

    wb = openpyxl.load_workbook(io.BytesIO(master_bytes), data_only=True)
    for sheet_name in wb.sheetnames:
        sh_clean = sheet_name.strip().upper()
        ws = wb[sheet_name]

        sfin = CODE_META[sh_clean]["sfin"] if sh_clean in CODE_META else None
        for r in range(1, 15):
            for c in range(1, 15):
                v = ws.cell(r, c).value
                if v and isinstance(v, str) and "ULGF" in v:
                    m = re.search(r"ULGF\d{3}\d{2}/\d{2}/\d{2}[A-Za-z0-9]+?109", v)
                    if m:
                        sfin = m.group(0).strip()
                        break

        if not sfin or sfin not in APPROVED_SFINS:
            continue

        meta = SFIN_META[sfin]

        # 1. Asset Allocation & MMI In Rs Crores (Col F=6, G=7, H=8)
        asset_alloc = []
        seen_cats = set()
        mmi_in_cr = None
        for r in range(6, 24):
            cat_cell = ws.cell(r, 6).value
            act_cell = ws.cell(r, 7).value
            rng_cell = ws.cell(r, 8).value
            if not cat_cell or not isinstance(cat_cell, str):
                continue
            cat_up = cat_cell.strip().upper()

            if "MMI" in cat_up and "CRORE" in cat_up:
                f_cr = safe_float(act_cell)
                if f_cr is not None:
                    mmi_in_cr = round(f_cr, 2)
                continue

            if any(k in cat_up for k in ["ASSET CATEGORY", "ASSET ALLOCATION", "TOTAL"]):
                continue
            if any(k in cat_up for k in ["NCD", "%", "LTD", "LIMITED", "SUBDEBT", "SERIES", "SR "]):
                continue

            if any(ac in cat_up for ac in ["EQUITY", "DEBT", "GOVERNMENT", "CORPORATE", "MMI"]):
                f_act = safe_float(act_cell)
                if f_act is not None and cat_up not in seen_cats:
                    pct = f_act * 100.0 if abs(f_act) <= 1.0001 else f_act
                    seen_cats.add(cat_up)
                    rng_str = (
                        str(rng_cell).strip()
                        if (rng_cell is not None and str(rng_cell).strip() != "")
                        else "N/A"
                    )
                    asset_alloc.append(
                        {
                            "Asset Category": cat_up,
                            "Raw Actual": round(pct, 2),
                            "Defined Mandate Range": rng_str,
                        }
                    )

        # 2. Rating Profile (Col O=15 & P=16 primary, Col R=18 & S=19 fallback)
        ratings = []
        seen_rat = set()
        valid_ratings = {
            "SOV",
            "SOVEREIGN",
            "AAA",
            "AA+",
            "AA",
            "AA-",
            "A1+",
            "A+",
            "P1+",
            "AAA(SO)",
            "UNRATED",
        }
        for r in range(1, 16):
            for c_rat, c_pct in [(15, 16), (18, 19)]:
                rv = ws.cell(r, c_rat).value
                pv = ws.cell(r, c_pct).value
                if (
                    rv
                    and isinstance(rv, str)
                    and rv.strip().upper() in valid_ratings
                    and pv is not None
                ):
                    f_p = safe_float(pv)
                    if f_p is not None and f_p > 0:
                        p_val = f_p * 100.0 if f_p <= 1.0001 else f_p
                        r_code = "SOV" if rv.strip().upper() == "SOVEREIGN" else rv.strip().upper()
                        if r_code not in seen_rat:
                            seen_rat.add(r_code)
                            ratings.append({"Rating": r_code, "Raw Weight": round(p_val, 2)})

        # 3. Sectoral Allocation (Col F=6 & Col H=8/G=7)
        sectors = []
        sec_start_r = 36
        for r in range(20, 48):
            v6 = ws.cell(r, 6).value
            if v6 and "SECTORAL ALLOCATION" in str(v6).upper():
                sec_start_r = r + 1
                break
        for r in range(sec_start_r, min(sec_start_r + 22, ws.max_row + 1)):
            s_name = ws.cell(r, 6).value
            if not s_name or not isinstance(s_name, str) or len(s_name.strip()) < 3:
                continue
            s_val_raw = ws.cell(r, 8).value if ws.cell(r, 8).value is not None else ws.cell(r, 7).value
            f_s = safe_float(s_val_raw)
            if f_s is not None and f_s > 0.00001:
                s_pct = f_s * 100.0 if f_s <= 1.0001 else f_s
                sectors.append({"Sector Name": s_name.strip(), "Raw Weight": round(s_pct, 2)})

        # 4. Portfolio Holdings (Col C=3, Col D=4)
        corp_debt, g_sec, equity = [], [], []
        curr_sec = None
        for r in range(5, ws.max_row + 1):
            name_cell = ws.cell(r, 3).value
            wt_cell = ws.cell(r, 4).value
            if not name_cell:
                continue
            item_str = str(name_cell).strip()
            item_up = item_str.upper()
            f_w = safe_float(wt_cell)

            if item_up == "CORPORATE DEBT":
                curr_sec = "corp"
                if f_w is not None and f_w > 0.00001:
                    w_pct = f_w * 100.0 if f_w <= 1.0001 else f_w
                    corp_debt.append(
                        {
                            "Security Description": "📌 CORPORATE DEBT (SECTION TOTAL)",
                            "Search Key": "CORPORATE DEBT",
                            "Is Heading": True,
                            "Raw Weight": round(w_pct, 2),
                        }
                    )
                continue
            if item_up in ["GOVERNMENT SECURITIES", "CENTRAL GOVERNMENT SECURITIES"]:
                curr_sec = "gsec"
                if f_w is not None and f_w > 0.00001:
                    w_pct = f_w * 100.0 if f_w <= 1.0001 else f_w
                    g_sec.append(
                        {
                            "Security Description": "📌 GOVERNMENT SECURITIES (SECTION TOTAL)",
                            "Search Key": "GOVERNMENT SECURITIES",
                            "Is Heading": True,
                            "Raw Weight": round(w_pct, 2),
                        }
                    )
                continue
            if item_up == "EQUITY":
                curr_sec = "equity"
                if f_w is not None and f_w > 0.00001:
                    w_pct = f_w * 100.0 if f_w <= 1.0001 else f_w
                    equity.append(
                        {
                            "Security Description": "📌 EQUITY (SECTION TOTAL)",
                            "Search Key": "EQUITY",
                            "Is Heading": True,
                            "Raw Weight": round(w_pct, 2),
                        }
                    )
                continue
            if item_up in ["MMI", "TOTAL", "SECURITISED DEBT", "OTHER SECURITISED DEBT", "SECURITIES"]:
                curr_sec = None
                continue

            if curr_sec and f_w is not None:
                w_pct = f_w * 100.0 if abs(f_w) <= 1.0001 else f_w
                if round(w_pct, 2) == 0.0 and item_up.startswith("OTHER "):
                    continue
                row_obj = {
                    "Security Description": item_str,
                    "Search Key": item_str,
                    "Is Heading": False,
                    "Raw Weight": round(w_pct, 2),
                }
                if curr_sec == "corp":
                    corp_debt.append(row_obj)
                elif curr_sec == "gsec":
                    g_sec.append(row_obj)
                elif curr_sec == "equity":
                    equity.append(row_obj)

        parsed[sfin] = {
            "sheet_name": sheet_name,
            "code": meta["code"],
            "fund_name": meta["name"],
            "sfin": sfin,
            "asset_allocation": asset_alloc,
            "mmi_in_cr": mmi_in_cr,
            "ratings": ratings,
            "sectors": sectors,
            "corp_debt": corp_debt,
            "g_sec": g_sec,
            "equity": equity,
        }
    return parsed


@st.cache_data(show_spinner=False)
def parse_nav_file(nav_bytes):
    nav_dict = {}
    if not nav_bytes:
        return nav_dict
    xls = pd.ExcelFile(io.BytesIO(nav_bytes))
    df_raw = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=None)

    hdr_idx = 0
    for r in range(min(12, len(df_raw))):
        row_txt = " ".join([str(x).upper() for x in df_raw.iloc[r] if pd.notnull(x)])
        if "SFIN" in row_txt and "NAV" in row_txt:
            hdr_idx = r
            break

    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=hdr_idx)
    sfin_col = next((c for c in df.columns if "SFIN" in str(c).upper()), None)
    nav_col = next(
        (c for c in df.columns if "NAV PER UNIT" in str(c).upper() or str(c).strip().upper() == "NAV"),
        None,
    )

    if sfin_col and nav_col:
        for _, row in df.iterrows():
            sfin = str(row.get(sfin_col, "")).strip()
            if sfin in APPROVED_SFINS:
                val = safe_float(row.get(nav_col))
                if val is not None:
                    nav_dict[sfin] = round(val, 4)
    return nav_dict


@st.cache_data(show_spinner=False)
def parse_aum_file(aum_bytes):
    """
    Supports both monthly AUM file formats seamlessly regardless of filename/sheetname:
    1) 'AUM Breakup' workbook:
       - Col A (idx 0): Scheme Code
       - Col B-E (idx 1-4): Corp Debt, Equity, G-Sec, MMI (INR -> /1e7 Cr)
       - Col J (idx 9): Equity AUM In Cr | Col K (idx 10): Equity %
       - Col M (idx 12): Debt AUM In Cr  | Col N (idx 13): Debt %
       - Col O (idx 14): Total Scheme AUM In Cr
    2) 'Net_Assets' workbook:
       - Col D (idx 3): Scheme Code | Col F (idx 5): Current AUM In Cr (fallback Col E / 1e7)
    """
    aum_dict = {}
    if not aum_bytes:
        return aum_dict

    xls = pd.ExcelFile(io.BytesIO(aum_bytes))
    sheet_to_use = "Net_Assets" if "Net_Assets" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=sheet_to_use, header=None)

    is_breakup_format = False
    hdr_row = None
    for r in range(min(10, len(df))):
        row_str = " ".join([str(v).upper() for v in df.iloc[r] if pd.notnull(v)])
        if (
            "EQUITY AUM" in row_str
            or "DEBT AUM" in row_str
            or ("CORPORATE DEBT" in row_str and "GOVERNMENT SECURITIES" in row_str)
        ):
            is_breakup_format = True
            hdr_row = r
            break

    if is_breakup_format and hdr_row is not None:
        for r in range(hdr_row + 1, len(df)):
            code = str(df.iloc[r, 0]).strip().upper() if pd.notnull(df.iloc[r, 0]) else ""
            if code not in CODE_META:
                continue
            meta = CODE_META[code]

            corp_cr = (safe_float(df.iloc[r, 1]) or 0.0) / 1e7
            eq_raw_cr = (safe_float(df.iloc[r, 2]) or 0.0) / 1e7
            gsec_cr = (safe_float(df.iloc[r, 3]) or 0.0) / 1e7
            mmi_cr = (safe_float(df.iloc[r, 4]) or 0.0) / 1e7

            eq_aum_cr = safe_float(df.iloc[r, 9]) if df.shape[1] > 9 else eq_raw_cr
            eq_pct_raw = safe_float(df.iloc[r, 10]) if df.shape[1] > 10 else None
            debt_aum_cr = (
                safe_float(df.iloc[r, 12]) if df.shape[1] > 12 else (corp_cr + gsec_cr + mmi_cr)
            )
            debt_pct_raw = safe_float(df.iloc[r, 13]) if df.shape[1] > 13 else None
            total_col_o = safe_float(df.iloc[r, 14]) if df.shape[1] > 14 else None

            if total_col_o is None and df.shape[1] > 5:
                g_tot = safe_float(df.iloc[r, 5])
                if g_tot is not None:
                    total_col_o = g_tot / 1e7 if g_tot > 100000 else g_tot

            eq_pct = (
                round(eq_pct_raw * 100)
                if (eq_pct_raw is not None and eq_pct_raw <= 1.0001)
                else (round(eq_pct_raw) if eq_pct_raw is not None else 0)
            )
            debt_pct = (
                round(debt_pct_raw * 100)
                if (debt_pct_raw is not None and debt_pct_raw <= 1.0001)
                else (round(debt_pct_raw) if debt_pct_raw is not None else 100)
            )

            aum_dict[meta["sfin"]] = {
                "code": code,
                "name": meta["name"],
                "total_aum_cr": round(total_col_o or 0.0, 2),
                "eq_aum_cr": round(eq_aum_cr or 0.0, 2),
                "eq_pct_round": int(eq_pct),
                "debt_aum_cr": round(debt_aum_cr or 0.0, 2),
                "debt_pct_round": int(debt_pct),
                "corp_debt_cr": round(corp_cr, 2),
                "gsec_cr": round(gsec_cr, 2),
                "equity_cr": round(eq_raw_cr, 2),
                "mmi_cr": round(mmi_cr, 2),
                "has_breakup": True,
                "source_col": "Col O (Breakup)",
            }
    else:
        for r in range(1, len(df)):
            code = (
                str(df.iloc[r, 3]).strip().upper()
                if (df.shape[1] > 3 and pd.notnull(df.iloc[r, 3]))
                else ""
            )
            if code not in CODE_META:
                continue
            meta = CODE_META[code]
            val_f = safe_float(df.iloc[r, 5]) if df.shape[1] > 5 else None
            if val_f is None and df.shape[1] > 4:
                val_e = safe_float(df.iloc[r, 4])
                if val_e is not None:
                    val_f = val_e / 1e7 if val_e > 100000 else val_e
            if val_f is not None:
                aum_dict[meta["sfin"]] = {
                    "code": code,
                    "name": meta["name"],
                    "total_aum_cr": round(val_f, 2),
                    "eq_aum_cr": None,
                    "eq_pct_round": None,
                    "debt_aum_cr": None,
                    "debt_pct_round": None,
                    "corp_debt_cr": 0.0,
                    "gsec_cr": 0.0,
                    "equity_cr": 0.0,
                    "mmi_cr": 0.0,
                    "has_breakup": False,
                    "source_col": "Col F (Net_Assets)",
                }
    return aum_dict


@st.cache_data(show_spinner=False)
def parse_ytm_file(ytm_bytes):
    ytm_dict = {}
    if not ytm_bytes:
        return ytm_dict

    xls = pd.ExcelFile(io.BytesIO(ytm_bytes))
    df_raw = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=None)

    hdr_idx = 0
    for r in range(min(10, len(df_raw))):
        row_str = " ".join([str(v).upper() for v in df_raw.iloc[r] if pd.notnull(v)])
        if "SCHEME" in row_str and "DURATION" in row_str:
            hdr_idx = r
            break

    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=hdr_idx)
    code_col = next((c for c in df.columns if "CODE" in str(c).upper()), df.columns[1])
    ytm_col = next((c for c in df.columns if "YTM" in str(c).upper()), None)
    dur_col = next((c for c in df.columns if "DURATION" in str(c).upper()), df.columns[-1])

    for _, row in df.iterrows():
        code = str(row.get(code_col, "")).strip().upper()
        if code not in CODE_META:
            continue
        meta = CODE_META[code]
        raw_ytm = safe_float(row.get(ytm_col)) if ytm_col else None
        ytm_pct = (raw_ytm * 100.0 if raw_ytm <= 0.5 else raw_ytm) if raw_ytm is not None else None
        dur_val = safe_float(row.get(dur_col))
        ytm_dict[meta["sfin"]] = {
            "code": code,
            "name": meta["name"],
            "ytm_pct": round(ytm_pct, 2) if ytm_pct is not None else None,
            "duration": round(dur_val, 2) if dur_val is not None else None,
            "raw_duration": dur_val,
        }
    return ytm_dict


@st.cache_data(show_spinner=False)
def parse_perf_excel(perf_bytes):
    if not perf_bytes:
        return {}, ""
    xls = pd.ExcelFile(io.BytesIO(perf_bytes))

    target_sh = None
    for sh in xls.sheet_names:
        if "GROUP" in sh.upper():
            target_sh = sh
            break
    if not target_sh:
        for sh in xls.sheet_names:
            df_tmp = pd.read_excel(xls, sheet_name=sh, header=None, nrows=6)
            txt_top = " ".join([str(x).upper() for x in df_tmp.values.flatten() if pd.notnull(x)])
            if "GROUP FUNDS" in txt_top:
                target_sh = sh
                break
    if not target_sh:
        target_sh = xls.sheet_names[0]

    df = pd.read_excel(xls, sheet_name=target_sh, header=None)
    perf_excel = {}

    for r in range(len(df)):
        c0 = str(df.iloc[r, 0]).strip().upper() if pd.notnull(df.iloc[r, 0]) else ""
        c1 = (
            str(df.iloc[r, 1]).strip().upper()
            if (df.shape[1] > 1 and pd.notnull(df.iloc[r, 1]))
            else ""
        )
        if c0 == "RETURNS" and c1 == "PERIOD":
            col_map = []
            c = 2
            while c < df.shape[1]:
                hdr = str(df.iloc[r, c]).strip() if pd.notnull(df.iloc[r, c]) else ""
                hdr_up = re.sub(r"\s+", " ", hdr.upper())
                if not hdr_up or hdr_up in ["NAN", "BM"]:
                    c += 1
                    continue
                next_hdr = (
                    str(df.iloc[r, c + 1]).strip().upper()
                    if (c + 1 < df.shape[1] and pd.notnull(df.iloc[r, c + 1]))
                    else ""
                )
                has_bm = next_hdr == "BM"

                matched_sfin = None
                for sm in APPROVED_GROUP_SCHEMES:
                    if hdr_up in sm["perf_names"]:
                        matched_sfin = sm["sfin"]
                        break
                if matched_sfin:
                    col_map.append((matched_sfin, c, c + 1 if has_bm else None))
                c += 2 if has_bm else 1

            for pr in range(r + 1, min(r + 16, len(df))):
                p_label = str(df.iloc[pr, 1]).strip() if pd.notnull(df.iloc[pr, 1]) else ""
                if not p_label or p_label.upper() in ["NAN", "PERIOD"]:
                    if pr > r + 2 and not p_label:
                        break
                    continue
                matched_period = next(
                    (pp for pp in PUBLISHED_PERIODS if pp.upper() == p_label.upper()), None
                )
                if not matched_period:
                    continue
                for sfin_k, f_col, bm_col in col_map:
                    perf_excel.setdefault(sfin_k, {})
                    f_val = safe_float(df.iloc[pr, f_col])
                    bm_val = safe_float(df.iloc[pr, bm_col]) if bm_col is not None else None
                    perf_excel[sfin_k][matched_period] = {
                        "fund": round(f_val, 2) if f_val is not None else None,
                        "bm": round(bm_val, 2) if bm_val is not None else None,
                        "has_bm_col": bm_col is not None,
                    }
    return perf_excel, target_sh


@st.cache_data(show_spinner=False)
def parse_perf_pdf(perf_text):
    perf_pdf = {}
    if not perf_text:
        return perf_pdf

    header_patterns = [
        ("ULGF01026/11/07BSLIGGRADV109", r"Growth\s+Advantage(?:\s+Fund)?"),
        ("SKIP_MM2", r"Money\s+Market\s+Fund\s*2"),
        ("ULGF00824/08/04BSLIGRMMKT109", r"Money\s+Market\s+Fund"),
        ("ULGF01322/09/08BSLGSHTDBT109", r"Short\s+Term\s+Debt\s+Fund"),
        ("ULGF01425/02/10BSLGINCADV109", r"Income\s+Advantage\s+Fund"),
        ("ULGF00416/07/02BSLGFIXINT109", r"Fixed\s+Interest\s+Fund"),
        ("ULGF02311/07/25BSLCAPPRTC109", r"(?:Group\s+)?Capital\s+Protection\s+Fund"),
        ("ULGF00212/06/01BSLGSECURE109", r"Secure\s+Fund"),
        ("ULGF00312/06/01BSLGSTABLE109", r"Stable\s+Fund"),
        ("ULGF00112/06/01BSLGGROWTH109", r"Growth\s+Fund"),
        ("ULGF00630/05/03BSLIGRGILT109", r"Gilt\s+Fund"),
        ("ULGF00530/05/03BSLIGRBOND109", r"Bond\s+Fund"),
        ("BM_COL", r"\bBM\b"),
    ]

    blocks = re.split(r"Returns\s+Period", perf_text, flags=re.IGNORECASE)
    for blk in blocks[1:]:
        m_abs = re.search(r"\bAbsolute\b", blk, re.IGNORECASE)
        if not m_abs:
            continue
        hdr_part = re.sub(r"\s+", " ", blk[: m_abs.start()]).strip()
        body_part = re.split(
            r"Disclaimer:|Fund\s+Name\s+Benchmark", blk[m_abs.end() :], flags=re.IGNORECASE
        )[0]

        pos = 0
        col_slots = []
        last_fund = None
        while pos < len(hdr_part):
            if hdr_part[pos].isspace():
                pos += 1
                continue
            matched_any = False
            for key_id, pat in header_patterns:
                m_h = re.match(pat, hdr_part[pos:], re.IGNORECASE)
                if m_h:
                    if key_id == "BM_COL":
                        col_slots.append((last_fund, "bm"))
                    else:
                        col_slots.append((key_id, "fund"))
                        last_fund = key_id
                    pos += m_h.end()
                    matched_any = True
                    break
            if not matched_any:
                pos += 1

        for p_name in PUBLISHED_PERIODS:
            m_row = re.search(rf"{re.escape(p_name)}\s+([^\r\n]+)", body_part, re.IGNORECASE)
            if m_row:
                tokens = re.findall(r"-?\d+\.\d{2}|-", m_row.group(1))
                if len(tokens) >= len(col_slots):
                    for idx_slot, (s_id, kind) in enumerate(col_slots):
                        if not s_id or s_id == "SKIP_MM2":
                            continue
                        val_tok = tokens[idx_slot]
                        val_num = None if val_tok == "-" else float(val_tok)
                        perf_pdf.setdefault(s_id, {}).setdefault(
                            p_name, {"fund": None, "bm": None}
                        )
                        perf_pdf[s_id][p_name][kind] = val_num
    return perf_pdf


# ==============================================================================
# BLOCK 5: CONTEXTUAL LINE-BY-LINE PDF AUDIT MATCHER
# ==============================================================================
def audit_line_item_against_pdf(
    item_name, excel_val, pdf_info, category_mode="general", tolerance=0.02
):
    if not pdf_info or not pdf_info.get("page_text"):
        return "N/A", "N/A", "PENDING PDF"

    pdf_text = pdf_info["page_text"]
    clean_item = str(item_name).strip()
    clean_up = clean_item.upper()

    # 1. Rating Profile (Exact Pie-Chart Sequence Map)
    if category_mode == "rating":
        rmap = pdf_info.get("rating_map", {})
        key = "SOV" if clean_up in ["SOV", "SOVEREIGN"] else clean_up
        if key in rmap:
            val = rmap[key]
            diff = abs(val - excel_val)
            return (
                f"{val:.2f}%",
                f"{diff:.2f}%",
                ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
            )

    # 2. Asset Allocation Table
    if category_mode == "asset_alloc":
        if clean_up == "MMI":
            val = pdf_info.get("mmi_tbl_pct")
            if val is not None:
                diff = abs(val - excel_val)
                return (
                    f"{val:.2f}%",
                    f"{diff:.2f}%",
                    ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                )
        else:
            m_aa = re.search(
                r"((?:EQUITY|DEBT\s+INSTRUMENTS)[\s\S]{10,350}?TOTAL\s+100\.00\s*%)",
                pdf_text,
                re.IGNORECASE,
            )
            aa_scope = m_aa.group(1) if m_aa else pdf_text
            aa_norm = re.sub(r"\s+", " ", aa_scope.upper()).strip()
            pat_tokens = r"\s+".join([re.escape(t) for t in clean_up.split()])
            pat = rf"(?:^|\s)(?<!&\s){pat_tokens}\s+(\d{{1,3}}\.\d{{2}})\s*%"
            m_cat = re.search(pat, aa_norm)
            if m_cat:
                val = float(m_cat.group(1))
                diff = abs(val - excel_val)
                return (
                    f"{val:.2f}%",
                    f"{diff:.2f}%",
                    ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                )

    # 3. Section Heading Totals (Corporate Debt / Government Securities / Equity)
    if category_mode == "heading_total":
        for line in pdf_text.split("\n"):
            l_str = line.strip()
            m_h = re.match(rf"^{re.escape(clean_up)}\s+(\d{{1,3}}\.\d{{2}})\s*%$", l_str, re.IGNORECASE)
            if m_h:
                val = float(m_h.group(1))
                diff = abs(val - excel_val)
                return (
                    f"{val:.2f}%",
                    f"{diff:.2f}%",
                    ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                )

    lines = [ln.strip() for ln in pdf_text.split("\n") if ln.strip()]

    # 4. Sectoral Allocation
    if category_mode == "sector":
        sec_block_lines = []
        in_sec = False
        for ln in lines:
            l_up = ln.upper()
            if "SECTORAL ALLOCATION" in l_up:
                in_sec = True
                continue
            if in_sec:
                if any(
                    b in l_up
                    for b in ["ASSET TYPE", "MMI -", "TOTAL 100.00%", "AUM (IN CR)", "RATING PROFILE"]
                ):
                    if sec_block_lines:
                        break
                sec_block_lines.append(ln)
        search_lines = sec_block_lines if sec_block_lines else lines

        if clean_up == "OTHERS":
            for ln in search_lines:
                m_o = re.match(r"^Others\s+(\d{1,3}\.\d{2})\s*%$", ln, re.IGNORECASE)
                if m_o:
                    val = float(m_o.group(1))
                    diff = abs(val - excel_val)
                    return (
                        f"{val:.2f}%",
                        f"{diff:.2f}%",
                        ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                    )

        norm_target = re.sub(r"[^A-Z0-9]", "", clean_up)
        for i in range(len(search_lines)):
            comb = search_lines[i]
            for k in range(0, 3):
                if k > 0 and i + k < len(search_lines):
                    comb += " " + search_lines[i + k]
                m_sp = re.search(r"^(.*?)\s+(\d{1,3}\.\d{2})\s*%$", comb)
                if m_sp:
                    cand_label = re.sub(r"[^A-Z0-9]", "", m_sp.group(1).upper())
                    if cand_label == norm_target or (
                        len(norm_target) > 8
                        and (norm_target in cand_label or cand_label in norm_target)
                    ):
                        val = float(m_sp.group(2))
                        diff = abs(val - excel_val)
                        return (
                            f"{val:.2f}%",
                            f"{diff:.2f}%",
                            ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                        )

    # 5. Residual Other Buckets
    if clean_up in ["OTHER CORPORATE DEBT", "OTHER GOVERNMENT SECURITIES", "OTHER EQUITY"]:
        for ln in lines:
            m_oth = re.match(
                rf"^{re.escape(clean_up)}\s+(\d{{1,3}}\.\d{{2}})\s*%$", ln, re.IGNORECASE
            )
            if m_oth:
                val = float(m_oth.group(1))
                diff = abs(val - excel_val)
                return (
                    f"{val:.2f}%",
                    f"{diff:.2f}%",
                    ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                )

    # 6. Bond & G-Sec Coupon + Maturity Date Multi-Line Matcher
    m_coupon = re.match(r"^(\d{1,2}(?:\.\d{1,4})?)\s*%?", clean_item)
    coupon_str = m_coupon.group(1) if m_coupon else None
    m_date = re.search(r"(\d{2}/\d{2}/\d{2,4})", clean_item)
    date_str = m_date.group(1) if m_date else None

    if coupon_str and date_str:
        candidates = []
        for idx, ln in enumerate(lines):
            comb = ln
            for k in range(1, 3):
                if date_str in comb and re.search(
                    rf"{re.escape(date_str)}.*?(\d{{1,3}}\.\d{{2}})\s*%\s*$", comb
                ):
                    break
                if idx + k < len(lines):
                    comb += " " + lines[idx + k]
            if date_str in comb and coupon_str in comb:
                m_wt = re.search(rf"{re.escape(date_str)}.*?(\d{{1,3}}\.\d{{2}})\s*%", comb)
                if m_wt:
                    candidates.append(float(m_wt.group(1)))
        if candidates:
            val = min(candidates, key=lambda x: abs(x - excel_val))
            diff = abs(val - excel_val)
            return (
                f"{val:.2f}%",
                f"{diff:.2f}%",
                ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
            )

    # 7. Equity / Exact Name Line Match
    norm_item = re.sub(r"[^A-Z0-9]", "", clean_up)
    for ln in lines:
        m_eq = re.match(r"^([A-Za-z0-9\s\.\&\-\(\),]+?)\s+(\d{1,3}\.\d{2})\s*%$", ln)
        if m_eq:
            cand_n = re.sub(r"[^A-Z0-9]", "", m_eq.group(1).upper())
            if cand_n == norm_item:
                val = float(m_eq.group(2))
                diff = abs(val - excel_val)
                return (
                    f"{val:.2f}%",
                    f"{diff:.2f}%",
                    ("PASS" if diff <= tolerance else f"MISMATCH ({diff:.2f}%)"),
                )

    return "NOT IN PDF", "N/A", "MISMATCH (NOT IN PDF)"


# ==============================================================================
# BLOCK 6: LOAD DATA & RENDER TOP KPI STRIP
# ==============================================================================
pdf_data, perf_pdf_raw = extract_pdf_data(uploaded_pdf.getvalue()) if uploaded_pdf else ({}, "")
master_data = parse_master_sheets(uploaded_master.getvalue()) if uploaded_master else {}
nav_data = parse_nav_file(uploaded_nav.getvalue()) if uploaded_nav else {}
aum_data = parse_aum_file(uploaded_aum.getvalue()) if uploaded_aum else {}
ytm_data = parse_ytm_file(uploaded_ytm.getvalue()) if uploaded_ytm else {}
perf_excel_data, perf_sheet_used = (
    parse_perf_excel(uploaded_perf.getvalue()) if uploaded_perf else ({}, "")
)
perf_pdf_data = parse_perf_pdf(perf_pdf_raw) if perf_pdf_raw else {}

kpi_cols = st.columns(7)
kpi_items = [
    ("PDF Group Schemes", f"{len(pdf_data)} / 11" if pdf_data else "—", "Factsheet PDF"),
    ("Master Sheets", f"{len(master_data)} / 11" if master_data else "—", "Portfolio Tabs"),
    ("NAV Records", f"{len(nav_data)} / 11" if nav_data else "—", "4-Decimal NAV"),
    ("AUM Records", f"{len(aum_data)} / 11" if aum_data else "—", "Col O / Col F Cr"),
    ("Duration Records", f"{len(ytm_data)} / 11" if ytm_data else "—", "Modified Dur."),
    (
        "Performance",
        f"{len(perf_excel_data)} / 11" if perf_excel_data else "—",
        perf_sheet_used or "8 Periods",
    ),
    ("Tolerance", f"±{tolerance:.2f}%", "Audit Threshold"),
]
for col_obj, (lbl, val, sub) in zip(kpi_cols, kpi_items):
    col_obj.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">{lbl}</div>
            <div class="kpi-value">{val}</div>
            <div class="kpi-sub">{sub}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ==============================================================================
# BLOCK 7: PRE-BUILD MASTER AUDIT DATAFRAMES (FOR UI & EXCEL EXPORT)
# ==============================================================================
# 1. NAV Audit DF
nav_rows = []
for sm in APPROVED_GROUP_SCHEMES:
    sfin = sm["sfin"]
    ex_nav = nav_data.get(sfin)
    pd_nav = pdf_data.get(sfin, {}).get("nav_val")

    if ex_nav is None and pd_nav is None:
        status = "PENDING FILES"
        diff_s = "N/A"
    elif ex_nav is None:
        status = "PENDING EXCEL"
        diff_s = "N/A"
    elif pd_nav is None:
        status = "PENDING PDF" if not uploaded_pdf else "NOT IN PDF"
        diff_s = "N/A"
    else:
        diff = abs(pd_nav - ex_nav)
        diff_s = f"{diff:.4f}"
        status = "PASS" if diff <= max(0.0005, tolerance / 100.0) else f"MISMATCH ({diff:.4f})"

    nav_rows.append(
        {
            "Scheme Code": sm["code"],
            "Fund Name": sm["name"],
            "SFIN Code": sfin,
            "Excel NAV Per Unit": f"{ex_nav:.4f}" if ex_nav is not None else "N/A",
            "PDF Published NAV": f"{pd_nav:.4f}" if pd_nav is not None else "N/A",
            "Difference": diff_s,
            "Audit Status": status,
        }
    )
df_nav_audit = pd.DataFrame(nav_rows)

# 2. AUM Master & Pie-Chart Breakup DF
aum_rows = []
for sm in APPROVED_GROUP_SCHEMES:
    sfin = sm["sfin"]
    a_info = aum_data.get(sfin)
    p_info = pdf_data.get(sfin)

    ex_aum = a_info["total_aum_cr"] if a_info else None
    pd_aum = p_info["aum_val"] if p_info else None

    if ex_aum is None and pd_aum is None:
        aum_status = "PENDING FILES"
        diff_str = "N/A"
    elif ex_aum is None:
        aum_status = "PENDING EXCEL"
        diff_str = "N/A"
    elif pd_aum is None:
        aum_status = "PENDING PDF" if not uploaded_pdf else "NOT IN PDF"
        diff_str = "N/A"
    else:
        diff_v = abs(pd_aum - ex_aum)
        diff_str = f"{diff_v:.2f} Cr"
        aum_status = "PASS" if diff_v <= max(0.05, tolerance) else f"MISMATCH ({diff_v:.2f} Cr)"

    # Pie-Chart Verification (Equity Cr / % & Debt Cr / %)
    pie_status = "N/A"
    ex_eq_str, ex_dt_str, pd_pie_str = "—", "—", "—"
    if a_info and a_info.get("has_breakup"):
        if a_info["eq_aum_cr"] > 0:
            ex_eq_str = f"{a_info['eq_aum_cr']:.2f} Cr ({a_info['eq_pct_round']}%)"
        else:
            ex_eq_str = "0.00 Cr (0%)"
        ex_dt_str = f"{a_info['debt_aum_cr']:.2f} Cr ({a_info['debt_pct_round']}%)"

        if p_info and p_info.get("pie_pairs"):
            pd_pairs = p_info["pie_pairs"]
            pd_pie_str = " | ".join([f"{cr:.2f} Cr ({pct}%)" for cr, pct in pd_pairs])
            if a_info["eq_aum_cr"] > 0:
                ok_eq = any(
                    abs(cr - a_info["eq_aum_cr"]) <= 0.05 and pct == a_info["eq_pct_round"]
                    for cr, pct in pd_pairs
                )
                ok_dt = any(
                    abs(cr - a_info["debt_aum_cr"]) <= 0.05 and pct == a_info["debt_pct_round"]
                    for cr, pct in pd_pairs
                )
                pie_status = "PASS" if (ok_eq and ok_dt) else "MISMATCH (PIE)"
            else:
                ok_dt = any(
                    abs(cr - a_info["debt_aum_cr"]) <= 0.05 and pct == 100 for cr, pct in pd_pairs
                )
                pie_status = "PASS" if ok_dt else "MISMATCH (PIE)"
        else:
            pie_status = "PENDING PDF" if not uploaded_pdf else "NOT IN PDF"

    aum_rows.append(
        {
            "Scheme Code": sm["code"],
            "Fund Name": sm["name"],
            "SFIN Code": sfin,
            "Excel Total AUM (Cr)": f"{ex_aum:.2f} Cr" if ex_aum is not None else "N/A",
            "PDF Asset Held (Cr)": f"{pd_aum:.2f} Cr" if pd_aum is not None else "N/A",
            "Difference": diff_str,
            "Audit Status": aum_status,
            "Excel Equity (Col J/K)": ex_eq_str,
            "Excel Debt (Col M/N)": ex_dt_str,
            "PDF AUM Pie-Chart": pd_pie_str,
            "Pie-Chart Status": pie_status,
        }
    )
df_aum_audit = pd.DataFrame(aum_rows)

# 3. Duration & YTM Audit DF
ytm_rows = []
for sm in APPROVED_GROUP_SCHEMES:
    sfin = sm["sfin"]
    y_info = ytm_data.get(sfin)
    p_info = pdf_data.get(sfin)

    ex_ytm = y_info["ytm_pct"] if y_info else None
    ex_dur = y_info["duration"] if y_info else None
    pd_dur = p_info["mod_duration"] if p_info else None

    if ex_dur is None and pd_dur is None:
        d_status = "PENDING FILES"
        d_diff_s = "N/A"
    elif ex_dur is None:
        d_status = "PENDING EXCEL"
        d_diff_s = "N/A"
    elif pd_dur is None:
        d_status = "PENDING PDF" if not uploaded_pdf else "NOT IN PDF"
        d_diff_s = "N/A"
    else:
        d_diff = abs(pd_dur - ex_dur)
        d_diff_s = f"{d_diff:.2f}"
        d_status = "PASS" if d_diff <= max(0.02, tolerance) else f"MISMATCH ({d_diff:.2f})"

    ytm_rows.append(
        {
            "Scheme Code": sm["code"],
            "Fund Name": sm["name"],
            "SFIN Code": sfin,
            "Excel YTM (Ref %)": f"{ex_ytm:.2f}%" if ex_ytm is not None else "N/A",
            "Excel Modified Duration": f"{ex_dur:.2f} yrs" if ex_dur is not None else "N/A",
            "PDF Modified Duration": f"{pd_dur:.2f} yrs" if pd_dur is not None else "N/A",
            "Difference": d_diff_s,
            "Audit Status": d_status,
        }
    )
df_ytm_audit = pd.DataFrame(ytm_rows)

# 4. Group Performance Returns Audit DF (Page 4)
perf_rows = []
for sm in APPROVED_GROUP_SCHEMES:
    sfin = sm["sfin"]
    ex_scheme_p = perf_excel_data.get(sfin, {})
    pd_scheme_p = perf_pdf_data.get(sfin, {})
    for p_name in PUBLISHED_PERIODS:
        ret_type = "Absolute" if p_name in ["1 month", "6 months", "1 Year"] else "CAGR"
        ex_item = ex_scheme_p.get(p_name, {})
        pd_item = pd_scheme_p.get(p_name, {})

        ex_f = ex_item.get("fund")
        pd_f = pd_item.get("fund")
        has_bm = ex_item.get("has_bm_col", sfin not in ["ULGF00630/05/03BSLIGRGILT109", "ULGF02311/07/25BSLCAPPRTC109"])
        ex_b = ex_item.get("bm")
        pd_b = pd_item.get("bm")

        # Fund status
        if not uploaded_perf and not uploaded_pdf:
            f_stat = "PENDING FILES"
        elif not uploaded_perf:
            f_stat = "PENDING EXCEL"
        elif not uploaded_pdf:
            f_stat = "PENDING PDF"
        elif ex_f is None and pd_f is None:
            f_stat = "PASS (DASH '-')"
        elif ex_f is not None and pd_f is not None:
            df_val = abs(ex_f - pd_f)
            f_stat = "PASS" if df_val <= tolerance else f"MISMATCH ({df_val:.2f}%)"
        else:
            f_stat = "MISMATCH"

        # BM status
        if not has_bm:
            b_stat = "NO BM MANDATE"
        elif not uploaded_perf or not uploaded_pdf:
            b_stat = "PENDING"
        elif ex_b is None and pd_b is None:
            b_stat = "PASS (DASH '-')"
        elif ex_b is not None and pd_b is not None:
            db_val = abs(ex_b - pd_b)
            b_stat = "PASS" if db_val <= tolerance else f"MISMATCH ({db_val:.2f}%)"
        else:
            b_stat = "MISMATCH"

        overall_p_stat = (
            "PASS"
            if ("PASS" in f_stat and ("PASS" in b_stat or b_stat == "NO BM MANDATE"))
            else (
                "PENDING"
                if ("PENDING" in f_stat or "PENDING" in b_stat)
                else "MISMATCH"
            )
        )

        perf_rows.append(
            {
                "Scheme Code": sm["code"],
                "Fund Name": sm["name"],
                "Return Type": ret_type,
                "Period": p_name,
                "Excel Fund (%)": f"{ex_f:.2f}%" if ex_f is not None else "-",
                "PDF Fund (%)": f"{pd_f:.2f}%" if pd_f is not None else "-",
                "Fund Check": f_stat,
                "Excel BM (%)": (f"{ex_b:.2f}%" if ex_b is not None else "-") if has_bm else "N/A",
                "PDF BM (%)": (f"{pd_b:.2f}%" if pd_b is not None else "-") if has_bm else "N/A",
                "BM Check": b_stat,
                "Audit Status": overall_p_stat,
            }
        )
df_perf_audit = pd.DataFrame(perf_rows)


# ==============================================================================
# BLOCK 8: MAIN NAVIGATION TABS (CLEAN 6-TAB EXECUTIVE WORKSPACE)
# ==============================================================================
tabs = st.tabs(
    [
        "📈 NAV Audit (11 Group Funds)",
        "💰 AUM & Pie-Chart Audit",
        "📑 Scheme-Wise Deep Audit",
        "🚀 Performance Audit (Page 4)",
        "⏱️ Duration & YTM Audit",
        "📥 Export Audit Workbook",
    ]
)

# --- TAB 1: NAV AUDIT ---
with tabs[0]:
    st.subheader("📈 Group Funds NAV Reconciliation (4-Decimal Precision)")
    if not uploaded_nav and not uploaded_pdf:
        st.info("💡 Sidebar mein **Group Factsheet PDF** aur **NAV Workbook (`NAV-222.xlsx`)** upload karein.")
    else:
        render_summary_pills(df_nav_audit, "Audit Status")
        st.dataframe(
            apply_status_style(df_nav_audit, ["Audit Status"]),
            use_container_width=True,
            hide_index=True,
        )

# --- TAB 2: AUM & PIE-CHART AUDIT ---
with tabs[1]:
    st.subheader("💰 Group Funds Total AUM & Equity/Debt Pie-Chart Audit")
    if not uploaded_aum and not uploaded_pdf:
        st.info(
            "💡 Sidebar mein **Group Factsheet PDF** aur **AUM Breakup (Col O, J, K, M, N)** ya **AUM Net_Assets (Col F)** file upload karein."
        )
    else:
        render_summary_pills(df_aum_audit, "Audit Status")
        st.dataframe(
            apply_status_style(df_aum_audit, ["Audit Status", "Pie-Chart Status"]),
            use_container_width=True,
            hide_index=True,
        )

# --- TAB 3: SCHEME-WISE DEEP AUDIT ---
with tabs[2]:
    st.subheader("📑 Scheme-Wise Deep Portfolio & 3-Way MMI Audit")
    if not master_data and not pdf_data:
        st.info(
            "💡 Deep Portfolio Audit ke liye sidebar mein **Group Factsheet PDF** aur **Group Master Factsheet (.xlsx)** upload karein."
        )
    else:
        ordered_sfins = [x["sfin"] for x in APPROVED_GROUP_SCHEMES]
        if (
            "selected_group_sfin" not in st.session_state
            or st.session_state.selected_group_sfin not in ordered_sfins
        ):
            st.session_state.selected_group_sfin = ordered_sfins[0]

        curr_idx = ordered_sfins.index(st.session_state.selected_group_sfin)
        nav_c1, nav_c2, nav_c3 = st.columns([1.1, 5.8, 1.1])

        with nav_c1:
            st.markdown('<div class="nav-btn-wrap">', unsafe_allow_html=True)
            if st.button("⬅️ Previous", use_container_width=True, disabled=(curr_idx == 0)):
                st.session_state.selected_group_sfin = ordered_sfins[curr_idx - 1]
                st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

        with nav_c3:
            st.markdown('<div class="nav-btn-wrap">', unsafe_allow_html=True)
            if st.button(
                "Next ➡️",
                use_container_width=True,
                disabled=(curr_idx == len(ordered_sfins) - 1),
            ):
                st.session_state.selected_group_sfin = ordered_sfins[curr_idx + 1]
                st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

        with nav_c2:
            chosen_sfin = st.selectbox(
                "Select Active Group Scheme (Code — Fund Name):",
                options=ordered_sfins,
                key="selected_group_sfin",
                format_func=lambda s: f"{SFIN_META[s]['code']}  —  {SFIN_META[s]['name']}  ({s})",
            )

        meta_sel = SFIN_META[chosen_sfin]
        s_master = master_data.get(chosen_sfin)
        p_info = pdf_data.get(chosen_sfin)
        a_info = aum_data.get(chosen_sfin)

        # Scheme Snapshot Header Strip
        p_page = f"PDF Page {p_info['page']}" if p_info else "No PDF"
        p_nav = f"₹{p_info['nav_val']:.4f}" if (p_info and p_info.get("nav_val")) else "—"
        p_aum = f"₹{p_info['aum_val']:.2f} Cr" if (p_info and p_info.get("aum_val")) else "—"
        p_dur = f"{p_info['mod_duration']:.2f} yrs" if (p_info and p_info.get("mod_duration") is not None) else "—"
        p_fm = p_info.get("fund_manager", "—") if p_info else "—"

        st.markdown(
            f"""
            <div class="scheme-strip">
                <div class="scheme-strip-title">{meta_sel['code']} — {meta_sel['name']}</div>
                <div class="scheme-strip-meta">
                    <span><b>SFIN:</b> {chosen_sfin}</span>
                    <span><b>Location:</b> {p_page}</span>
                    <span><b>Published AUM:</b> {p_aum}</span>
                    <span><b>Published NAV:</b> {p_nav}</span>
                    <span><b>Modified Duration:</b> {p_dur}</span>
                    <span><b>Fund Manager:</b> {p_fm}</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        sub_tabs = st.tabs(
            [
                "1. Asset Allocation & 3-Way MMI",
                "2. Rating Profile",
                "3. Sectoral Allocation",
                "4. Corporate Debt",
                "5. Government Securities",
                "6. Equity Holdings",
                "7. AUM Pie-Chart & Breakup",
            ]
        )

        # SUB-TAB 1: ASSET ALLOCATION + 3-WAY MMI AUDIT
        with sub_tabs[0]:
            st.markdown("##### A. Asset Allocation Mandate & 100% Top-Level Reconciliation")
            if s_master and s_master["asset_allocation"]:
                target_order = [
                    "EQUITY",
                    "DEBT INSTRUMENTS & MMI",
                    "DEBT INSTRUMENTS",
                    "GOVERNMENT SECURITIES",
                    "CORPORATE DEBT",
                    "MMI",
                ]

                def sort_aa(item):
                    n = item["Asset Category"]
                    return target_order.index(n) if n in target_order else 99

                alloc_rows = []
                tot_ex = 0.0
                tot_pd = 0.0
                has_pd_vals = False

                for item in sorted(s_master["asset_allocation"], key=sort_aa):
                    cat = item["Asset Category"]
                    ex_v = item["Raw Actual"]
                    rng = item["Defined Mandate Range"]
                    pd_pct, diff_s, st_s = audit_line_item_against_pdf(
                        cat, ex_v, p_info, "asset_alloc", tolerance
                    )

                    # Sum only top-level pillars that carry a Defined Mandate Range with '%'
                    is_top_pillar = "%" in rng
                    if is_top_pillar:
                        tot_ex += ex_v
                        if pd_pct.endswith("%"):
                            tot_pd += float(pd_pct.replace("%", ""))
                            has_pd_vals = True

                    alloc_rows.append(
                        {
                            "Asset Category": cat if is_top_pillar else f"   ↳ {cat} (Sub-Category)",
                            "Master Excel (%)": f"{ex_v:.2f}%",
                            "PDF Published (%)": pd_pct,
                            "Difference": diff_s,
                            "Defined Mandate Range": rng,
                            "Included in 100% Total": "Yes (Top Pillar)" if is_top_pillar else "No (Sub-Breakup)",
                            "Audit Status": st_s,
                        }
                    )

                tot_diff = abs(tot_ex - tot_pd) if has_pd_vals else 0.0
                tot_status = (
                    "PENDING PDF"
                    if not has_pd_vals
                    else (
                        "PASS"
                        if (abs(tot_ex - 100.0) <= 0.05 and abs(tot_pd - 100.0) <= 0.05)
                        else f"MISMATCH (PDF {tot_pd:.2f}%)"
                    )
                )
                alloc_rows.append(
                    {
                        "Asset Category": "📌 TOTAL (TOP-LEVEL PILLARS)",
                        "Master Excel (%)": f"{tot_ex:.2f}%",
                        "PDF Published (%)": f"{tot_pd:.2f}%" if has_pd_vals else "N/A",
                        "Difference": f"{tot_diff:.2f}%" if has_pd_vals else "N/A",
                        "Defined Mandate Range": "100.00%",
                        "Included in 100% Total": "100% Check",
                        "Audit Status": tot_status,
                    }
                )
                st.dataframe(
                    apply_status_style(pd.DataFrame(alloc_rows), "Audit Status"),
                    use_container_width=True,
                    hide_index=True,
                )

                # 3-WAY MMI VERIFICATION TABLE
                st.markdown("##### B. 3-Way MMI Verification (Table `%` • Red Banner `%` • `MMI in Crores`)")
                mmi_ex_pct = next(
                    (x["Raw Actual"] for x in s_master["asset_allocation"] if x["Asset Category"] == "MMI"),
                    None,
                )
                mmi_ex_cr = s_master.get("mmi_in_cr")

                mmi_3_rows = []
                # Check 1: Asset Allocation Table MMI %
                pd_mmi_tbl = p_info.get("mmi_tbl_pct") if p_info else None
                if mmi_ex_pct is not None:
                    st_1 = (
                        "PENDING PDF"
                        if pd_mmi_tbl is None
                        else (
                            "PASS"
                            if abs(pd_mmi_tbl - mmi_ex_pct) <= tolerance
                            else f"MISMATCH ({abs(pd_mmi_tbl - mmi_ex_pct):.2f}%)"
                        )
                    )
                    mmi_3_rows.append(
                        {
                            "MMI Checkpoint Location": "1. Asset Allocation Table — MMI (%)",
                            "Master Excel Value": f"{mmi_ex_pct:.2f}%",
                            "PDF Published Value": f"{pd_mmi_tbl:.2f}%" if pd_mmi_tbl is not None else "N/A",
                            "Difference": f"{abs(pd_mmi_tbl - mmi_ex_pct):.2f}%" if pd_mmi_tbl is not None else "N/A",
                            "Audit Status": st_1,
                        }
                    )

                # Check 2: Red Banner "MMI, Deposits, TREPS & Others: XX.XX%"
                pd_mmi_ban = p_info.get("mmi_banner_pct") if p_info else None
                if mmi_ex_pct is not None:
                    st_2 = (
                        "PENDING PDF"
                        if pd_mmi_ban is None
                        else (
                            "PASS"
                            if abs(pd_mmi_ban - mmi_ex_pct) <= tolerance
                            else f"MISMATCH ({abs(pd_mmi_ban - mmi_ex_pct):.2f}%)"
                        )
                    )
                    mmi_3_rows.append(
                        {
                            "MMI Checkpoint Location": "2. Chart Banner — 'MMI, Deposits, TREPS & Others (%)'",
                            "Master Excel Value": f"{mmi_ex_pct:.2f}%",
                            "PDF Published Value": f"{pd_mmi_ban:.2f}%" if pd_mmi_ban is not None else "N/A",
                            "Difference": f"{abs(pd_mmi_ban - mmi_ex_pct):.2f}%" if pd_mmi_ban is not None else "N/A",
                            "Audit Status": st_2,
                        }
                    )

                # Check 3: "MMI - ₹ XX.XX in Crores"
                pd_mmi_cr = p_info.get("mmi_cr_val") if p_info else None
                if mmi_ex_cr is not None:
                    st_3 = (
                        "PENDING PDF"
                        if pd_mmi_cr is None
                        else (
                            "PASS"
                            if abs(pd_mmi_cr - mmi_ex_cr) <= max(0.02, tolerance)
                            else f"MISMATCH ({abs(pd_mmi_cr - mmi_ex_cr):.2f} Cr)"
                        )
                    )
                    mmi_3_rows.append(
                        {
                            "MMI Checkpoint Location": "3. Bottom Note — 'MMI - ₹ XX.XX in Crores' (Master Cell G14)",
                            "Master Excel Value": f"₹{mmi_ex_cr:.2f} Cr",
                            "PDF Published Value": f"₹{pd_mmi_cr:.2f} Cr" if pd_mmi_cr is not None else "N/A",
                            "Difference": f"{abs(pd_mmi_cr - mmi_ex_cr):.2f} Cr" if pd_mmi_cr is not None else "N/A",
                            "Audit Status": st_3,
                        }
                    )

                st.dataframe(
                    apply_status_style(pd.DataFrame(mmi_3_rows), "Audit Status"),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Master Factsheet Excel upload karein Asset Allocation & 3-Way MMI check ke liye.")

        # SUB-TAB 2: RATING PROFILE
        with sub_tabs[1]:
            st.markdown("##### Credit Rating Profile Audit (Excel Col O/P vs. PDF Rating Pie-Chart)")
            if s_master and s_master["ratings"]:
                r_rows = []
                tot_r_ex, tot_r_pd = 0.0, 0.0
                for r_item in s_master["ratings"]:
                    rlbl = r_item["Rating"]
                    ex_v = r_item["Raw Weight"]
                    tot_r_ex += ex_v
                    pd_pct, diff_s, st_s = audit_line_item_against_pdf(
                        rlbl, ex_v, p_info, "rating", tolerance
                    )
                    if pd_pct.endswith("%"):
                        tot_r_pd += float(pd_pct.replace("%", ""))
                    r_rows.append(
                        {
                            "Credit Rating": rlbl,
                            "Master Excel (%)": f"{ex_v:.2f}%",
                            "PDF Pie-Chart (%)": pd_pct,
                            "Difference": diff_s,
                            "Audit Status": st_s,
                        }
                    )
                r_rows.append(
                    {
                        "Credit Rating": "📌 TOTAL RATING WEIGHT",
                        "Master Excel (%)": f"{tot_r_ex:.2f}%",
                        "PDF Pie-Chart (%)": f"{tot_r_pd:.2f}%" if p_info else "N/A",
                        "Difference": f"{abs(tot_r_ex - tot_r_pd):.2f}%" if p_info else "N/A",
                        "Audit Status": "PASS" if (p_info and abs(tot_r_pd - 100.0) <= 0.05) else ("PENDING PDF" if not p_info else "WARNING"),
                    }
                )
                st.dataframe(
                    apply_status_style(pd.DataFrame(r_rows), "Audit Status"),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Master Factsheet Excel upload karein Rating Profile audit ke liye.")

        # SUB-TAB 3: SECTORAL ALLOCATION
        with sub_tabs[2]:
            st.markdown("##### Sectoral Allocation Audit (Direct Excel vs. PDF Percentage Check)")
            if s_master and s_master["sectors"]:
                s_rows = []
                tot_s_ex, tot_s_pd = 0.0, 0.0
                for s_item in s_master["sectors"]:
                    sname = s_item["Sector Name"]
                    ex_v = s_item["Raw Weight"]
                    tot_s_ex += ex_v
                    pd_pct, diff_s, st_s = audit_line_item_against_pdf(
                        sname, ex_v, p_info, "sector", tolerance
                    )
                    if pd_pct.endswith("%"):
                        tot_s_pd += float(pd_pct.replace("%", ""))
                    s_rows.append(
                        {
                            "Sector Name": sname,
                            "Master Excel (%)": f"{ex_v:.2f}%",
                            "PDF Published (%)": pd_pct,
                            "Difference": diff_s,
                            "Audit Status": st_s,
                        }
                    )
                s_rows.append(
                    {
                        "Sector Name": "📌 TOTAL SECTORAL ALLOCATION",
                        "Master Excel (%)": f"{tot_s_ex:.2f}%",
                        "PDF Published (%)": f"{tot_s_pd:.2f}%" if p_info else "N/A",
                        "Difference": f"{abs(tot_s_ex - tot_s_pd):.2f}%" if p_info else "N/A",
                        "Audit Status": "PASS" if (p_info and abs(tot_s_pd - 100.0) <= 0.05) else ("PENDING PDF" if not p_info else "MISMATCH"),
                    }
                )
                st.dataframe(
                    apply_status_style(pd.DataFrame(s_rows), "Audit Status"),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Master Factsheet Excel upload karein Sectoral Allocation audit ke liye.")

        # SUB-TABS 4, 5, 6: HOLDINGS (CORPORATE DEBT, G-SEC, EQUITY)
        for idx_tab, (h_key, h_title, empty_msg) in enumerate(
            [
                ("corp_debt", "Corporate Debt Instruments", "Is scheme mein Corporate Debt holdings zero (0.00%) hain."),
                ("g_sec", "Government Securities (G-Sec / SDL / Strips)", "Is scheme mein Government Securities holdings zero (0.00%) hain."),
                ("equity", "Equity Portfolio Holdings", "Is scheme mein Equity holdings nahi hain (100% Debt / Money Market Scheme)."),
            ],
            start=3,
        ):
            with sub_tabs[idx_tab]:
                st.markdown(f"##### {h_title} Audit")
                if s_master and s_master[h_key]:
                    h_rows = []
                    for h_item in s_master[h_key]:
                        mode = "heading_total" if h_item["Is Heading"] else "holding"
                        pd_pct, diff_s, st_s = audit_line_item_against_pdf(
                            h_item["Search Key"], h_item["Raw Weight"], p_info, mode, tolerance
                        )
                        h_rows.append(
                            {
                                "Security Description": h_item["Security Description"],
                                "Master Excel (%)": f"{h_item['Raw Weight']:.2f}%",
                                "PDF Published (%)": pd_pct,
                                "Difference": diff_s,
                                "Audit Status": st_s,
                            }
                        )
                    st.dataframe(
                        apply_status_style(pd.DataFrame(h_rows), "Audit Status"),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.info(empty_msg if s_master else "Upload Master Factsheet Excel.")

        # SUB-TAB 7: AUM PIE-CHART & ASSET CLASS BREAKUP
        with sub_tabs[6]:
            st.markdown("##### Scheme AUM Banner & Equity/Debt Pie-Chart Reconciliation")
            mc1, mc2, mc3 = st.columns(3)
            pd_aum_v = p_info.get("aum_val") if p_info else None
            ex_aum_v = a_info.get("total_aum_cr") if a_info else None
            mc1.metric("PDF Published AUM (Banner)", f"₹{pd_aum_v:.2f} Cr" if pd_aum_v is not None else "N/A")
            mc2.metric(
                f"Excel AUM ({a_info['source_col']})" if a_info else "Excel System AUM",
                f"₹{ex_aum_v:.2f} Cr" if ex_aum_v is not None else "N/A",
            )
            if pd_aum_v is not None and ex_aum_v is not None:
                adiff = abs(pd_aum_v - ex_aum_v)
                mc3.metric("AUM Difference", f"₹{adiff:.2f} Cr", delta="PASS" if adiff <= 0.05 else "-MISMATCH")

            if a_info and a_info.get("has_breakup"):
                pie_check_rows = []
                pd_pairs = p_info.get("pie_pairs", []) if p_info else []

                if a_info["eq_aum_cr"] > 0:
                    eq_match = next(
                        (
                            (cr, pct)
                            for cr, pct in pd_pairs
                            if abs(cr - a_info["eq_aum_cr"]) <= 0.5 or pct == a_info["eq_pct_round"]
                        ),
                        None,
                    )
                    pie_check_rows.append(
                        {
                            "Pie-Chart Slice": "Equity AUM (Col J & Col K)",
                            "Excel AUM (Cr)": f"₹{a_info['eq_aum_cr']:.2f} Cr",
                            "Excel Share (%)": f"{a_info['eq_pct_round']}%",
                            "PDF Pie-Chart": f"₹{eq_match[0]:.2f} Cr ({eq_match[1]}%)" if eq_match else "NOT IN PDF",
                            "Audit Status": (
                                "PASS"
                                if (
                                    eq_match
                                    and abs(eq_match[0] - a_info["eq_aum_cr"]) <= 0.05
                                    and eq_match[1] == a_info["eq_pct_round"]
                                )
                                else ("PENDING PDF" if not p_info else "MISMATCH")
                            ),
                        }
                    )

                dt_match = next(
                    (
                        (cr, pct)
                        for cr, pct in pd_pairs
                        if abs(cr - a_info["debt_aum_cr"]) <= 0.5 or pct == a_info["debt_pct_round"]
                    ),
                    None,
                )
                pie_check_rows.append(
                    {
                        "Pie-Chart Slice": "Debt AUM (Col M & Col N)",
                        "Excel AUM (Cr)": f"₹{a_info['debt_aum_cr']:.2f} Cr",
                        "Excel Share (%)": f"{a_info['debt_pct_round']}%",
                        "PDF Pie-Chart": f"₹{dt_match[0]:.2f} Cr ({dt_match[1]}%)" if dt_match else "NOT IN PDF",
                        "Audit Status": (
                            "PASS"
                            if (
                                dt_match
                                and abs(dt_match[0] - a_info["debt_aum_cr"]) <= 0.05
                                and dt_match[1] == a_info["debt_pct_round"]
                            )
                            else ("PENDING PDF" if not p_info else "MISMATCH")
                        ),
                    }
                )

                st.dataframe(
                    apply_status_style(pd.DataFrame(pie_check_rows), "Audit Status"),
                    use_container_width=True,
                    hide_index=True,
                )

                chart_df = pd.DataFrame(
                    {
                        "Asset Class": [
                            "Corporate Debt",
                            "Government Securities",
                            "Equity",
                            "MMI",
                        ],
                        "AUM (In Crores)": [
                            a_info["corp_debt_cr"],
                            a_info["gsec_cr"],
                            a_info["equity_cr"],
                            a_info["mmi_cr"],
                        ],
                    }
                ).set_index("Asset Class")
                st.markdown("##### Asset Class Market Value Breakup (₹ in Crores)")
                st.bar_chart(chart_df)
            else:
                st.info(
                    "Pie-Chart slice audit aur interactive breakup bar-chart dekhne ke liye `AUM Breakup` workbook upload karein."
                )

# --- TAB 4: GROUP PERFORMANCE AUDIT (PAGE 4) ---
with tabs[3]:
    st.subheader("🚀 Monthly Fund & Benchmark Performance Audit (PDF Page 4)")
    if not uploaded_perf and not uploaded_pdf:
        st.info(
            "💡 Sidebar mein **Group Factsheet PDF** aur **Group Performance Excel (`ABSL Group Perf-...`)** upload karein."
        )
    else:
        if perf_sheet_used:
            st.caption(f"Auto-Detected Performance Sheet: **`{perf_sheet_used}`** | Audited Periods: `1M, 6M, 1Y, 2Y, 3Y, 4Y, 5Y, Since Inception`")
        render_summary_pills(df_perf_audit, "Audit Status")

        scheme_perf_filter = st.selectbox(
            "Filter by Group Scheme (Optional):",
            options=["All 11 Group Schemes"]
            + [f"{x['code']} — {x['name']}" for x in APPROVED_GROUP_SCHEMES],
        )
        df_perf_view = df_perf_audit.copy()
        if scheme_perf_filter != "All 11 Group Schemes":
            sel_c = scheme_perf_filter.split(" — ")[0].strip()
            df_perf_view = df_perf_view[df_perf_view["Scheme Code"] == sel_c]

        st.dataframe(
            apply_status_style(df_perf_view, ["Fund Check", "BM Check", "Audit Status"]),
            use_container_width=True,
            hide_index=True,
        )

# --- TAB 5: DURATION & YTM AUDIT ---
with tabs[4]:
    st.subheader("⏱️ Modified Duration & YTM Audit (11 Active Group Schemes)")
    if not uploaded_ytm and not uploaded_pdf:
        st.info("💡 Sidebar mein **Group Factsheet PDF** aur **Yield & Duration Report (.xlsx)** upload karein.")
    else:
        render_summary_pills(df_ytm_audit, "Audit Status")
        st.dataframe(
            apply_status_style(df_ytm_audit, ["Audit Status"]),
            use_container_width=True,
            hide_index=True,
        )

# --- TAB 6: EXPORT FULL AUDIT WORKBOOK ---
with tabs[5]:
    st.subheader("📥 Download Complete Group Factsheet Audit Report (.xlsx)")
    st.write(
        "Is Excel report mein **NAV Audit, AUM & Pie-Chart Audit, Performance Returns Audit, Duration & YTM Audit**, aur **11 Schemes ki Line-by-Line Deep Portfolio Summary** ek saath formatted sheets mein milegi."
    )

    # Build consolidated Deep Portfolio Summary across all 11 schemes for Excel Export
    deep_export_rows = []
    for sm in APPROVED_GROUP_SCHEMES:
        sfin = sm["sfin"]
        m = master_data.get(sfin)
        p = pdf_data.get(sfin)
        if not m:
            continue
        code = sm["code"]
        fname = sm["name"]

        for item in m["asset_allocation"]:
            pd_p, df_s, st_s = audit_line_item_against_pdf(
                item["Asset Category"], item["Raw Actual"], p, "asset_alloc", tolerance
            )
            deep_export_rows.append(
                {
                    "Scheme Code": code,
                    "Fund Name": fname,
                    "Section": "Asset Allocation",
                    "Line Item": item["Asset Category"],
                    "Excel Value": f"{item['Raw Actual']:.2f}%",
                    "PDF Value": pd_p,
                    "Difference": df_s,
                    "Audit Status": st_s,
                }
            )

        # 3-Way MMI rows in export
        mmi_ex_pct = next(
            (x["Raw Actual"] for x in m["asset_allocation"] if x["Asset Category"] == "MMI"), None
        )
        if mmi_ex_pct is not None and p:
            ban_v = p.get("mmi_banner_pct")
            deep_export_rows.append(
                {
                    "Scheme Code": code,
                    "Fund Name": fname,
                    "Section": "MMI Banner Check",
                    "Line Item": "MMI, Deposits, TREPS & Others (%)",
                    "Excel Value": f"{mmi_ex_pct:.2f}%",
                    "PDF Value": f"{ban_v:.2f}%" if ban_v is not None else "N/A",
                    "Difference": f"{abs(ban_v - mmi_ex_pct):.2f}%" if ban_v is not None else "N/A",
                    "Audit Status": "PASS" if (ban_v is not None and abs(ban_v - mmi_ex_pct) <= tolerance) else "MISMATCH",
                }
            )
        if m.get("mmi_in_cr") is not None and p:
            cr_v = p.get("mmi_cr_val")
            deep_export_rows.append(
                {
                    "Scheme Code": code,
                    "Fund Name": fname,
                    "Section": "MMI Crores Check",
                    "Line Item": "MMI in Rs Crores (Cell G14)",
                    "Excel Value": f"{m['mmi_in_cr']:.2f} Cr",
                    "PDF Value": f"{cr_v:.2f} Cr" if cr_v is not None else "N/A",
                    "Difference": f"{abs(cr_v - m['mmi_in_cr']):.2f} Cr" if cr_v is not None else "N/A",
                    "Audit Status": "PASS" if (cr_v is not None and abs(cr_v - m["mmi_in_cr"]) <= 0.02) else "MISMATCH",
                }
            )

        for r_item in m["ratings"]:
            pd_p, df_s, st_s = audit_line_item_against_pdf(
                r_item["Rating"], r_item["Raw Weight"], p, "rating", tolerance
            )
            deep_export_rows.append(
                {
                    "Scheme Code": code,
                    "Fund Name": fname,
                    "Section": "Rating Profile",
                    "Line Item": r_item["Rating"],
                    "Excel Value": f"{r_item['Raw Weight']:.2f}%",
                    "PDF Value": pd_p,
                    "Difference": df_s,
                    "Audit Status": st_s,
                }
            )

        for s_item in m["sectors"]:
            pd_p, df_s, st_s = audit_line_item_against_pdf(
                s_item["Sector Name"], s_item["Raw Weight"], p, "sector", tolerance
            )
            deep_export_rows.append(
                {
                    "Scheme Code": code,
                    "Fund Name": fname,
                    "Section": "Sectoral Allocation",
                    "Line Item": s_item["Sector Name"],
                    "Excel Value": f"{s_item['Raw Weight']:.2f}%",
                    "PDF Value": pd_p,
                    "Difference": df_s,
                    "Audit Status": st_s,
                }
            )

        for sec_lbl, h_list in [
            ("Corporate Debt", m["corp_debt"]),
            ("Government Securities", m["g_sec"]),
            ("Equity Holdings", m["equity"]),
        ]:
            for h_item in h_list:
                mode = "heading_total" if h_item["Is Heading"] else "holding"
                pd_p, df_s, st_s = audit_line_item_against_pdf(
                    h_item["Search Key"], h_item["Raw Weight"], p, mode, tolerance
                )
                deep_export_rows.append(
                    {
                        "Scheme Code": code,
                        "Fund Name": fname,
                        "Section": sec_lbl,
                        "Line Item": h_item["Security Description"],
                        "Excel Value": f"{h_item['Raw Weight']:.2f}%",
                        "PDF Value": pd_p,
                        "Difference": df_s,
                        "Audit Status": st_s,
                    }
                )

    df_deep_export = pd.DataFrame(deep_export_rows)

    out_buf = io.BytesIO()
    with pd.ExcelWriter(out_buf, engine="xlsxwriter") as writer:
        wb_out = writer.book
        hdr_fmt = wb_out.add_format(
            {
                "bold": True,
                "bg_color": "#c4122f",
                "font_color": "#ffffff",
                "border": 1,
            }
        )

        export_sheets = [
            ("NAV Audit", df_nav_audit),
            ("AUM & Pie Audit", df_aum_audit),
            ("Performance Audit", df_perf_audit),
            ("Duration & YTM", df_ytm_audit),
        ]
        if not df_deep_export.empty:
            export_sheets.append(("Deep Portfolio Audit", df_deep_export))

        for sh_title, df_sheet in export_sheets:
            df_sheet.to_excel(writer, sheet_name=sh_title, index=False)
            ws_out = writer.sheets[sh_title]
            for c_idx, col_name in enumerate(df_sheet.columns):
                ws_out.write(0, c_idx, col_name, hdr_fmt)
                max_len = max(
                    len(str(col_name)),
                    int(df_sheet[col_name].astype(str).map(len).max()) if not df_sheet.empty else 10,
                )
                ws_out.set_column(c_idx, c_idx, min(max_len + 4, 48))

    st.download_button(
        label="📊 Download Complete ABSLI Group Audit Workbook (.xlsx)",
        data=out_buf.getvalue(),
        file_name="ABSLI_Group_Factsheet_Complete_Audit.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
