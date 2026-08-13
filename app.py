"""BH-level performance dashboard sourced from Review Data.xlsx via SharePoint / OneDrive."""
from __future__ import annotations

from datetime import date
import io
import os
from pathlib import Path
import re
import zipfile

byte_stream = None

import pandas as pd
import requests
import streamlit as st
import altair as alt

st.set_page_config(
    page_title="Performance Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- SHAREPOINT / ONEDRIVE DIRECT LINK CONVERSION LOGIC ---
DEFAULT_SHAREPOINT_URL = "https://j2w-my.sharepoint.com/:x:/g/personal/tapas_kumar_joulestowatts_com/IQCmnlvAygLjRb8m6_mTGcFLAROUSWWAtZYjuAvW_4X12RM?e=fIs3h4"


def _convert_onedrive_url(share_url: str) -> str:
    """Convert SharePoint or OneDrive sharing URL to a direct binary download link."""
    if not share_url:
        return ""
    if "download=1" in share_url or "download.aspx" in share_url.lower():
        return share_url
    if "sharepoint.com" in share_url:
        if "?" in share_url:
            return share_url + "&download=1"
        return share_url + "?download=1"
    if "1drv.ms" in share_url:
        import base64

        b64 = base64.b64encode(share_url.encode()).decode()
        b64 = b64.rstrip("=").replace("/", "_").replace("+", "-")
        return f"https://api.onedrive.com/v1.0/shares/u!{b64}/root/content"
    return share_url


def get_excel_source():
    """Safely retrieve URL from Streamlit Secrets, local file, or default hardcoded URL."""
    try:
        if "EXCEL_URL" in st.secrets and str(st.secrets["EXCEL_URL"]).strip():
            return str(st.secrets["EXCEL_URL"]).strip()
    except Exception:
        pass

    local_file = Path(__file__).parent / "Review Data.xlsx"
    if local_file.exists():
        return local_file

    return DEFAULT_SHAREPOINT_URL


@st.cache_data(ttl=300, show_spinner="☁️ Fetching live Review Data.xlsx from SharePoint…")
def fetch_excel_bytes(url: str) -> bytes:
    """Fetch remote Excel binary bytes via HTTP GET request."""
    direct_link = _convert_onedrive_url(url)
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            " (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept": (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,"
            " application/vnd.ms-excel, */*"
        ),
    }
    r = requests.get(direct_link, headers=headers, timeout=60, allow_redirects=True)
    r.raise_for_status()

    content_type = r.headers.get("Content-Type", "").lower()
    if (
        "html" in content_type
        or r.content.startswith(b"<!DOCTYPE")
        or r.content.startswith(b"<html")
        or r.content.startswith(b"{\"")
    ):
        raise ValueError(
            "SharePoint redirected to an HTML login page instead of providing binary file bytes. Verify link permissions."
        )

    return r.content


LAKH = 100_000
REPORT_MONTHS = ["Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26"]
COST_MONTHS = REPORT_MONTHS[:4]
DOMAIN_ORDER = ["Captive", "Services", "ITES"]
SHEET_COLUMNS = {
    "Demand": ["company_name", "no_of_opening", "Month", "BH", "Domain1"],
    "Submissions": ["client", "Month", "BH", "Domain1"],
    "Interviews": ["company_name", "Month", "BH", "Domain1"],
    "Selections": ["company_name", "po", "margin", "Month", "BH", "Domain1"],
    "Onboarding": ["display_date", "p_o_value", "margin", "company_name", "Month", "BH", "Domain1"],
    "Exit": ["p_o_value", "margin", "company_name", "Month", "BH", "Domain1"],
    "Exit in Progress": ["p_o_value", "margin", "company_name", "Month", "BH", "Domain1"],
    "OB Pipeline": ["display_date", "p_o_value", "margin", "Company_name", "Month", "BH", "Domain1"],
    "Active Head Count": ["display_date", "p_o_value", "margin", "company_name", "Month", "BH", "Domain1"],
    "Contract Closure Rawa Data": ["Impacted Headcount", "PO Value(MRR Impact)", "Key Account names", "Business Head", "Final Status (As of today)"],
    "ORG Mapping": ["Client", "Domain", "Business Head"],
}


@st.cache_data(ttl=300, show_spinner="Parsing workbook sheets…")
def load_data(file_source) -> dict[str, pd.DataFrame]:
    """Read Excel buffer or local file path into Pandas DataFrames."""
    book = pd.ExcelFile(file_source, engine="openpyxl")
    data: dict[str, pd.DataFrame] = {}
    for sheet in book.sheet_names:
        if sheet == "Signed Clients Data":
            continue
        frame = pd.read_excel(file_source, sheet_name=sheet, usecols=SHEET_COLUMNS.get(sheet), engine="openpyxl")
        frame.columns = [str(c).strip() for c in frame.columns]
        first = frame.columns[0]
        frame = frame[frame[first].astype(str).str.strip().str.lower().ne(first.lower())].copy()
        data[sheet] = frame
    data["Signed Clients Data"] = read_signed_clients(file_source)
    data["Cost Parsed"] = read_cost(file_source)
    return data


def read_signed_clients(file_source) -> pd.DataFrame:
    """Unpivot monthly HC/PO blocks in Signed Clients Data."""
    raw = pd.read_excel(file_source, sheet_name="Signed Clients Data", header=None, engine="openpyxl")
    months = raw.iloc[0].ffill()
    labels = raw.iloc[1]
    rows = raw.iloc[2:].copy()
    result = []
    for col in range(7, raw.shape[1]):
        month = str(months.iloc[col]).strip()
        measure = str(labels.iloc[col]).strip().upper()
        if re.fullmatch(r"[A-Z][a-z]{2}'\d{2}", month) and measure in {"HC", "PO", "MARGIN"}:
            result.append(pd.DataFrame({
                "client": rows.iloc[:, 0].astype(str).str.strip(),
                "signed_month": rows.iloc[:, 3].astype(str).str.strip(),
                "bh": rows.iloc[:, 6].astype(str).str.strip(),
                "month": month,
                "measure": measure,
                "value": pd.to_numeric(rows.iloc[:, col], errors="coerce").fillna(0),
            }))
    long = pd.concat(result, ignore_index=True)
    return long.pivot_table(index=["client", "signed_month", "bh", "month"], columns="measure", values="value", aggfunc="sum", fill_value=0).reset_index()


def read_cost(file_source) -> pd.DataFrame:
    """Read stacked Delivery Cost and Total Cost blocks."""
    raw = pd.read_excel(file_source, sheet_name="Cost", header=None, engine="openpyxl")
    section = None
    headers: list[str] = []
    records = []
    for _, row in raw.iterrows():
        first = str(row.iloc[0]).strip()
        if first in {"Delivery Cost", "Total Cost"}:
            section = first
            headers = [str(x).strip() for x in row.iloc[1:]]
            continue
        if not section or not first or first.lower() == "nan":
            continue
        for col, month in enumerate(headers, start=1):
            if re.fullmatch(r"[A-Z][a-z]{2}'\d{2}", month):
                records.append({"bh": first, "month": month, "cost_type": section, "cost": pd.to_numeric(row.iloc[col], errors="coerce")})
    return pd.DataFrame(records).dropna(subset=["cost"])


# Safe data loading logic
DATA = {}
source = get_excel_source()

try:
    if isinstance(source, Path):
        DATA = load_data(source)
    else:
        bytes_data = fetch_excel_bytes(source)
        DATA = load_data(io.BytesIO(bytes_data))
except (ValueError, zipfile.BadZipFile, requests.RequestException, Exception) as e:
    st.sidebar.error(f"SharePoint Sync Warning: {e}")
    uploaded = st.sidebar.file_uploader("Upload Review Data.xlsx directly", type=["xlsx"])
    if uploaded:
        DATA = load_data(uploaded)
    else:
        st.info("Please upload `Review Data.xlsx` via the sidebar to load the dashboard.")
        st.stop()


def clean_text(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.strip()


def month_options() -> list[str]:
    return REPORT_MONTHS


def standardized(sheet: str, client_col: str, date_col: str | None = None) -> pd.DataFrame:
    src = DATA.get(sheet, pd.DataFrame()).copy()
    if src.empty:
        return pd.DataFrame(columns=["bh", "domain", "month", "client", "po", "margin", "display_date"])
    out = pd.DataFrame({
        "bh": clean_text(src.get("BH", pd.Series("", index=src.index))),
        "domain": clean_text(src.get("Domain1", src.get("Domain", pd.Series("", index=src.index)))),
        "month": clean_text(src.get("Month", pd.Series("", index=src.index))),
        "client": clean_text(src.get(client_col, pd.Series("", index=src.index))),
        "po": pd.to_numeric(src.get("p_o_value", src.get("po", pd.Series(0, index=src.index))), errors="coerce").fillna(0),
        "margin": pd.to_numeric(src.get("margin", pd.Series(0, index=src.index)), errors="coerce").fillna(0),
    })
    out["display_date"] = pd.to_datetime(src.get(date_col, pd.Series(pd.NaT, index=src.index)), errors="coerce") if date_col else pd.NaT
    return out[out.month.str.fullmatch(r"[A-Z][a-z]{2}'\d{2}")].copy()


def scoped(frame: pd.DataFrame, bhs: list[str], domains: list[str], month: str | None = None) -> pd.DataFrame:
    if not bhs:
        result = frame[frame.bh.ne("")]
    else:
        named_bhs = [name for name in bhs if name != "Other BH"]
        result = frame[frame.bh.isin(named_bhs)]
        if "Other BH" in bhs:
            result = pd.concat([result, frame[frame.bh.ne("") & ~frame.bh.isin(BHS)]], ignore_index=True)
    if domains:
        result = result[result.domain.isin(domains)]
    return result if month is None else result[result.month.eq(month)]


def bh_mask(series: pd.Series, selected_bhs: list[str]) -> pd.Series:
    names = [name for name in selected_bhs if name != "Other BH"]
    mask = clean_text(series).isin(names)
    if "Other BH" in selected_bhs:
        mask |= clean_text(series).ne("") & ~clean_text(series).isin(BHS)
    return mask


def total(frame: pd.DataFrame) -> tuple[int, float, float]:
    return len(frame), frame.po.sum() / LAKH, frame.margin.sum() / LAKH


def sort_clients_by_domain(frame: pd.DataFrame, domain_column: str = "domain", client_column: str = "client") -> pd.DataFrame:
    if frame.empty or domain_column not in frame.columns:
        return frame
    result = frame.copy()
    normalized = clean_text(result[domain_column])
    rank = normalized.str.casefold().map({name.casefold(): i for i, name in enumerate(DOMAIN_ORDER)}).fillna(len(DOMAIN_ORDER))
    result["_domain_rank"] = rank
    result["_domain_name"] = normalized
    sort_columns = ["_domain_rank", "_domain_name"]
    if client_column in result.columns:
        sort_columns.append(client_column)
    return result.sort_values(sort_columns, kind="stable").drop(columns=["_domain_rank", "_domain_name"])


def lakh_format(frame: pd.DataFrame, columns: list[str]) -> pd.io.formats.style.Styler:
    formats = {column: "{:.2f}" for column in columns if column in frame.columns}
    formats.update({column: "{:.0f}" for column in frame.columns if column in {"HC", "Demand", "Submissions", "Interviews", "Selections"}})
    return frame.style.format(formats, na_rep="—").set_properties(**{"text-align": "center"}).set_table_styles([{"selector": "th", "props": [("text-align", "center")]}])


def fixed_percent_chart(frame: pd.DataFrame, value_columns: list[str]) -> alt.Chart:
    chart_data = frame.reset_index(names="Month").melt("Month", value_columns, var_name="Metric", value_name="Percentage")
    return alt.Chart(chart_data).mark_line(point=True, strokeWidth=3).encode(
        x=alt.X("Month:N", sort=REPORT_MONTHS, title=None, axis=alt.Axis(labelAngle=0)),
        y=alt.Y("Percentage:Q", title="Percentage (%)", scale=alt.Scale(zero=False)),
        color=alt.Color("Metric:N", legend=alt.Legend(title=None)),
        tooltip=[alt.Tooltip("Month:N"), alt.Tooltip("Metric:N"), alt.Tooltip("Percentage:Q", format=".2f")],
    ).properties(height=280)


def kpi(label: str, value: str, sub: str = "", tone: str = "") -> None:
    st.markdown(f"<div class='kpi {tone}'><small>{label}</small><b>{value}</b><span>{sub}</span></div>", unsafe_allow_html=True)


st.markdown("""<style>
.stApp{background:#f4f8fc;color:#12324e}.block-container{max-width:1480px;padding-top:1.4rem}
.hero{background:linear-gradient(135deg,#0d2f4f,#1d5fa7);color:white;border-radius:14px;padding:22px 28px;margin-bottom:18px}.hero h1{margin:0;font-size:26px}.hero p{color:#dcecf9;margin:6px 0 0}
.title{font-size:18px;font-weight:850;color:#0d2f4f;margin:6px 0 14px}.subhead{font-size:15px;font-weight:850;color:#0d2f4f;margin:25px 0 6px}
.kpi{background:white;border:1px solid #c5ddec;border-radius:13px;padding:15px;min-height:108px}.kpi.good{background:#e6f2fc}.kpi.warn{background:#edf5fc}.kpi.risk{background:#e1eef9}.kpi small{display:block;color:#537089;font-weight:800;font-size:11px;text-transform:uppercase}.kpi b{display:block;color:#0d2f4f;font-size:25px;margin:5px 0}.kpi span{font-size:12px;color:#486276}
.callout{background:white;border-left:5px solid #1d5fa7;border-radius:9px;padding:13px 15px;font-size:12px;margin:12px 0}.empty{background:white;border:1px dashed #b7d4ee;border-radius:10px;padding:30px;color:#607d94;text-align:center}
div[data-testid="stTabs"] [data-baseweb="tab-list"]{gap:10px;border-bottom:1px solid #c5ddec;padding-bottom:12px}div[data-testid="stTabs"] button[role="tab"]{background:white!important;border:1px solid #c5ddec!important;border-radius:8px!important;color:#0d2f4f!important;font-weight:800!important;padding:9px 14px!important}div[data-testid="stTabs"] button[role="tab"] p{color:#0d2f4f!important}div[data-testid="stTabs"] button[role="tab"][aria-selected="true"]{background:#1d5fa7!important;border-color:#1d5fa7!important}div[data-testid="stTabs"] button[role="tab"][aria-selected="true"] p{color:white!important}div[data-testid="stTabs"] [data-baseweb="tab-highlight"]{display:none!important}
div[data-testid="stButton"] button{background:#1d5fa7!important;color:#fff!important;border:1px solid #0d2f4f!important;font-weight:800!important}
div[data-testid="stDataFrame"] td,div[data-testid="stDataFrame"] th{text-align:center!important}
</style>""", unsafe_allow_html=True)

months = month_options()
current = "Aug'26"
mapping = DATA["ORG Mapping"].rename(columns={"Business Head": "bh", "Domain": "domain", "Client": "client"})
BHS = sorted(set(clean_text(mapping.bh)) | set(clean_text(DATA["Onboarding"].BH)))
BHS = [x for x in BHS if x]

with st.sidebar:
    st.header("Dashboard filters")
    bh_choice = st.selectbox("Business Head", ["Overall BH", *BHS, "Other BH"])
    bh = BHS if bh_choice == "Overall BH" else [bh_choice]
    domains = sorted(clean_text(mapping.loc[clean_text(mapping.bh).eq(bh_choice), "domain"]).unique()) if bh_choice not in {"Overall BH", "Other BH"} else sorted(clean_text(mapping.domain).unique())
    domain_choice = st.selectbox("Domain", ["All", *domains])
    domain = [] if domain_choice == "All" else [domain_choice]
    selected_month = st.selectbox("Month", months, index=months.index(current))

ob = standardized("Onboarding", "company_name", "display_date")
ex = standardized("Exit", "company_name")
pipe = standardized("OB Pipeline", "Company_name", "display_date")
exit_pipe = standardized("Exit in Progress", "company_name")
active = standardized("Active Head Count", "company_name", "display_date")
demand = standardized("Demand", "company_name")
subs = standardized("Submissions", "client")
interviews = standardized("Interviews", "company_name")
selections = standardized("Selections", "company_name")

ob_m, ex_m = scoped(ob, bh, domain, selected_month), scoped(ex, bh, domain, selected_month)
pipe_m, exit_pipe_m = scoped(pipe, bh, domain, selected_month), scoped(exit_pipe, bh, domain, selected_month)
is_current = selected_month == current
pipe_effective = pipe_m if is_current else pipe_m.iloc[0:0]
exit_pipe_effective = exit_pipe_m if is_current else exit_pipe_m.iloc[0:0]
ob_hc, ob_po, ob_margin = total(ob_m); ex_hc, ex_po, ex_margin = total(ex_m)
pipe_hc, pipe_po, pipe_margin = total(pipe_effective); ep_hc, ep_po, ep_margin = total(exit_pipe_effective)
net_hc, net_po, net_margin = ob_hc - ex_hc, ob_po - ex_po, ob_margin - ex_margin
proj_hc, proj_po, proj_margin = ob_hc + pipe_hc, ob_po + pipe_po, ob_margin + pipe_margin
exit_proj_hc, exit_proj_po, exit_proj_margin = ex_hc + ep_hc, ex_po + ep_po, ex_margin + ep_margin
closure_source = DATA["Contract Closure Rawa Data"].copy().rename(columns={"Business Head": "bh", "PO Value(MRR Impact)": "PO", "Final Status (As of today)": "Status"})
closure_source = closure_source[bh_mask(closure_source.bh, bh)]
closure_pending = closure_source[clean_text(closure_source.Status).str.contains("pending", case=False, na=False)]

st.markdown("<div class='hero'><h1>Business Head Bizz Review Dashboard</h1><p>BH-level executive view · use the sidebar to change Business Head, Domain and Month</p></div>", unsafe_allow_html=True)
p1, p2, p3 = st.tabs(["Page 1 · Executive & Baseline", "Page 2 · Funnel, Accounts & Margin", "Page 3 · Economics, Closures & Signed Clients"])

with p1:
    st.markdown("<div class='title'>Executive Summary</div>", unsafe_allow_html=True)
    cards = st.columns(5)
    active_bh = scoped(active, bh, domain)
    ahc, apo, amargin = total(active_bh)
    overdue = pipe_effective[(pipe_effective.display_date.dt.date < date.today()) & (pipe_effective.display_date.dt.strftime("%b'%y") == selected_month)]
    oh, op, om = total(overdue)
    values = [("Baseline Book", f"{ahc} HC", f"₹{apo:.2f}L PO", "good"), (f"{selected_month} OB Projection", f"₹{proj_po:.2f}L", f"{proj_hc} HC | ₹{proj_margin:.2f}L margin", "good"), (f"{selected_month} Net Projection", f"₹{proj_po-exit_proj_po:.2f}L", f"{proj_hc-exit_proj_hc} HC | ₹{proj_margin-exit_proj_margin:.2f}L margin", "good"), ("Contract Extension Pending", f"₹{pd.to_numeric(closure_pending.PO, errors='coerce').fillna(0).sum()/LAKH:.2f}L", f"{len(closure_pending)} HC", "warn"), (f"Onboarding Overdue · {selected_month}", f"₹{op:.2f}L", f"{oh} HC | ₹{om:.2f}L margin", "risk")]
    for col, v in zip(cards, values):
        with col: kpi(*v)
    st.markdown(f"<div class='callout'><b>Onboarding overdue:</b> {oh} HC · ₹{op:.2f}L PO · ₹{om:.2f}L margin. Overdue records are OB Pipeline display dates before today within {selected_month}.</div>", unsafe_allow_html=True)
    st.markdown("<div class='subhead'>Active Headcount / Baseline Business Book</div>", unsafe_allow_html=True)
    baseline = active_bh.groupby(["client", "domain"], as_index=False).agg(HC=("client", "size"), **{"PO (L)": ("po", lambda x: x.sum()/LAKH), "Margin (L)": ("margin", lambda x: x.sum()/LAKH)})
    baseline["Margin / PO %"] = (baseline["Margin (L)"] / baseline["PO (L)"].where(baseline["PO (L)"] != 0) * 100).round(2)
    st.dataframe(lakh_format(sort_clients_by_domain(baseline), ["PO (L)", "Margin (L)", "Margin / PO %"]), use_container_width=True, hide_index=True, height=360)

with p2:
    st.markdown("<div class='title'>Funnel + Account Performance</div>", unsafe_allow_html=True)
    dem = scoped(demand, bh, domain, selected_month)
    openings = pd.to_numeric(DATA["Demand"].get("no_of_opening", 0), errors="coerce").fillna(0)
    demand_count = openings.loc[dem.index].sum()
    funnel = st.columns(5)
    for col, v in zip(funnel, [(f"Demand · {selected_month}", f"{demand_count:,.0f}"), (f"Submissions · {selected_month}", str(len(scoped(subs,bh,domain,selected_month)))), (f"Interviews · {selected_month}", str(len(scoped(interviews,bh,domain,selected_month)))), (f"Selections · {selected_month}", str(len(scoped(selections,bh,domain,selected_month))), "Each row = one selection"), (f"Gross Margin · {selected_month}", f"₹{ob_margin:.2f}L")]):
        with col: kpi(*v)
    onboarding_cards = st.columns(3)
    for col, v in zip(onboarding_cards, [
        (f"MTD OB · {selected_month}", f"{ob_hc} HC", f"₹{ob_po:.2f}L PO | ₹{ob_margin:.2f}L margin", "good"),
        (f"Projected OB · {selected_month}", f"{proj_hc} HC", f"₹{proj_po:.2f}L PO | ₹{proj_margin:.2f}L margin", "good"),
        (f"Projected Net · {selected_month}", f"{proj_hc-exit_proj_hc} HC", f"₹{proj_po-exit_proj_po:.2f}L PO | ₹{proj_margin-exit_proj_margin:.2f}L margin", "good"),
    ]):
        with col: kpi(*v)
    def client_count(source: pd.DataFrame, name: str) -> pd.DataFrame:
        return source.groupby(["domain", "client"], as_index=False).size().rename(columns={"size": name})
    client_funnel = client_count(dem, "Demand")
    for source, name in [(scoped(subs,bh,domain,selected_month), "Submissions"), (scoped(interviews,bh,domain,selected_month), "Interviews"), (scoped(selections,bh,domain,selected_month), "Selections")]:
        client_funnel = client_funnel.merge(client_count(source, name), on=["domain", "client"], how="outer")
    onboarding_client = ob_m.groupby(["domain", "client"], as_index=False).agg(**{"Onboarding HC": ("client", "size"), "PO": ("po", "sum"), "Margin": ("margin", "sum")})
    account = client_funnel.merge(onboarding_client, on=["domain", "client"], how="outer").fillna(0)
    demand_by_client = dem.groupby(["domain", "client"], as_index=False).agg(Demand=("client", "size"))
    demand_openings = DATA["Demand"].loc[dem.index].copy(); demand_openings["openings"] = pd.to_numeric(demand_openings["no_of_opening"], errors="coerce").fillna(0)
    demand_openings["domain"] = dem.domain; demand_openings["client"] = dem.client
    demand_by_client = demand_openings.groupby(["domain", "client"], as_index=False).openings.sum().rename(columns={"openings":"Demand"})
    account = account.drop(columns=["Demand"], errors="ignore").merge(demand_by_client, on=["domain", "client"], how="outer").fillna(0)
    account["PO"] = pd.to_numeric(account["PO"], errors="coerce").fillna(0.0)
    account["Margin"] = pd.to_numeric(account["Margin"], errors="coerce").fillna(0.0)
    account["PO (L)"] = (account.pop("PO") / LAKH).astype(float).round(2)
    account["Margin (L)"] = (account.pop("Margin") / LAKH).astype(float).round(2)
    account["Margin / PO %"] = (account["Margin (L)"] / account["PO (L)"].where(account["PO (L)"] != 0) * 100).round(2)
    st.dataframe(lakh_format(sort_clients_by_domain(account), ["PO (L)", "Margin (L)", "Margin / PO %"]), use_container_width=True, hide_index=True, height=320)
    st.markdown("<div class='subhead'>Margin Trend MoM</div>", unsafe_allow_html=True)
    trend_source = pd.concat([scoped(ob, bh, domain), scoped(ex, bh, domain)], ignore_index=True)
    client_choices = ["Grand Total", *sorted(x for x in trend_source.client.unique() if x)]
    trend_client = st.selectbox("Client", client_choices, key="margin_client")
    history=[]
    for m in REPORT_MONTHS:
        onboarding_x = scoped(ob,bh,domain,m)
        if trend_client != "Grand Total": onboarding_x = onboarding_x[onboarding_x.client.eq(trend_client)]
        h,p,mg=total(onboarding_x)
        history.append({"Month":m,"Margin %": round(mg/p*100,1) if p else 0})
    trend=pd.DataFrame(history).set_index("Month")
    margin_chart, margin_comment = st.columns(2)
    with margin_chart:
        st.altair_chart(fixed_percent_chart(trend, ["Margin %"]), use_container_width=True)
    with margin_comment:
        values_text = " → ".join(f"{value:.2f}%" for value in trend["Margin %"])
        st.markdown(f"<div class='empty'><h3 style='color:#0d2f4f;margin-top:0'>{trend_client}</h3><p><b>{selected_month} margin: {trend.loc[selected_month, 'Margin %']:.2f}%</b></p><p>Margin trend across Apr'26–Aug'26: {values_text}</p></div>", unsafe_allow_html=True)
    activity_clients = set()
    for report_month in REPORT_MONTHS:
        for source in (ob, ex, demand, subs, interviews, selections):
            activity_clients.update(scoped(source, bh, domain, report_month).client)
    active_clients = activity_clients
    org_scope = mapping[bh_mask(mapping.bh, bh)]
    org_scope = org_scope.loc[clean_text(org_scope.domain).isin(domain)]
    mapped_clients = set(clean_text(org_scope.client)) - {""}
    numeric_clients = set()
    for source in (ob, ex, pipe, exit_pipe, active):
        client_data = scoped(source, bh, domain)
        numeric_clients.update(client_data.loc[(client_data.po != 0) | (client_data.margin != 0), "client"])
    client_universe = mapped_clients | {x for x in numeric_clients if x}
    no_move = sort_clients_by_domain(
        org_scope.loc[clean_text(org_scope.client).isin(client_universe - active_clients), ["domain", "client"]].drop_duplicates()
    )
    st.markdown("<div class='subhead'>No-Movement Accounts</div>", unsafe_allow_html=True)
    if no_move.empty:
        st.write("All mapped accounts have activity.")
    else:
        st.dataframe(no_move, use_container_width=True, hide_index=True, height=220)

with p3:
    st.markdown("<div class='title'>PO Bucket Distribution</div>", unsafe_allow_html=True)
    bucket_base = active_bh.groupby(["domain", "client"], as_index=False).agg(HC=("client", "size"), PO=("po", "sum"), Margin=("margin", "sum"))
    bucket_base["PO (L)"] = bucket_base.pop("PO") / LAKH
    bucket_base["Margin (L)"] = bucket_base.pop("Margin") / LAKH
    bucket_base["Margin / PO %"] = (bucket_base["Margin (L)"] / bucket_base["PO (L)"].where(bucket_base["PO (L)"] != 0) * 100).round(2)
    bucket_rules = [("0-10L", 0, 10), ("10-20L", 10, 20), ("20-50L", 20, 50), ("50-100L", 50, 100), ("100L+", 100, float("inf"))]
    if "po_bucket_view" not in st.session_state:
        st.session_state.po_bucket_view = "0-10L"
    for row in (bucket_rules[:3], bucket_rules[3:]):
        for col, (name, low, high) in zip(st.columns(len(row)), row):
            rows = bucket_base[(bucket_base["PO (L)"] >= low) & (bucket_base["PO (L)"] < high)]
            with col:
                if st.button(name, key=f"po_bucket_{name}", use_container_width=True):
                    st.session_state.po_bucket_view = name
                kpi(name, f"{len(rows)} ACCOUNTS", f"Total PO: ₹{rows['PO (L)'].sum():.2f}L · click title for clients")
    selected_bucket = next(rule for rule in bucket_rules if rule[0] == st.session_state.po_bucket_view)
    _, low, high = selected_bucket
    bucket_raw = bucket_base[(bucket_base["PO (L)"] >= low) & (bucket_base["PO (L)"] < high)]
    st.caption(f"Client raw data: {st.session_state.po_bucket_view}")
    st.dataframe(lakh_format(sort_clients_by_domain(bucket_raw), ["PO (L)", "Margin (L)", "Margin / PO %"]), use_container_width=True, hide_index=True, height=260)
    st.markdown("<div class='title'>Business Economics / ROI</div>", unsafe_allow_html=True)
    costs = DATA["Cost Parsed"]
    economic=[]
    for m in COST_MONTHS:
        o=scoped(ob,bh,domain,m); e=scoped(ex,bh,domain,m); _,_,gm=total(o); nm=gm-total(e)[2]
        delivery=costs[bh_mask(costs.bh, bh) & (costs.month==m) & (costs.cost_type=="Delivery Cost")].cost.sum()
        total_cost=costs[bh_mask(costs.bh, bh) & (costs.month==m) & (costs.cost_type=="Total Cost")].cost.sum()
        economic.append({"Month":m,"Gross Margin (L)":gm,"Net Margin (L)":nm,"Delivery Cost (L)":delivery,"Total Cost (L)":total_cost,"GM / Delivery Cost %":round(gm/delivery*100,1) if delivery else 0,"Net Margin / Total Cost %":round(nm/total_cost*100,1) if total_cost else 0})
    econ=pd.DataFrame(economic).set_index("Month")
    economics_table = econ.T.rename_axis("Metric").reset_index()
    economics_style = economics_table.style.format({month: "{:.2f}" for month in COST_MONTHS}, na_rep="—")
    for metric in ("GM / Delivery Cost %", "Net Margin / Total Cost %"):
        mask = economics_table["Metric"].eq(metric)
        for month in COST_MONTHS:
            economics_style = economics_style.format({month: "{:.2f}%"}, subset=pd.IndexSlice[mask, [month]])
    st.dataframe(economics_style, use_container_width=True, hide_index=True)
    st.altair_chart(fixed_percent_chart(econ, ["GM / Delivery Cost %", "Net Margin / Total Cost %"]), use_container_width=True)
    st.markdown("<div class='subhead'>Contract Closure</div>", unsafe_allow_html=True)
    closure=DATA["Contract Closure Rawa Data"].copy().rename(columns={"Business Head":"bh","Key Account names":"Client","PO Value(MRR Impact)":"PO"})
    closure=closure[bh_mask(closure.bh, bh)].copy(); closure["PO (L)"]=pd.to_numeric(closure["PO"],errors="coerce").fillna(0)/LAKH
    closure["Status"]=clean_text(closure["Final Status (As of today)"])
    closure = closure.merge(mapping[["client", "domain"]], left_on="Client", right_on="client", how="left")
    if domain:
        closure = closure[clean_text(closure.domain).isin(domain)]
    pending = closure[closure.Status.str.contains("pending", case=False, na=False)]
    not_extended = closure[closure.Status.str.contains("not extended|will not", case=False, regex=True, na=False)]
    extended = closure[closure.Status.str.contains("extended", case=False, na=False) & ~closure.index.isin(not_extended.index)]
    closure_views = {"Closure Book": closure, "Confirmation Pending": pending, "Not Extended": not_extended, "Contract Extended": extended}
    if "closure_view" not in st.session_state:
        st.session_state.closure_view = "Closure Book"
    card_cols = st.columns(4)
    for col, (name, rows, tone) in zip(card_cols, [("Closure Book", closure, ""), ("Confirmation Pending", pending, "warn"), ("Not Extended", not_extended, "risk"), ("Contract Extended", extended, "good")]):
        with col:
            if st.button(name, key=f"closure_{name}", use_container_width=True):
                st.session_state.closure_view = name
            kpi(name, f"₹{rows['PO (L)'].sum():.2f}L", f"{len(rows)} HC · click title to view raw data", tone)
    st.caption(f"Raw data: {st.session_state.closure_view}")
    closure_raw = closure_views[st.session_state.closure_view]
    st.dataframe(lakh_format(sort_clients_by_domain(closure_raw[["domain", "Client", "Status", "PO (L)"]]), ["PO (L)"]), use_container_width=True, hide_index=True, height=260)
    st.markdown("<div class='subhead'>Signed Clients — Separate from operational activity</div>", unsafe_allow_html=True)
    signed = DATA["Signed Clients Data"].copy()
    signed_months = ["Jan'26", "Feb'26", "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26"]
    selected_date = pd.to_datetime(selected_month, format="%b'%y")
    available_signed = [m for m in signed_months if pd.to_datetime(m, format="%b'%y") < selected_date]
    signed_display_month = available_signed[-1] if available_signed else signed_months[0]
    signed_month = signed[signed.month == signed_display_month]
    total_signed=signed_month[["HC","PO"]].sum(); first_time=signed_month[clean_text(signed_month.signed_month)==signed_display_month].copy(); first_time["PO (L)"]=first_time.PO/LAKH
    a,b=st.columns(2)
    if "signed_view" not in st.session_state:
        st.session_state.signed_view = "All Active"
    with a:
        if st.button("Active Signed Clients", key="signed_all", use_container_width=True): st.session_state.signed_view = "All Active"
        kpi(f"Active Signed · {signed_display_month}", f"{int(total_signed.HC)} HC", f"₹{total_signed.PO/LAKH:.2f}L PO · click title for raw data", "good")
    with b:
        if st.button("First-Time Signed", key="signed_first", use_container_width=True): st.session_state.signed_view = "First-Time Signed"
        kpi(f"First Signed · {signed_display_month}", f"{len(first_time)} accounts", "Click title for raw data", "warn")
    signed_raw = signed_month.copy() if st.session_state.signed_view == "All Active" else first_time
    signed_raw["PO (L)"] = signed_raw.PO / LAKH
    st.caption(f"Raw data: {st.session_state.signed_view}")
    st.dataframe(lakh_format(signed_raw[["client", "signed_month", "HC", "PO (L)"]].sort_values("client"), ["PO (L)"]), use_container_width=True, hide_index=True, height=260)
