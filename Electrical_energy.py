import base64
import io
import re
from datetime import datetime
from pathlib import PurePosixPath

import pandas as pd
import plotly.express as px
import requests
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="ASAHI KOSEI", layout="wide")
st.set_page_config(page_title="NEXUS | Electrical Energy Monitoring", page_icon="⚡", layout="wide")

# --------------------------- CONFIG & THEME ---------------------------
st.markdown("""
<style>
.stApp {background: linear-gradient(135deg,#07111f 0%,#0b1b2d 55%,#07111f 100%); color:#e8f2ff;}
[data-testid="stSidebar"] {background:#0a1728;}
h1,h2,h3 {color:#e8f6ff;}
div[data-testid="stMetric"] {background:#10243a; border:1px solid #164e70; padding:14px; border-radius:12px;}
div[data-testid="stMetric"] label {color:#9ccce5;}
.stButton>button {background:#087eaa;color:white;border:0;border-radius:8px;}
small, .stCaption {color:#9bb4c9 !important;}
</style>
""", unsafe_allow_html=True)

st.title("⚡ NEXUS")
st.caption("ELECTRICAL ENERGY MONITORING SYSTEM  |  MULTI-METER HISTORICAL DASHBOARD")

REQUIRED_COLUMNS = [
    "Meter", "DT", "L1(A)", "L2(A)", "L3(A)", "L1(V)", "L2(V)", "L3(V)",
    "L12(V)", "L23(V)", "L31(V)", "Freq", "L1(W)", "L2(W)", "L3(W)",
    "PFAvg", "Energy(kWH)"
]
NUMERIC_COLUMNS = [
    "L1(A)", "L2(A)", "L3(A)", "L1(V)", "L2(V)", "L3(V)",
    "L12(V)", "L23(V)", "L31(V)", "Freq", "L1(W)", "L2(W)",
    "L3(W)", "PFAvg", "Energy(kWH)"
]
SHEET_HEADERS = ["RecordDate"] + REQUIRED_COLUMNS

def get_config():
    try:
        cfg = st.secrets["github"]
        return {
            "token": cfg["token"],
            "owner": cfg["owner"],
            "repo": cfg["repo"],
            "branch": cfg.get("branch", "main"),
            "workbook_path": cfg.get("workbook_path", "data/NEXUS_Energy.xlsx"),
            "raw_folder": cfg.get("raw_folder", "data/Raw_Data"),
        }
    except Exception:
        return None

def gh_headers(token, raw=False):
    h = {
        "Authorization": f"Bearer {token}",
        "X-GitHub-Api-Version": "2022-11-28",
        "Accept": "application/vnd.github.raw" if raw else "application/vnd.github+json",
    }
    return h

def gh_url(cfg, path):
    safe_path = "/".join(requests.utils.quote(p, safe="") for p in path.split("/"))
    return f"https://api.github.com/repos/{cfg['owner']}/{cfg['repo']}/contents/{safe_path}"

def github_get_file(cfg, path):
    url = gh_url(cfg, path)
    r = requests.get(url, headers=gh_headers(cfg["token"]), params={"ref": cfg["branch"]}, timeout=90)
    if r.status_code == 404:
        return None, None
    r.raise_for_status()
    meta = r.json()
    sha = meta.get("sha")
    content = meta.get("content", "")
    if content.strip():
        return base64.b64decode(content), sha
    # GitHub's Contents API uses the raw media type for larger files.
    raw_r = requests.get(url, headers=gh_headers(cfg["token"], raw=True),
                         params={"ref": cfg["branch"]}, timeout=180)
    raw_r.raise_for_status()
    return raw_r.content, sha

def github_put_file(cfg, path, data, message, sha=None):
    payload = {
        "message": message,
        "content": base64.b64encode(data).decode("ascii"),
        "branch": cfg["branch"],
    }
    if sha:
        payload["sha"] = sha
    r = requests.put(gh_url(cfg, path), headers=gh_headers(cfg["token"]),
                     json=payload, timeout=180)
    if r.status_code not in (200, 201):
        raise RuntimeError(f"GitHub API error {r.status_code}: {r.text[:500]}")
    return r.json()

def parse_date_from_filename(filename):
    match = re.search(r"(?<!\d)(20\d{6})(?!\d)", filename)
    if not match:
        return None
    try:
        return datetime.strptime(match.group(1), "%Y%m%d").date()
    except ValueError:
        return None

def read_energy_csv(uploaded_file):
    raw = uploaded_file.getvalue()
    last_error = None
    for encoding in ("utf-8-sig", "cp1252", "latin1"):
        try:
            df = pd.read_csv(io.BytesIO(raw), encoding=encoding)
            break
        except Exception as exc:
            last_error = exc
    else:
        raise ValueError(f"CSV tidak dapat dibaca: {last_error}")

    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError("Kolum tidak lengkap: " + ", ".join(missing))

    df = df[REQUIRED_COLUMNS].copy()
    df["Meter"] = pd.to_numeric(df["Meter"], errors="coerce")
    df = df[df["Meter"].isin([1, 2, 3])].copy()
    for col in NUMERIC_COLUMNS:
        if col != "Meter":
            df[col] = pd.to_numeric(df[col], errors="coerce")
    df["DT"] = df["DT"].astype(str).str.strip()
    df = df[df["DT"].ne("") & df["DT"].ne("nan")]
    return df, raw

def make_workbook_bytes(existing_bytes, dated_frames):
    if existing_bytes:
        wb = load_workbook(io.BytesIO(existing_bytes))
    else:
        wb = Workbook()
        if wb.active:
            wb.remove(wb.active)

    added_counts = {}
    for record_date, df in dated_frames:
        month_key = record_date.strftime("%Y%m")
        for meter in (1, 2, 3):
            sheet_name = f"MSB{meter}_{month_key}"
            meter_df = df[df["Meter"] == meter]
            if meter_df.empty:
                continue

            if sheet_name not in wb.sheetnames:
                ws = wb.create_sheet(sheet_name)
                ws.append(SHEET_HEADERS)
                for cell in ws[1]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="123B5A")
                ws.freeze_panes = "A2"
                ws.auto_filter.ref = f"A1:{get_column_letter(len(SHEET_HEADERS))}1"
            else:
                ws = wb[sheet_name]

            # Prevent duplicate samples for the same date, meter and time.
            existing_times = set()
            if ws.max_row > 1:
                for row in ws.iter_rows(min_row=2, min_col=1, max_col=3, values_only=True):
                    if str(row[0]) == record_date.isoformat():
                        existing_times.add(str(row[2]))

            added = 0
            for row in meter_df.itertuples(index=False, name=None):
                # REQUIRED_COLUMNS order: Meter, DT, ...
                dt_value = str(row[1])
                if dt_value in existing_times:
                    continue
                ws.append([record_date.isoformat()] + list(row))
                existing_times.add(dt_value)
                added += 1

            ws.auto_filter.ref = f"A1:{get_column_letter(len(SHEET_HEADERS))}{ws.max_row}"
            added_counts[f"MSB {meter}"] = added_counts.get(f"MSB {meter}", 0) + added

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), added_counts

def load_month_data(cfg, workbook_bytes, month_key):
    wb = load_workbook(io.BytesIO(workbook_bytes), read_only=True, data_only=True)
    frames = []
    for meter in (1, 2, 3):
        sheet = f"MSB{meter}_{month_key}"
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        rows = ws.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers:
            continue
        part = pd.DataFrame(list(rows), columns=headers)
        if not part.empty:
            frames.append(part)
    wb.close()
    if not frames:
        return pd.DataFrame(columns=SHEET_HEADERS)
    return pd.concat(frames, ignore_index=True)

def signal_status(df):
    if df.empty:
        return "NO DATA"
    cols = ["L1(A)", "L2(A)", "L3(A)", "L1(V)", "L2(V)", "L3(V)",
            "L1(W)", "L2(W)", "L3(W)"]
    values = df[cols].fillna(0).abs().to_numpy()
    return "ONLINE" if (values > 0).any() else "NO SIGNAL"

cfg = get_config()

with st.sidebar:
    st.header("⚙️ NEXUS Control")
    st.write("**Data source:** GitHub")
    st.caption("Upload format: MSB_YYYYMMDD.csv")
    st.divider()
    st.write("**Meter mapping**")
    st.caption("Meter 1 → MSB 1")
    st.caption("Meter 2 → MSB 2")
    st.caption("Meter 3 → MSB 3")

if not cfg:
    st.error("GitHub belum dikonfigurasi. Sediakan Streamlit Secrets seperti contoh dalam README.md.")
    st.stop()

# --------------------------- UPLOAD ---------------------------
st.subheader("📥 Upload Daily Energy File")
uploads = st.file_uploader("Pilih satu atau beberapa fail CSV", type=["csv"],
                           accept_multiple_files=True, help="Contoh nama: MSB_20261130.csv")

if uploads and st.button("Upload & Save to GitHub", type="primary"):
    progress = st.progress(0)
    status = st.empty()
    successes, skipped, errors = [], [], []
    for i, uploaded in enumerate(uploads):
        try:
            record_date = parse_date_from_filename(uploaded.name)
            if not record_date:
                raise ValueError("Nama fail mesti mengandungi tarikh YYYYMMDD, contoh MSB_20261130.csv")

            df, raw_bytes = read_energy_csv(uploaded)
            if df.empty:
                raise ValueError("Tiada rekod Meter 1, 2 atau 3 yang sah.")

            # Update the master workbook first; duplicate timestamps are ignored.
            workbook_bytes, workbook_sha = github_get_file(cfg, cfg["workbook_path"])
            updated_bytes, added = make_workbook_bytes(
                workbook_bytes, [(record_date, df)]
            )
            github_put_file(
                cfg, cfg["workbook_path"], updated_bytes,
                f"NEXUS: add energy data for {record_date.isoformat()}",
                sha=workbook_sha
            )

            safe_name = PurePosixPath(uploaded.name).name.replace(" ", "_")
            raw_path = f"{cfg['raw_folder'].rstrip('/')}/{record_date.strftime('%Y%m')}/{safe_name}"
            existing_raw, raw_sha = github_get_file(cfg, raw_path)
            if existing_raw is None:
                github_put_file(cfg, raw_path, raw_bytes,
                                f"NEXUS: archive raw file {safe_name}")
                successes.append((uploaded.name, added))
            else:
                skipped.append(uploaded.name + " (fail backup sudah wujud)")
                # Workbook de-duplication still protects the records.
                successes.append((uploaded.name, added))
        except Exception as exc:
            errors.append(f"{uploaded.name}: {exc}")
        progress.progress((i + 1) / len(uploads))
        status.write(f"Memproses {i + 1}/{len(uploads)}: {uploaded.name}")

    st.cache_data.clear()
    for name, counts in successes:
        total = sum(counts.values())
        st.success(f"{name}: {total:,} rekod baharu disimpan. " +
                   ", ".join(f"{k}: {v:,}" for k, v in counts.items()))
    for item in skipped:
        st.info(item)
    for item in errors:
        st.error(item)
    if successes:
        st.rerun()

st.divider()

# --------------------------- DASHBOARD ---------------------------
st.subheader("📊 Historical Energy Dashboard")
try:
    workbook_bytes, workbook_sha = github_get_file(cfg, cfg["workbook_path"])
except Exception as exc:
    st.error(f"Tidak dapat membaca workbook GitHub: {exc}")
    st.stop()

if not workbook_bytes:
    st.info("Belum ada rekod. Upload fail CSV pertama untuk memulakan NEXUS.")
    st.stop()

try:
    wb_meta = load_workbook(io.BytesIO(workbook_bytes), read_only=True, data_only=True)
    month_keys = sorted({s.split("_", 1)[1] for s in wb_meta.sheetnames
                         if re.fullmatch(r"MSB[123]_20\d{4}", s)}, reverse=True)
    wb_meta.close()
except Exception as exc:
    st.error(f"Workbook tidak dapat dibaca: {exc}")
    st.stop()

if not month_keys:
    st.info("Workbook belum mempunyai sheet bacaan MSB.")
    st.stop()

month_labels = {m: f"{m[4:6]}/{m[:4]}" for m in month_keys}
selected_month = st.selectbox("Pilih bulan", month_keys,
                              format_func=lambda x: month_labels[x])
month_df = load_month_data(cfg, workbook_bytes, selected_month)

if month_df.empty:
    st.warning("Tiada rekod untuk bulan ini.")
    st.stop()

for col in ["RecordDate", "DT"]:
    month_df[col] = month_df[col].astype(str)
for col in NUMERIC_COLUMNS:
    month_df[col] = pd.to_numeric(month_df[col], errors="coerce")

meter_choice = st.selectbox("Pilih paparan meter", ["Semua MSB", "MSB 1", "MSB 2", "MSB 3"])
if meter_choice == "Semua MSB":
    view_df = month_df.copy()
else:
    meter_num = int(meter_choice[-1])
    view_df = month_df[month_df["Meter"] == meter_num].copy()

if view_df.empty:
    st.warning("Tiada rekod untuk pilihan ini.")
    st.stop()

# Convert time text to datetime for chronological sorting and charts.
view_df["Timestamp"] = pd.to_datetime(
    view_df["RecordDate"] + " " + view_df["DT"], errors="coerce"
)
view_df = view_df.dropna(subset=["Timestamp"]).sort_values("Timestamp")
if view_df.empty:
    st.warning("Format tarikh/masa dalam data tidak dapat dibaca.")
    st.stop()

# Summary cards for each meter.
status_cols = st.columns(3)
for idx, meter in enumerate((1, 2, 3)):
    meter_df = month_df[month_df["Meter"] == meter]
    status = signal_status(meter_df)
    with status_cols[idx]:
        st.metric(f"MSB {meter} Status", status,
                  delta=f"{len(meter_df):,} records" if not meter_df.empty else "0 records")

# Aggregate electrical values for charting.
view_df["Power (W)"] = view_df[["L1(W)", "L2(W)", "L3(W)"]].sum(axis=1, min_count=1)
view_df["Current Avg (A)"] = view_df[["L1(A)", "L2(A)", "L3(A)"]].mean(axis=1)
view_df["Voltage Avg (V)"] = view_df[["L1(V)", "L2(V)", "L3(V)"]].mean(axis=1)

latest = view_df.iloc[-1]
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Power", f"{latest['Power (W)']:,.1f} W" if pd.notna(latest["Power (W)"]) else "—")
k2.metric("Avg Current", f"{latest['Current Avg (A)']:,.2f} A" if pd.notna(latest["Current Avg (A)"]) else "—")
k3.metric("Avg Voltage", f"{latest['Voltage Avg (V)']:,.1f} V" if pd.notna(latest["Voltage Avg (V)"]) else "—")
k4.metric("Power Factor", f"{latest['PFAvg']:.3f}" if pd.notna(latest["PFAvg"]) else "—")
k5.metric("Frequency", f"{latest['Freq']:.2f} Hz" if pd.notna(latest["Freq"]) else "—")

st.caption("Energy(kWH) dipaparkan sebagai bacaan register asal daripada fail sumber, bukan penggunaan kWh yang dikira melalui beza bacaan.")
energy_value = latest["Energy(kWH)"]
st.metric("Latest Energy Register (raw)", f"{energy_value:,.3f} kWh" if pd.notna(energy_value) else "—")

# Downsample only for chart display to keep the cloud dashboard responsive.
chart_df = view_df
if len(chart_df) > 2500:
    step = max(1, len(chart_df) // 2500)
    chart_df = chart_df.iloc[::step].copy()

chart_specs = [
    ("Power (W)", "Power Trend"),
    ("Current Avg (A)", "Average Current Trend"),
    ("Voltage Avg (V)", "Average Voltage Trend"),
    ("PFAvg", "Power Factor Trend"),
    ("Freq", "Frequency Trend"),
]
for metric, heading in chart_specs:
    st.markdown(f"#### {heading}")
    plot_df = chart_df
    if meter_choice == "Semua MSB":
        plot_df = plot_df.copy()
        plot_df["Meter Label"] = plot_df["Meter"].map({1: "MSB 1", 2: "MSB 2", 3: "MSB 3"})
        fig = px.line(plot_df, x="Timestamp", y=metric, color="Meter Label")
    else:
        fig = px.line(plot_df, x="Timestamp", y=metric)
    fig.update_layout(
        template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(5,17,31,0.5)", margin=dict(l=10, r=10, t=20, b=10),
        height=300, legend_title_text=""
    )
    st.plotly_chart(fig, use_container_width=True)

with st.expander("📋 View data records"):
    st.dataframe(view_df.drop(columns=["Timestamp"], errors="ignore"),
                 use_container_width=True, height=350)
    csv_bytes = view_df.drop(columns=["Timestamp"], errors="ignore").to_csv(index=False).encode("utf-8-sig")
    st.download_button("Download filtered CSV", csv_bytes,
                       file_name=f"NEXUS_{selected_month}_{meter_choice.replace(' ', '')}.csv",
                       mime="text/csv")

st.caption("NEXUS V2 starter | Data stored in GitHub repository. Pastikan akses repository dan data operasi diluluskan oleh organisasi.")
