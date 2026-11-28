"""
CONVOY MONITOR — ETA SECURITY & LOGISTICS LTD
Enhanced Streamlit fleet-monitoring application.

Run:
    py -m pip install -r requirements.txt
    py -m streamlit run convoy_monitor.py

SQLite is the default durable store. Set CONVOY_DB_PATH to a persistent path
before deployment. GPS provider integration is intentionally adapter-based:
configure the provider endpoint/credentials in the deployment environment and
implement fetch_provider_positions() for the provider's documented API.
"""
from __future__ import annotations

import io
import json
import math
import os
import sqlite3
import html
import hashlib
from datetime import datetime, timezone, timedelta
from pathlib import Path
from typing import Optional

import pandas as pd
import streamlit as st
import pydeck as pdk

try:
    from zoneinfo import ZoneInfo
except ImportError:  # Python < 3.9
    from backports.zoneinfo import ZoneInfo

try:
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    Font = PatternFill = Alignment = Border = Side = None
    get_column_letter = None

APP_NAME = "CONVOY MONITOR"
COMPANY = "ETA SECURITY & LOGISTICS LTD"
DB_PATH = Path(os.environ.get("CONVOY_DB_PATH", "convoy_monitor.db"))
DEFAULT_LIMIT_KM = 10.0
WARNING_KM = 8.0
STOP_SPEED_KMH = 1.0
STOP_RADIUS_KM = 0.05
STOP_MINUTES = 15
GPS_STALE_MINUTES = 15

GPS_COLUMNS = [
    "convoy_id", "registration", "tour_no", "latitude", "longitude",
    "is_reference", "gps_time", "speed_kmh"
]

CHECKPOINTS = ["LOADING", "KAZUNGULA", "GRB", "OFFLOADING"]
MILESTONE_TYPES = {
    "LOADING": ["ARRIVAL", "DEPARTURE"],
    "KAZUNGULA": ["ARRIVAL", "CROSSING", "DEPARTURE"],
    "GRB": ["ARRIVAL", "CROSSING", "DEPARTURE"],
    "OFFLOADING": ["ARRIVAL", "DEPARTURE"],
}
REPORT_COLUMNS = [
    "Convoy ID", "Horse and trailer registrations", "Client", "Commodity",
    "Current location",
    "Loading arrival", "Loading departure", "Loading total time",
    "Kazungula arrival", "Kazungula crossing", "Kazungula departure", "Kazungula total time",
    "GRB arrival", "GRB crossing", "GRB departure", "GRB total time",
    "Offloading arrival", "Offloading departure", "Offloading total time",
]

st.set_page_config(page_title=APP_NAME, page_icon="🚛", layout="wide")
st.markdown("""
<style>
:root {
  --cm-navy: #080808;
  --cm-navy-deep: #000000;
  --cm-page: #0B0B0B;
  --cm-card: #151515;
  --cm-text: #F5F1E6;
  --cm-muted: #C2B99F;
  --cm-green: #D6AE42;
  --cm-orange: #E9A83A;
  --cm-red: #E05252;
  --cm-border: #5D4A1D;
}
/* Consistent application typography, surfaces and spacing */
html, body, [class*="css"], [data-testid="stAppViewContainer"] {
  font-family: "Inter", "Segoe UI", Arial, sans-serif;
}
.stApp { background: var(--cm-page); color: var(--cm-text); }
.block-container { padding-top: 1.25rem; padding-bottom: 2.25rem; max-width: 1600px; }
h1, h2, h3, h4 { color: #E5BD55; font-weight: 700; letter-spacing: -0.02em; }
p, label, .stMarkdown { color: var(--cm-text); }
/* Dark navy navigation rail */
section[data-testid="stSidebar"] {
  background: #050505 !important;
  border-right: 1px solid #9D7925;
}
section[data-testid="stSidebar"] > div { background: #050505 !important; }
section[data-testid="stSidebar"] * { color: #F8FAFC !important; }
section[data-testid="stSidebar"] [data-testid="stRadio"] label {
  border-radius: 9px; padding: .42rem .55rem; margin: .12rem 0;
}
section[data-testid="stSidebar"] [data-testid="stRadio"] label:hover {
  background: rgba(255,255,255,.12);
}
section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] hr {
  border-color: rgba(255,255,255,.22);
}
/* Navigation and action controls */
.stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] button {
  border-radius: 9px; font-weight: 650; border: 1px solid #B88D2C;
}
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"],
[data-testid="stFormSubmitButton"] button[kind="primary"] {
  background: linear-gradient(135deg,#D6AE42,#8B671A); color: #090909; border-color: #D6AE42;
}
.stButton > button:hover, .stDownloadButton > button:hover {
  border-color: var(--cm-green); color: var(--cm-green);
}
/* White/light-grey dashboard cards and KPI tiles */
[data-testid="stMetric"] {
  background: #151515; border: 1px solid #6E541B;
  padding: 14px 16px; border-radius: 12px; box-shadow: 0 2px 10px rgba(0,0,0,.35);
}
[data-testid="stMetricLabel"] { color: var(--cm-muted) !important; font-weight: 600; }
[data-testid="stMetricValue"] { color: #E5BD55 !important; font-weight: 750; }
[data-testid="stDataFrame"], [data-testid="stTable"] {
  background: #151515; border: 1px solid #6E541B;
  border-radius: 10px; overflow: hidden;
}
[data-testid="stExpander"] {
  background: #151515; border: 1px solid #6E541B; border-radius: 10px;
}
.stTextInput input, .stNumberInput input, .stSelectbox [data-baseweb="select"] > div,
.stDateInput input, .stTextArea textarea {
  border-radius: 8px;
}
/* Status semantics: green compliant, orange warning, red breach/critical */
.status-compliant, .status-completed { color: var(--cm-green); font-weight: 750; }
.status-warning { color: var(--cm-orange); font-weight: 750; }
.status-breach, .status-critical { color: var(--cm-red); font-weight: 750; }
.convoy-card {
  padding: 16px; border-radius: 13px; border: 1px solid #B88D2C;
  border-left: 7px solid #D6AE42; margin-bottom: 13px;
  box-shadow: 0 4px 16px rgba(0,0,0,.35);
}
.small-note { font-size: .85rem; color: var(--cm-muted); }
hr { border-color: #6E541B; }
.eta-brand { display:flex; align-items:center; gap:14px; padding:8px 0 16px; border-bottom:1px solid #6E541B; margin-bottom:18px; }
.eta-brand img { width:76px; height:76px; object-fit:contain; border-radius:10px; background:#000; }
.eta-brand-title { color:#E5BD55; font-size:1.35rem; font-weight:800; letter-spacing:.05em; }
.eta-brand-sub { color:#C2B99F; font-size:.82rem; }
.convoy-status-card { border-radius:16px; padding:16px; margin:14px 0 20px; background:#111; border:1px solid #B88D2C; box-shadow:0 5px 18px rgba(0,0,0,.35); }
.convoy-status-card.normal { border:2px solid #D6AE42; border-left:9px solid #D6AE42; }
.convoy-status-card.warning { border:2px solid #E9A83A; border-left:9px solid #E9A83A; background:#211A0D; }
.convoy-status-card.critical { border:2px solid #E05252; border-left:9px solid #E05252; background:#241010; }
.convoy-card-head { display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; }
.convoy-card-name { color:#F5D77C; font-size:1.2rem; font-weight:800; }
.convoy-pill { border-radius:20px; padding:5px 12px; font-weight:800; font-size:.78rem; letter-spacing:.06em; }
.convoy-pill.normal { background:#D6AE42; color:#090909; }
.convoy-pill.warning { background:#E9A83A; color:#160F03; }
.convoy-pill.critical { background:#E05252; color:#fff; }
.convoy-meta { color:#F3EAD2; margin-top:9px; line-height:1.7; }
.truck-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(220px,1fr)); gap:9px; margin-top:14px; }
.truck-mini { border:1px solid #594719; border-radius:10px; padding:10px; background:#090909; color:#F5F1E6; }
.truck-mini b { color:#E5BD55; }
.truck-mini .truck-status { font-weight:800; font-size:.78rem; margin-top:6px; color:#D6AE42; }
.convoy-status-card.warning .truck-mini .truck-status { color:#E9A83A; }
.convoy-status-card.critical .truck-mini .truck-status { color:#FF7777; }
.convoy-kpis { display:flex; gap:8px; flex-wrap:wrap; margin-top:12px; }
.convoy-kpi { background:#1C1A14; border:1px solid #5D4A1D; border-radius:8px; padding:7px 10px; color:#E9D9AC; font-size:.82rem; }

@media (max-width: 700px) {
  .block-container { padding-left: .8rem; padding-right: .8rem; }
  [data-testid="stMetric"] { padding: 10px; }
}
</style>
""", unsafe_allow_html=True)


def utc_now() -> datetime:
    return datetime.now(timezone.utc)


def iso_now() -> str:
    return utc_now().isoformat(timespec="seconds")


def parse_utc(value, naive_timezone="Africa/Lusaka"):
    if pd.isna(value):
        return None
    try:
        ts = pd.Timestamp(value)
        if ts.tzinfo is None:
            ts = ts.tz_localize(ZoneInfo(naive_timezone), ambiguous="NaT", nonexistent="NaT")
        if pd.isna(ts):
            return None
        return ts.tz_convert("UTC").to_pydatetime()
    except (TypeError, ValueError, OverflowError):
        return None


def haversine_km(lat1, lon1, lat2, lon2):
    vals = [lat1, lon1, lat2, lon2]
    if any(pd.isna(v) for v in vals):
        return float("nan")
    lat1, lon1, lat2, lon2 = map(math.radians, map(float, vals))
    dlat, dlon = lat2-lat1, lon2-lon1
    a = math.sin(dlat/2)**2 + math.cos(lat1)*math.cos(lat2)*math.sin(dlon/2)**2
    return 6371.0088 * 2 * math.asin(math.sqrt(min(1.0, max(0.0, a))))


def get_conn():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(DB_PATH), timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    con.execute("PRAGMA journal_mode=WAL")
    return con


def init_db():
    with get_conn() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS app_users(
            username TEXT PRIMARY KEY COLLATE NOCASE,
            password_hash TEXT NOT NULL,
            salt TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'Controller',
            active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS convoy_registry(
            convoy_id TEXT PRIMARY KEY, commodity TEXT NOT NULL, client_name TEXT NOT NULL,
            registrations TEXT NOT NULL, reference_registration TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'ACTIVE', manual_parked INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL, offloaded_at TEXT
        );
        CREATE TABLE IF NOT EXISTS gps_history(
            id INTEGER PRIMARY KEY AUTOINCREMENT, convoy_id TEXT NOT NULL,
            registration TEXT NOT NULL, tour_no TEXT, latitude REAL NOT NULL,
            longitude REAL NOT NULL, gps_time TEXT NOT NULL, speed_kmh REAL NOT NULL,
            source TEXT NOT NULL DEFAULT 'CSV', ingested_at TEXT NOT NULL,
            UNIQUE(registration,gps_time,latitude,longitude)
        );
        CREATE INDEX IF NOT EXISTS idx_gps_reg_time ON gps_history(registration,gps_time);
        CREATE TABLE IF NOT EXISTS checkpoint_geofences(
            checkpoint TEXT PRIMARY KEY, latitude REAL NOT NULL, longitude REAL NOT NULL,
            radius_km REAL NOT NULL DEFAULT 1.0, enabled INTEGER NOT NULL DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS convoy_events(
            id INTEGER PRIMARY KEY AUTOINCREMENT, convoy_id TEXT NOT NULL,
            checkpoint TEXT NOT NULL, event_type TEXT NOT NULL, event_time TEXT NOT NULL,
            source TEXT NOT NULL DEFAULT 'MANUAL', notes TEXT,
            UNIQUE(convoy_id,checkpoint,event_type)
        );
        CREATE TABLE IF NOT EXISTS geofence_state(
            convoy_id TEXT NOT NULL, checkpoint TEXT NOT NULL,
            inside INTEGER NOT NULL DEFAULT 0, entered_at TEXT,
            PRIMARY KEY(convoy_id,checkpoint)
        );
        CREATE TABLE IF NOT EXISTS fleet_trucks(
            registration TEXT PRIMARY KEY COLLATE NOCASE, driver_name TEXT,
            capacity_tonnes REAL NOT NULL DEFAULT 35, status TEXT NOT NULL DEFAULT 'AVAILABLE',
            created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
            trailer_registration TEXT, fleet_number TEXT, make_model TEXT, chassis_number TEXT, notes TEXT
        );
        CREATE TABLE IF NOT EXISTS convoy_commercial(
            convoy_id TEXT NOT NULL, registration TEXT NOT NULL, loading_point TEXT,
            destination TEXT, transport_rate REAL NOT NULL, rate_currency TEXT NOT NULL DEFAULT 'USD',
            loaded_tonnes REAL NOT NULL, payment_terms TEXT, revenue REAL NOT NULL,
            exception_approved INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL,
            PRIMARY KEY(convoy_id,registration),
            FOREIGN KEY(convoy_id) REFERENCES convoy_registry(convoy_id)
        );
        CREATE TABLE IF NOT EXISTS fuel_import_batches(
            id INTEGER PRIMARY KEY AUTOINCREMENT, filename TEXT, platform TEXT, uploaded_by TEXT,
            uploaded_at TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'PENDING'
        );
        CREATE TABLE IF NOT EXISTS fuel_transactions(
            id INTEGER PRIMARY KEY AUTOINCREMENT, batch_id INTEGER, registration TEXT NOT NULL,
            transaction_date TEXT NOT NULL, station TEXT, litres REAL NOT NULL, price_per_litre REAL,
            total_cost REAL NOT NULL, currency TEXT NOT NULL DEFAULT 'ZMW', reference TEXT,
            platform TEXT, driver TEXT, convoy_id TEXT, approval_status TEXT NOT NULL DEFAULT 'PENDING',
            created_by TEXT, created_at TEXT NOT NULL, approved_by TEXT, approved_at TEXT,
            FOREIGN KEY(batch_id) REFERENCES fuel_import_batches(id)
        );
        CREATE INDEX IF NOT EXISTS idx_fuel_reg_date ON fuel_transactions(registration,transaction_date);
        CREATE TABLE IF NOT EXISTS odometer_monthly(
            id INTEGER PRIMARY KEY AUTOINCREMENT, registration TEXT NOT NULL, report_month TEXT NOT NULL,
            opening_km REAL NOT NULL, closing_km REAL NOT NULL, total_km REAL NOT NULL,
            gps_km REAL, submitted_by TEXT NOT NULL, submitted_at TEXT NOT NULL,
            UNIQUE(registration,report_month)
        );
        CREATE TABLE IF NOT EXISTS exchange_rates(
            currency TEXT NOT NULL, rate_date TEXT NOT NULL, usd_per_unit REAL NOT NULL,
            PRIMARY KEY(currency,rate_date)
        );
        CREATE TABLE IF NOT EXISTS tour_records(
            tour_number TEXT PRIMARY KEY COLLATE NOCASE,
            convoy_id TEXT NOT NULL,
            registration TEXT NOT NULL,
            start_time TEXT NOT NULL,
            end_time TEXT,
            rate_per_tonne REAL NOT NULL,
            rate_currency TEXT NOT NULL DEFAULT 'USD',
            loaded_tonnes REAL NOT NULL,
            capacity_tonnes REAL NOT NULL,
            created_by TEXT,
            created_at TEXT NOT NULL,
            notes TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_tour_truck ON tour_records(registration,start_time);
        CREATE TABLE IF NOT EXISTS financial_audit(
            id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL, action TEXT NOT NULL,
            entity TEXT NOT NULL, entity_id TEXT, details TEXT, created_at TEXT NOT NULL
        );
        """)
        # Safe schema extension for older database files.
        cols = {r["name"] for r in con.execute("PRAGMA table_info(convoy_registry)")}
        if "updated_at" not in cols:
            con.execute("ALTER TABLE convoy_registry ADD COLUMN updated_at TEXT")
        fuel_cols = {r["name"] for r in con.execute("PRAGMA table_info(fuel_transactions)")}
        if "tour_no" not in fuel_cols:
            con.execute("ALTER TABLE fuel_transactions ADD COLUMN tour_no TEXT")
        fleet_cols = {r["name"] for r in con.execute("PRAGMA table_info(fleet_trucks)")}
        for col in ["trailer_registration", "fleet_number", "make_model", "chassis_number", "notes"]:
            if col not in fleet_cols:
                con.execute(f"ALTER TABLE fleet_trucks ADD COLUMN {col} TEXT")
        con.execute("INSERT OR IGNORE INTO checkpoint_geofences(checkpoint,latitude,longitude,radius_km,enabled) VALUES('LOADING',-15.4167,28.2833,1.0,0)")
        con.execute("INSERT OR IGNORE INTO checkpoint_geofences(checkpoint,latitude,longitude,radius_km,enabled) VALUES('KAZUNGULA',-17.7833,25.2667,2.0,0)")
        con.execute("INSERT OR IGNORE INTO checkpoint_geofences(checkpoint,latitude,longitude,radius_km,enabled) VALUES('GRB',-15.4167,28.2833,1.0,0)")
        con.execute("INSERT OR IGNORE INTO checkpoint_geofences(checkpoint,latitude,longitude,radius_km,enabled) VALUES('OFFLOADING',-15.4167,28.2833,1.0,0)")


def rows(sql, params=()):
    with get_conn() as con:
        return [dict(r) for r in con.execute(sql, params).fetchall()]


def execute(sql, params=()):
    with get_conn() as con:
        cur = con.execute(sql, params)
        return cur.lastrowid


def get_convoys(active_only=False):
    sql = "SELECT * FROM convoy_registry"
    if active_only:
        sql += " WHERE status='ACTIVE'"
    sql += " ORDER BY created_at DESC"
    return rows(sql)


def create_convoy(convoy_id, commodity, client, registrations, reference):
    execute("""INSERT INTO convoy_registry
      (convoy_id,commodity,client_name,registrations,reference_registration,status,manual_parked,created_at,updated_at)
      VALUES(?,?,?,?,?,'ACTIVE',0,?,?)""",
      (convoy_id.strip(), commodity.strip(), client.strip(), json.dumps(registrations), reference, iso_now(), iso_now()))


def update_convoy(convoy_id, **fields):
    allowed = {"manual_parked", "status", "offloaded_at", "commodity", "client_name",
               "registrations", "reference_registration"}
    pairs = [(k, v) for k, v in fields.items() if k in allowed]
    if not pairs:
        return
    pairs.append(("updated_at", iso_now()))
    sql = "UPDATE convoy_registry SET " + ", ".join(f"{k}=?" for k, _ in pairs) + " WHERE convoy_id=?"
    execute(sql, [v for _, v in pairs] + [convoy_id])


def normalize_gps(frame, naive_timezone):
    missing = [c for c in GPS_COLUMNS if c not in frame.columns]
    if missing:
        raise ValueError("Missing GPS CSV columns: " + ", ".join(missing))
    df = frame.copy()
    for c in ["convoy_id", "registration", "tour_no"]:
        df[c] = df[c].astype("string").str.strip()
    for c in ["latitude", "longitude", "speed_kmh"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["is_reference"] = df["is_reference"].astype(str).str.strip().str.lower().isin(["true","1","yes","y"])
    df["gps_time"] = df["gps_time"].apply(lambda x: parse_utc(x, naive_timezone))
    df = df.dropna(subset=["convoy_id","registration","tour_no","latitude","longitude","gps_time","speed_kmh"])
    df = df[df["convoy_id"].ne("") & df["registration"].ne("") & df["tour_no"].ne("")
            & df["latitude"].between(-90,90) & df["longitude"].between(-180,180) & df["speed_kmh"].ge(0)]
    if df.empty:
        raise ValueError("No valid GPS records remain after validation.")
    return df


def save_gps_history(df, source="CSV"):
    inserted = 0
    with get_conn() as con:
        for r in df.itertuples(index=False):
            cur = con.execute("""INSERT OR IGNORE INTO gps_history
              (convoy_id,registration,tour_no,latitude,longitude,gps_time,speed_kmh,source,ingested_at)
              VALUES(?,?,?,?,?,?,?,?,?)""",
              (str(r.convoy_id),str(r.registration),str(r.tour_no),float(r.latitude),float(r.longitude),
               r.gps_time.astimezone(timezone.utc).isoformat(),float(r.speed_kmh),source,iso_now()))
            inserted += cur.rowcount
    return inserted


def latest_gps(registrations=None):
    if registrations:
        marks = ",".join("?" for _ in registrations)
        return rows(f"""SELECT g.* FROM gps_history g JOIN
          (SELECT registration,MAX(gps_time) mx FROM gps_history WHERE registration IN ({marks}) GROUP BY registration) x
          ON g.registration=x.registration AND g.gps_time=x.mx""", tuple(registrations))
    return rows("""SELECT g.* FROM gps_history g JOIN
      (SELECT registration,MAX(gps_time) mx FROM gps_history GROUP BY registration) x
      ON g.registration=x.registration AND g.gps_time=x.mx""")


def stationary_minutes(registration, now=None):
    hist = rows("SELECT gps_time,latitude,longitude,speed_kmh FROM gps_history WHERE registration=? ORDER BY gps_time DESC LIMIT 500", (registration,))
    if not hist:
        return 0.0
    latest = hist[0]
    if float(latest["speed_kmh"]) >= STOP_SPEED_KMH:
        return 0.0
    latest_time = parse_utc(latest["gps_time"])
    first = latest_time
    for r in hist:
        if float(r["speed_kmh"]) >= STOP_SPEED_KMH:
            break
        if haversine_km(latest["latitude"],latest["longitude"],r["latitude"],r["longitude"]) > STOP_RADIUS_KM:
            break
        first = parse_utc(r["gps_time"])
    now = now or utc_now()
    # Do not extrapolate beyond the last GPS observation.
    return max(0.0, (latest_time-first).total_seconds()/60.0)


def add_event(convoy_id, checkpoint, event_type, event_time=None, source="MANUAL", notes=""):
    if event_type not in MILESTONE_TYPES[checkpoint]:
        raise ValueError("Invalid milestone type for checkpoint")
    event_time = event_time or iso_now()
    execute("""INSERT INTO convoy_events(convoy_id,checkpoint,event_type,event_time,source,notes)
      VALUES(?,?,?,?,?,?) ON CONFLICT(convoy_id,checkpoint,event_type)
      DO UPDATE SET event_time=excluded.event_time,source=excluded.source,notes=excluded.notes""",
      (convoy_id,checkpoint,event_type,event_time,source,notes))


def get_events(convoy_id):
    return rows("SELECT * FROM convoy_events WHERE convoy_id=? ORDER BY event_time", (convoy_id,))


def get_geofences():
    return rows("SELECT * FROM checkpoint_geofences ORDER BY checkpoint")


def process_geofences(active_records, latest_by_reg):
    """Automatic arrival/departure detection. Crossing remains an operator-confirmed milestone."""
    for c in active_records:
        cid = c["convoy_id"]
        regs = json.loads(c["registrations"])
        fixes = [latest_by_reg[r] for r in regs if r in latest_by_reg]
        if not fixes:
            continue
        # A convoy geofence is evaluated using its designated lead/reference truck.
        lead = latest_by_reg.get(c["reference_registration"])
        if not lead:
            continue
        for fence in get_geofences():
            if not fence["enabled"]:
                continue
            distance = haversine_km(lead["latitude"],lead["longitude"],fence["latitude"],fence["longitude"])
            inside = distance <= float(fence["radius_km"])
            state = rows("SELECT * FROM geofence_state WHERE convoy_id=? AND checkpoint=?", (cid,fence["checkpoint"]))
            was_inside = bool(state[0]["inside"]) if state else False
            if inside and not was_inside:
                add_event(cid,fence["checkpoint"],"ARRIVAL",lead["gps_time"],"GPS_GEOFENCE","Automatic geofence entry")
                execute("""INSERT INTO geofence_state(convoy_id,checkpoint,inside,entered_at) VALUES(?,?,1,?)
                  ON CONFLICT(convoy_id,checkpoint) DO UPDATE SET inside=1,entered_at=excluded.entered_at""",
                  (cid,fence["checkpoint"],lead["gps_time"]))
            elif not inside and was_inside:
                # Do not overwrite a manually captured departure; event upsert records latest transition.
                add_event(cid,fence["checkpoint"],"DEPARTURE",lead["gps_time"],"GPS_GEOFENCE","Automatic geofence exit")
                execute("UPDATE geofence_state SET inside=0,entered_at=NULL WHERE convoy_id=? AND checkpoint=?",(cid,fence["checkpoint"]))


def duration_text(start, end):
    if not start or not end:
        return ""
    a, b = parse_utc(start), parse_utc(end)
    if not a or not b or b < a:
        return ""
    mins = int((b-a).total_seconds()//60)
    return f"{mins//60}h {mins%60:02d}m"


def build_transit_report(active_records, latest_by_reg):
    output = []
    for c in active_records:  # parked convoys remain ACTIVE until explicit offload confirmation
        regs = json.loads(c["registrations"])
        fixes = [latest_by_reg[r] for r in regs if r in latest_by_reg]
        lead = latest_by_reg.get(c["reference_registration"])
        location = "GPS unavailable"
        if lead:
            location = f"{float(lead['latitude']):.5f}, {float(lead['longitude']):.5f}"
        ev = {(e["checkpoint"],e["event_type"]):e["event_time"] for e in get_events(c["convoy_id"])}
        item = {
            "Convoy ID": c["convoy_id"],
            "Horse and trailer registrations": ", ".join(regs),
            "Client": c["client_name"], "Commodity": c["commodity"],
            "Current location": location,
        }
        for cp in CHECKPOINTS:
            for typ in MILESTONE_TYPES[cp]:
                label = {"LOADING":"Loading","KAZUNGULA":"Kazungula","GRB":"GRB","OFFLOADING":"Offloading"}[cp]
                item[f"{label} {typ.lower()}"] = ev.get((cp,typ),"")
            item[f"{label} total time"] = duration_text(ev.get((cp,"ARRIVAL")),ev.get((cp,"DEPARTURE")))
        output.append(item)
    df = pd.DataFrame(output)
    return df.reindex(columns=REPORT_COLUMNS)


def excel_bytes(df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer,index=False,sheet_name="Convoys in Transit")
        ws = writer.sheets["Convoys in Transit"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 32
        for cell in ws[1]:
            cell.font = Font(bold=True,color="FFFFFF")
            cell.fill = PatternFill("solid",fgColor="17365D")
            cell.alignment = Alignment(wrap_text=True,vertical="center")
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            max_len = max((len(str(x.value or "")) for x in col),default=10)
            ws.column_dimensions[letter].width = min(max(max_len+2,14),38)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top",wrap_text=True)
    buffer.seek(0)
    return buffer.getvalue()


def pdf_bytes(df, title="CONVOY MONITOR REPORT"):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.units import mm
    buffer=io.BytesIO(); doc=SimpleDocTemplate(buffer,pagesize=landscape(A4),rightMargin=10*mm,leftMargin=10*mm,topMargin=10*mm,bottomMargin=10*mm)
    styles=getSampleStyleSheet(); story=[Paragraph(html.escape(title),styles['Title']),Spacer(1,5*mm)]
    if df.empty: data=[['No records available']]
    else:
        clean=df.copy().fillna('')
        data=[list(map(str,clean.columns))]+[[str(v)[:80] for v in row] for row in clean.astype(str).values.tolist()]
    table=Table(data,repeatRows=1)
    table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#17365D')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTSIZE',(0,0),(-1,-1),7),('GRID',(0,0),(-1,-1),0.25,colors.grey),('VALIGN',(0,0),(-1,-1),'TOP'),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#EEF3F8')])]))
    story.append(table); doc.build(story); buffer.seek(0); return buffer.getvalue()


def fetch_provider_positions():
    """Provider integration hook. Implement using the GPS vendor's official API contract."""
    raise NotImplementedError("No GPS provider API adapter has been configured.")


def status_for_truck(distance, age_min, stop_min, speed, limit_km, stale_mins=GPS_STALE_MINUTES):
    # Priority prevents a normal/stationary state hiding a separation breach or bad GPS.
    if age_min < -5:
        return "GPS TIME CHECK"
    if age_min > stale_mins:
        return "STALE GPS"
    if distance > limit_km:
        return "OUTSIDE LIMIT"
    if stop_min > STOP_MINUTES or speed < STOP_SPEED_KMH:
        return "PARKED / STOPPED" if stop_min > STOP_MINUTES else "STOPPED (UNDER 15 MIN)"
    return "WITHIN CONVOY"




def password_digest(password: str, salt: str) -> str:
    import hashlib
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 310000).hex()


def create_user_account(username: str, password: str, role: str = "Controller"):
    import secrets
    salt = secrets.token_hex(16)
    execute("INSERT INTO app_users(username,password_hash,salt,role,active,created_at) VALUES(?,?,?,?,1,?)",
            (username.strip(), password_digest(password, salt), salt, role, iso_now()))


def verify_login(username: str, password: str) -> bool:
    found = rows("SELECT * FROM app_users WHERE username=? COLLATE NOCASE AND active=1", (username.strip(),))
    if not found:
        return False
    account = found[0]
    return password_digest(password, account["salt"]) == account["password_hash"]


def get_user(username: str):
    found = rows("SELECT username,role,active FROM app_users WHERE username=? COLLATE NOCASE", (username,))
    return found[0] if found else None


def login_gate():
    account_count = rows("SELECT COUNT(*) AS n FROM app_users")[0]["n"]
    if not st.session_state.get("authenticated", False):
        st.title("🚛 CONVOY MONITOR")
        st.caption(f"{COMPANY} | Secure multi-user access")
    if account_count == 0:
        st.subheader("Create the first administrator")
        st.info("One-time setup: create the administrator account, then sign in.")
        with st.form("first_admin_setup"):
            username = st.text_input("Administrator username")
            password = st.text_input("Password", type="password")
            confirm = st.text_input("Confirm password", type="password")
            submitted = st.form_submit_button("Create administrator", type="primary")
            if submitted:
                if len(username.strip()) < 3:
                    st.error("Username must contain at least 3 characters.")
                elif len(password) < 10:
                    st.error("Use a password with at least 10 characters.")
                elif password != confirm:
                    st.error("The passwords do not match.")
                else:
                    create_user_account(username, password, "Administrator")
                    st.success("Administrator created. Sign in below.")
                    st.rerun()
        st.stop()

    if not st.session_state.get("authenticated", False):
        with st.form("login_form"):
            st.subheader("Sign in")
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Log in", type="primary")
            if submitted:
                if verify_login(username, password):
                    user = get_user(username)
                    st.session_state["authenticated"] = True
                    st.session_state["username"] = user["username"]
                    st.session_state["user_role"] = user["role"]
                    st.rerun()
                else:
                    st.error("Incorrect username/password, or account inactive.")
        st.stop()

    current = get_user(st.session_state.get("username", ""))
    if not current or not current["active"]:
        for key in ["authenticated", "username", "user_role"]:
            st.session_state.pop(key, None)
        st.error("Account inactive. Please sign in again.")
        st.stop()
    st.session_state["user_role"] = current["role"]


def render_user_admin():
    if st.session_state.get("user_role") != "Administrator":
        return
    with st.sidebar.expander("👥 User account management"):
        with st.form("add_user_form", clear_on_submit=True):
            st.markdown("**Create staff login**")
            new_name = st.text_input("New username")
            new_password = st.text_input("Temporary password", type="password")
            role = st.selectbox("Access level", ["Controller", "Viewer"])
            submitted = st.form_submit_button("Create user")
            if submitted:
                exists = rows("SELECT username FROM app_users WHERE username=? COLLATE NOCASE", (new_name.strip(),))
                if len(new_name.strip()) < 3:
                    st.error("Username must contain at least 3 characters.")
                elif len(new_password) < 10:
                    st.error("Password must contain at least 10 characters.")
                elif exists:
                    st.error("That username already exists.")
                else:
                    create_user_account(new_name, new_password, role)
                    st.success(f"Created login for {new_name.strip()}.")
                    st.rerun()
        accounts = rows("SELECT username,role,active,created_at FROM app_users ORDER BY username")
        st.dataframe(accounts, use_container_width=True, hide_index=True)
        with st.form("account_status_form"):
            target = st.selectbox("Account to activate/deactivate", [u["username"] for u in accounts])
            selected = next(u for u in accounts if u["username"] == target)
            active = st.checkbox("Account active", value=bool(selected["active"]))
            submitted = st.form_submit_button("Update account")
            if submitted:
                if target.casefold() == st.session_state["username"].casefold() and not active:
                    st.error("You cannot deactivate your own account.")
                else:
                    execute("UPDATE app_users SET active=? WHERE username=?", (int(active), target))
                    st.success("Account updated.")
                    st.rerun()



def audit_finance(action, entity, entity_id, details=""):
    execute("INSERT INTO financial_audit(username,action,entity,entity_id,details,created_at) VALUES(?,?,?,?,?,?)",
            (st.session_state.get("username","system"),action,entity,str(entity_id),str(details),iso_now()))

def finance_role():
    return st.session_state.get("user_role") in ("Administrator","Controller")

def read_fuel_file(upload, platform, column_map):
    name=upload.name.lower()
    if name.endswith('.csv'):
        raw=pd.read_csv(upload)
    elif name.endswith('.xlsx'):
        raw=pd.read_excel(upload)
    elif name.endswith('.pdf'):
        try:
            import pdfplumber
            tables=[]
            with pdfplumber.open(upload) as pdf:
                for page in pdf.pages:
                    tables.extend(page.extract_tables() or [])
            tables=[t for t in tables if t and len(t)>1]
            if not tables: raise ValueError('No reliable tabular data could be extracted from this PDF. Export the fuel report as Excel or CSV instead.')
            header=[str(x or '').strip() for x in tables[0][0]]
            raw=pd.DataFrame(tables[0][1:],columns=header)
        except ImportError:
            raise ValueError('PDF table extraction requires pdfplumber. Prefer CSV/XLSX for reliable imports.')
    else:
        raise ValueError('Unsupported file type.')
    rename={v:k for k,v in column_map.items() if v and v in raw.columns}
    df=raw.rename(columns=rename).copy()
    required=['registration','transaction_date','litres','total_cost']
    missing=[c for c in required if c not in df.columns]
    if missing: raise ValueError('Map these required fields: '+', '.join(missing))
    defaults={'station':'','price_per_litre':None,'reference':'','driver':'','currency':'ZMW','convoy_id':'','tour_no':''}
    for k,v in defaults.items():
        if k not in df.columns: df[k]=v
    df['registration']=df['registration'].astype(str).str.strip().str.upper()
    df['transaction_date']=pd.to_datetime(df['transaction_date'],errors='coerce').dt.strftime('%Y-%m-%d')
    for c in ['litres','total_cost','price_per_litre']:
        df[c]=pd.to_numeric(df[c],errors='coerce')
    df['currency']=df['currency'].fillna('ZMW').astype(str).str.strip().str.upper()
    df.loc[df['currency'].isin(['', 'NAN', 'NONE']), 'currency']='ZMW'
    invalid_currency=~df['currency'].str.fullmatch(r'[A-Z]{3}',na=False)
    if invalid_currency.any():
        bad=sorted(df.loc[invalid_currency,'currency'].astype(str).unique().tolist())
        raise ValueError('Currency must be a three-letter code (for example ZMW or USD). Invalid: '+', '.join(bad))
    df['platform']=platform
    df=df.dropna(subset=['transaction_date','litres','total_cost'])
    df=df[(df.registration!='')&(df.registration.str.lower()!='nan')&(df.litres>0)&(df.total_cost>=0)]
    if df.empty: raise ValueError('No valid fuel rows found. Check the column mapping and source report.')
    return df

def approved_fuel():
    return pd.DataFrame(rows("SELECT * FROM fuel_transactions WHERE approval_status='APPROVED'"))

def render_finance_module():
    st.divider(); st.header('15. Fuel Management, Kilometre Tracking & Revenue Performance')
    role=st.session_state.get('user_role','Viewer'); can_edit=finance_role(); is_admin=role=='Administrator'
    tabs=st.tabs(['Registered fleet & capacity','Convoy commercial rates','Fuel report imports','Monthly odometer','Financial dashboard','Reports & audit'])
    # Fleet
    with tabs[0]:
        st.caption('The fleet register is the source of truth. Upload an Excel workbook to bulk-register trucks; only AVAILABLE registered trucks can be selected for convoys.')
        template_cols=['registration','trailer_registration','fleet_number','make_model','chassis_number','driver_name','capacity_tonnes','status','notes']
        st.download_button('Download fleet Excel template', data=excel_bytes(pd.DataFrame(columns=template_cols)), file_name='convoy_monitor_fleet_template.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='fleet_template_download')
        if can_edit:
            with st.expander('Upload / update fleet from Excel', expanded=False):
                fleet_file=st.file_uploader('Choose fleet register (.xlsx)',type=['xlsx'],key='fleet_master_upload',help='Use the template above. Registration is mandatory; other columns are optional.')
                if fleet_file is not None:
                    try:
                        incoming=pd.read_excel(fleet_file,dtype=str)
                        incoming.columns=[str(c).strip().lower().replace(' ','_').replace('-','_') for c in incoming.columns]
                        aliases={'truck_registration':'registration','vehicle_registration':'registration','horse_registration':'registration','trailer_reg':'trailer_registration','trailer':'trailer_registration','fleet_id':'fleet_number','model':'make_model','make':'make_model','driver':'driver_name','capacity':'capacity_tonnes','tonnage':'capacity_tonnes','fleet_status':'status','remarks':'notes'}
                        incoming=incoming.rename(columns={c:aliases[c] for c in incoming.columns if c in aliases})
                        if 'registration' not in incoming.columns:
                            st.error('The Excel sheet must contain a registration column (or Truck Registration / Vehicle Registration).')
                        else:
                            incoming=incoming.dropna(subset=['registration']).copy()
                            incoming['registration']=incoming['registration'].astype(str).str.strip().str.upper()
                            incoming=incoming[incoming['registration'].ne('')]
                            dupes=incoming[incoming['registration'].duplicated(keep=False)]['registration'].unique().tolist()
                            if dupes: st.error('Duplicate registrations in workbook: '+', '.join(dupes)+'. No records imported.')
                            elif incoming.empty: st.warning('No truck registrations were found in the workbook.')
                            else:
                                preview=[c for c in template_cols if c in incoming.columns]
                                st.write(f'Preview: {len(incoming)} truck records found.')
                                st.dataframe(incoming[preview].head(20),use_container_width=True,hide_index=True)
                                if st.button('Import / update registered fleet',type='primary',key='fleet_import_confirm'):
                                    valid_status={'AVAILABLE','MAINTENANCE','INACTIVE'}
                                    # Validate the complete workbook before writing any records.
                                    clean=[]
                                    for _,r in incoming.iterrows():
                                        reg=str(r['registration']).strip().upper()
                                        def cell(name,default=''):
                                            v=r.get(name,default)
                                            return default if pd.isna(v) else str(v).strip()
                                        cap=float(cell('capacity_tonnes','35') or 35)
                                        if not 1 <= cap <= 100: raise ValueError(f'{reg}: capacity must be between 1 and 100 tonnes')
                                        status=cell('status','AVAILABLE').upper() or 'AVAILABLE'
                                        if status not in valid_status: raise ValueError(f'{reg}: status must be AVAILABLE, MAINTENANCE or INACTIVE')
                                        clean.append((reg,cell('driver_name'),cap,status,cell('trailer_registration'),cell('fleet_number'),cell('make_model'),cell('chassis_number'),cell('notes')))
                                    with get_conn() as con:
                                        for rec in clean:
                                            con.execute("INSERT INTO fleet_trucks(registration,driver_name,capacity_tonnes,status,created_at,updated_at,trailer_registration,fleet_number,make_model,chassis_number,notes) VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(registration) DO UPDATE SET driver_name=excluded.driver_name,capacity_tonnes=excluded.capacity_tonnes,status=excluded.status,updated_at=excluded.updated_at,trailer_registration=excluded.trailer_registration,fleet_number=excluded.fleet_number,make_model=excluded.make_model,chassis_number=excluded.chassis_number,notes=excluded.notes",(rec[0],rec[1],rec[2],rec[3],iso_now(),iso_now(),rec[4],rec[5],rec[6],rec[7],rec[8]))
                                    audit_finance('BULK_IMPORT','FLEET_TRUCK','EXCEL_UPLOAD',f'Imported/updated {len(clean)} records from {fleet_file.name}')
                                    st.success(f'Successfully imported / updated {len(clean)} fleet records.')
                                    st.rerun()
                    except Exception as exc: st.error(f'Fleet Excel import failed: {exc}')
            with st.form('fleet_add_form',clear_on_submit=True):
                a,b,c=st.columns(3); reg=a.text_input('Truck registration').strip().upper(); trailer=b.text_input('Trailer registration'); driver=c.text_input('Default driver')
                d,e,f=st.columns(3); cap=d.number_input('Capacity (tonnes)',min_value=1.0,max_value=100.0,value=35.0,step=0.5); fleet_no=e.text_input('Fleet number'); model=f.text_input('Make / model')
                status=st.selectbox('Fleet status',['AVAILABLE','MAINTENANCE','INACTIVE']); chassis=st.text_input('Chassis number'); notes=st.text_input('Notes')
                if st.form_submit_button('Register / update truck'):
                    if not reg: st.error('Registration is required.')
                    else:
                        execute("INSERT INTO fleet_trucks(registration,driver_name,capacity_tonnes,status,created_at,updated_at,trailer_registration,fleet_number,make_model,chassis_number,notes) VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(registration) DO UPDATE SET driver_name=excluded.driver_name,capacity_tonnes=excluded.capacity_tonnes,status=excluded.status,updated_at=excluded.updated_at,trailer_registration=excluded.trailer_registration,fleet_number=excluded.fleet_number,make_model=excluded.make_model,chassis_number=excluded.chassis_number,notes=excluded.notes",(reg,driver,cap,status,iso_now(),iso_now(),trailer,fleet_no,model,chassis,notes))
                        audit_finance('UPSERT','FLEET_TRUCK',reg,f'capacity={cap}; status={status}'); st.success('Fleet record saved.'); st.rerun()
        fleet=rows('SELECT registration,trailer_registration,fleet_number,make_model,chassis_number,driver_name,capacity_tonnes,status,notes,created_at FROM fleet_trucks ORDER BY registration')
        st.metric('Registered trucks',len(fleet)); st.dataframe(pd.DataFrame(fleet),use_container_width=True,hide_index=True) if fleet else st.info('No registered trucks yet. Register the fleet before creating commercial convoys.')
    # Commercial assignments
    with tabs[1]:
        st.caption('Commercial information is captured per truck per convoy. Revenue uses actual loaded tonnes, not nominal capacity.')
        convoys=get_convoys(); active_or_all=[c['convoy_id'] for c in convoys]
        if can_edit and active_or_all:
            cid=st.selectbox('Convoy',active_or_all,key='commercial_convoy')
            selected_convoy=next(c for c in convoys if c['convoy_id']==cid)
            assigned=set(json.loads(selected_convoy['registrations']))
            fleet=rows("SELECT registration,capacity_tonnes FROM fleet_trucks WHERE status!='INACTIVE' ORDER BY registration")
            fleet=[x for x in fleet if x['registration'] in assigned]
            if not fleet:
                st.warning('No active registered fleet records match the trucks assigned to this convoy. Register or activate the assigned trucks first.')
            else:
                with st.form('commercial_form'):
                    reg=st.selectbox('Truck assigned to this convoy', [x['registration'] for x in fleet]); truck=next(x for x in fleet if x['registration']==reg)
                    a,b=st.columns(2); loading=a.text_input('Loading point'); dest=b.text_input('Destination'); rate=a.number_input('Transport rate per tonne',min_value=0.0,step=1.0); currency=b.selectbox('Rate currency',['USD','ZMW'])
                    tonnes=a.number_input(f'Actual loaded tonnes (capacity {truck["capacity_tonnes"]:.2f} t)',min_value=0.0,max_value=100.0,step=0.5); terms=b.text_input('Agreed payment terms'); exception=st.checkbox('Administrator-approved capacity exception (admin only)',disabled=not is_admin)
                    if st.form_submit_button('Save truck commercial details'):
                        if rate<=0 or tonnes<=0: st.error('Rate and loaded tonnage must be greater than zero.')
                        elif tonnes>truck['capacity_tonnes'] and not (is_admin and exception): st.error('Loaded tonnes exceed registered capacity. Administrator approval is required.')
                        else:
                            revenue=tonnes*rate
                            execute('INSERT INTO convoy_commercial(convoy_id,registration,loading_point,destination,transport_rate,rate_currency,loaded_tonnes,payment_terms,revenue,exception_approved,created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(convoy_id,registration) DO UPDATE SET loading_point=excluded.loading_point,destination=excluded.destination,transport_rate=excluded.transport_rate,rate_currency=excluded.rate_currency,loaded_tonnes=excluded.loaded_tonnes,payment_terms=excluded.payment_terms,revenue=excluded.revenue,exception_approved=excluded.exception_approved,created_at=excluded.created_at',(cid,reg,loading,dest,rate,currency,tonnes,terms,revenue,int(exception),iso_now()))
                            audit_finance('UPSERT','CONVOY_COMMERCIAL',f'{cid}/{reg}',f'{tonnes} tonnes x {rate} {currency}'); st.success(f'Revenue recorded: {revenue:,.2f} {currency}'); st.rerun()
        comm=rows('SELECT * FROM convoy_commercial ORDER BY created_at DESC'); st.dataframe(pd.DataFrame(comm),use_container_width=True,hide_index=True) if comm else st.info('No commercial truck records have been entered.')
    # Fuel imports
    with tabs[2]:
        st.caption('Imports are staged as PENDING. Review and approve records before they enter official fuel reporting.')
        if can_edit:
            up=st.file_uploader('Upload fuel report',type=['csv','xlsx','pdf'],key='fuel_upload')
            platform=st.text_input('Fuel issuing platform / provider',key='fuel_platform')
            if up is not None:
                try:
                    # Read headers for flexible source-to-system mapping.
                    if up.name.lower().endswith('.csv'): preview=pd.read_csv(up,nrows=5)
                    elif up.name.lower().endswith('.xlsx'): preview=pd.read_excel(up,nrows=5)
                    else:
                        import pdfplumber
                        up.seek(0)
                        with pdfplumber.open(up) as pdf:
                            tables=[t for page in pdf.pages for t in (page.extract_tables() or []) if t and len(t)>1]
                        if not tables: raise ValueError('No extractable table found in PDF. Please upload XLSX or CSV.')
                        preview=pd.DataFrame(columns=[str(x or '').strip() for x in tables[0][0]])
                    st.write('Source columns:',list(preview.columns))
                    cols=['']+list(preview.columns)
                    with st.form('fuel_map_form'):
                        fields=['registration','transaction_date','station','litres','price_per_litre','total_cost','reference','driver','currency','convoy_id','tour_no']
                        mapping={f:st.selectbox(f.replace('_',' ').title(),cols,index=(cols.index(next((c for c in preview.columns if c.lower().replace(' ','_')==f),'')) if next((c for c in preview.columns if c.lower().replace(' ','_')==f),'') in cols else 0),key='map_'+f) for f in fields}
                        go=st.form_submit_button('Validate and stage import')
                    if go:
                        up.seek(0); df=read_fuel_file(up,platform,mapping)
                        known={x['registration'].upper() for x in rows('SELECT registration FROM fleet_trucks')}
                        df['truck_match']=df.registration.isin(known)
                        batch=execute('INSERT INTO fuel_import_batches(filename,platform,uploaded_by,uploaded_at,status) VALUES(?,?,?,?,?)',(up.name,platform,st.session_state['username'],iso_now(),'PENDING'))
                        df['batch_id']=batch
                        st.session_state['fuel_staged']=df.to_json(orient='records',date_format='iso')
                        st.session_state['fuel_batch']=batch
                        st.success(f'{len(df)} valid rows staged. Review matches and duplicates below.')
                except Exception as e: st.error(f'Import validation failed: {e}')
        staged_json=st.session_state.get('fuel_staged')
        if staged_json:
            staged=pd.read_json(io.StringIO(staged_json),orient='records'); st.dataframe(staged,use_container_width=True,hide_index=True)
            if can_edit and st.button('Approve and commit valid fuel records',type='primary'):
                batch=st.session_state['fuel_batch']; known={x['registration'].upper() for x in rows('SELECT registration FROM fleet_trucks')}; added=dupes=unmatched=0
                for r in staged.to_dict('records'):
                    reg=str(r['registration']).upper()
                    if reg not in known: unmatched+=1; continue
                    ref=str(r.get('reference') or '').strip()
                    dup=rows('SELECT id FROM fuel_transactions WHERE (registration=? AND reference=? AND reference IS NOT NULL AND reference<>"") OR (registration=? AND transaction_date=? AND ABS(litres-?)<0.0001 AND ABS(total_cost-?)<0.01)',(reg,ref,reg,str(r['transaction_date']),float(r['litres']),float(r['total_cost'])))
                    if dup: dupes+=1; continue
                    execute('INSERT INTO fuel_transactions(batch_id,registration,transaction_date,station,litres,price_per_litre,total_cost,currency,reference,platform,driver,convoy_id,tour_no,approval_status,created_by,created_at,approved_by,approved_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',(batch,reg,str(r['transaction_date']),str(r.get('station') or ''),float(r['litres']),None if pd.isna(r.get('price_per_litre')) else float(r['price_per_litre']),float(r['total_cost']),str(r.get('currency') or 'ZMW'),ref,platform,str(r.get('driver') or ''),str(r.get('convoy_id') or ''),str(r.get('tour_no') or '').strip(),'APPROVED',st.session_state['username'],iso_now(),st.session_state['username'],iso_now())); added+=1
                execute("UPDATE fuel_import_batches SET status='PROCESSED' WHERE id=?",(batch,)); audit_finance('IMPORT_APPROVE','FUEL_BATCH',batch,f'added={added}; duplicates={dupes}; unmatched={unmatched}'); st.session_state.pop('fuel_staged',None); st.success(f'Approved {added}; duplicates skipped {dupes}; unmatched trucks skipped {unmatched}.'); st.rerun()
        fuel_pending=rows("SELECT * FROM fuel_transactions WHERE approval_status='PENDING'")
        if fuel_pending: st.subheader('Pending fuel records'); st.dataframe(pd.DataFrame(fuel_pending),use_container_width=True,hide_index=True)
        official=rows("SELECT * FROM fuel_transactions WHERE approval_status='APPROVED' ORDER BY transaction_date DESC LIMIT 500")
        st.subheader('Approved fuel transactions'); st.dataframe(pd.DataFrame(official),use_container_width=True,hide_index=True) if official else st.info('No approved fuel transactions yet.')
    # Odometer
    with tabs[3]:
        fleet=rows("SELECT registration FROM fleet_trucks WHERE status!='INACTIVE' ORDER BY registration")
        if can_edit and fleet:
            with st.form('odometer_form'):
                reg=st.selectbox('Truck registration',[x['registration'] for x in fleet]); month=st.text_input('Reporting month (YYYY-MM)',value=datetime.now().strftime('%Y-%m')); a,b=st.columns(2); opening=a.number_input('Opening odometer (km)',min_value=0.0,step=1.0); closing=b.number_input('Closing odometer (km)',min_value=0.0,step=1.0); gps=st.number_input('GPS kilometres (optional; enter 0 if unavailable)',min_value=0.0,step=1.0)
                if st.form_submit_button('Submit monthly reading'):
                    try:
                        datetime.strptime(month,'%Y-%m')
                        if closing<opening: st.error('Closing odometer cannot be below opening odometer.')
                        else:
                            km=closing-opening
                            old=rows('SELECT id FROM odometer_monthly WHERE registration=? AND report_month=?',(reg,month))
                            if old and not is_admin: st.error('A reading already exists. Only an Administrator may replace it; amendments are audited.')
                            else:
                                if old: execute('DELETE FROM odometer_monthly WHERE id=?',(old[0]['id'],))
                                execute('INSERT INTO odometer_monthly(registration,report_month,opening_km,closing_km,total_km,gps_km,submitted_by,submitted_at) VALUES(?,?,?,?,?,?,?,?)',(reg,month,opening,closing,km,gps or None,st.session_state['username'],iso_now())); audit_finance('SUBMIT/AMEND','ODOMETER',f'{reg}/{month}',f'{opening}->{closing}; km={km}'); st.success(f'{km:,.1f} km recorded.'); st.rerun()
                    except ValueError: st.error('Use YYYY-MM for reporting month.')
        odo=rows('SELECT * FROM odometer_monthly ORDER BY report_month DESC,registration'); st.dataframe(pd.DataFrame(odo),use_container_width=True,hide_index=True) if odo else st.info('No monthly odometer readings entered.')
        if fleet:
            existing={(x['registration'],x['report_month']) for x in odo}; current=datetime.now().strftime('%Y-%m'); missing=[x['registration'] for x in fleet if (x['registration'],current) not in existing]; st.warning('Missing current-month readings: '+', '.join(missing) if missing else 'All registered active trucks have current-month readings.')
    # Dashboard
    with tabs[4]:
        available_months={x['report_month'] for x in rows('SELECT DISTINCT report_month FROM odometer_monthly')}
        available_months.update(x['month'] for x in rows("SELECT DISTINCT substr(transaction_date,1,7) AS month FROM fuel_transactions"))
        available_months.update(x['month'] for x in rows("SELECT DISTINCT substr(created_at,1,7) AS month FROM convoy_commercial"))
        available_months.add(datetime.now().strftime('%Y-%m'))
        month=st.selectbox('Performance month',sorted(available_months,reverse=True),key='fin_month')
        odo=pd.DataFrame(rows('SELECT * FROM odometer_monthly WHERE report_month=?',(month,)))
        fuels=pd.DataFrame(rows("SELECT * FROM fuel_transactions WHERE approval_status='APPROVED' AND substr(transaction_date,1,7)=?",(month,)))
        revenues=pd.DataFrame(rows("SELECT cc.*, cr.client_name, cr.commodity FROM convoy_commercial cc JOIN convoy_registry cr ON cr.convoy_id=cc.convoy_id WHERE substr(cc.created_at,1,7)=?",(month,)))
        if not odo.empty or not fuels.empty or not revenues.empty:
            registrations=set()
            if not odo.empty: registrations.update(odo['registration'].astype(str))
            if not fuels.empty: registrations.update(fuels['registration'].astype(str))
            if not revenues.empty: registrations.update(revenues['registration'].astype(str))
            perf=pd.DataFrame({'registration':sorted(registrations)})
            if not odo.empty:
                perf=perf.merge(odo[['registration','total_km']].rename(columns={'total_km':'Kilometres'}),on='registration',how='left')
            else:
                perf['Kilometres']=float('nan')
            if not fuels.empty:
                def fuel_usd(row):
                    if str(row['currency']).upper()=='USD': return float(row['total_cost'])
                    rate=rows('SELECT usd_per_unit FROM exchange_rates WHERE currency=? AND rate_date<=? ORDER BY rate_date DESC LIMIT 1',(str(row['currency']).upper(),str(row['transaction_date'])))
                    return float(row['total_cost'])*float(rate[0]['usd_per_unit']) if rate else None
                fuels['fuel_cost_usd']=fuels.apply(fuel_usd,axis=1)
                fg=fuels.groupby('registration').agg(Litres=('litres','sum'),Fuel_Cost_USD=('fuel_cost_usd',lambda x:x.sum(min_count=1))).reset_index(); perf=perf.merge(fg,on='registration',how='left')
            if not revenues.empty:
                def revenue_usd(row):
                    if str(row['rate_currency']).upper()=='USD': return float(row['revenue'])
                    rate=rows('SELECT usd_per_unit FROM exchange_rates WHERE currency=? AND rate_date<=? ORDER BY rate_date DESC LIMIT 1',(str(row['rate_currency']).upper(),str(row['created_at'])[:10]))
                    return float(row['revenue'])*float(rate[0]['usd_per_unit']) if rate else None
                revenues['revenue_usd']=revenues.apply(revenue_usd,axis=1)
                rg=revenues.groupby('registration').agg(Revenue_USD=('revenue_usd',lambda x:x.sum(min_count=1))).reset_index(); perf=perf.merge(rg,on='registration',how='left')
            for col in ['Litres','Fuel_Cost_USD','Revenue_USD']:
                if col not in perf: perf[col]=None if col!='Litres' else 0
                elif col=='Litres': perf[col]=perf[col].fillna(0)
            perf['L/100km']=perf.apply(lambda x: (x['Litres']/x['Kilometres']*100) if x['Kilometres']>0 and x['Litres']>0 else None,axis=1)
            perf['km/L']=perf.apply(lambda x: x['Kilometres']/x['Litres'] if x['Litres']>0 else None,axis=1)
            perf['Fuel cost/km (USD)']=perf.apply(lambda x: x['Fuel_Cost_USD']/x['Kilometres'] if pd.notna(x['Fuel_Cost_USD']) and x['Kilometres']>0 else None,axis=1)
            perf['Revenue/km (USD)']=perf.apply(lambda x: x['Revenue_USD']/x['Kilometres'] if pd.notna(x['Revenue_USD']) and x['Kilometres']>0 else None,axis=1)
            perf['Fuel % revenue']=perf.apply(lambda x: x['Fuel_Cost_USD']/x['Revenue_USD']*100 if pd.notna(x['Fuel_Cost_USD']) and pd.notna(x['Revenue_USD']) and x['Revenue_USD']>0 else None,axis=1)
            perf['Revenue after fuel (USD)']=perf.apply(lambda x: x['Revenue_USD']-x['Fuel_Cost_USD'] if pd.notna(x['Revenue_USD']) and pd.notna(x['Fuel_Cost_USD']) else None,axis=1)
            st.caption('Fuel issued per kilometre is a proxy, not verified fuel consumed. Revenue after fuel is not net profit. Monthly fuel is grouped by transaction date; convoy-level allocation is only possible when a convoy reference is provided. Trucks without odometer submissions remain visible, with kilometre-based ratios left blank.')
            k1,k2,k3,k4=st.columns(4)
            fuel_total=perf['Fuel_Cost_USD'].sum(min_count=1)
            revenue_total=perf['Revenue_USD'].sum(min_count=1)
            k1.metric('Kilometres',f"{perf.Kilometres.sum(min_count=1):,.0f}" if perf.Kilometres.notna().any() else 'N/A')
            k2.metric('Fuel litres issued',f"{perf.Litres.sum():,.0f}")
            k3.metric('Fuel expenditure (USD converted)',f"${fuel_total:,.2f}" if pd.notna(fuel_total) else 'N/A')
            k4.metric('Revenue (USD converted)',f"${revenue_total:,.2f}" if pd.notna(revenue_total) else 'N/A')
            st.dataframe(perf.sort_values('Revenue after fuel (USD)',ascending=False,na_position='last'),use_container_width=True,hide_index=True)
            st.subheader('Truck performance ranking'); rank=perf.copy(); rank['Rank score']=(rank['Revenue after fuel (USD)'].fillna(-1e12)); st.dataframe(rank.sort_values('Rank score',ascending=False),use_container_width=True,hide_index=True)
        else: st.info('Enter monthly odometer readings to calculate fleet kilometre and fuel performance.')
        if is_admin:
            with st.form('fx_form'):
                st.markdown('**Exchange rate maintenance**')
                fx_currency=st.text_input('Currency code (3 letters)',value='ZMW',max_chars=3).strip().upper()
                fx_date=st.date_input('Rate effective date')
                fx=st.number_input('USD value of 1 unit of this currency',min_value=0.000001,value=0.048,format='%.6f')
                if st.form_submit_button('Save exchange rate'):
                    if not __import__('re').fullmatch(r'[A-Z]{3}',fx_currency): st.error('Enter a valid three-letter currency code.')
                    else:
                        execute('INSERT INTO exchange_rates(currency,rate_date,usd_per_unit) VALUES(?,?,?) ON CONFLICT(currency,rate_date) DO UPDATE SET usd_per_unit=excluded.usd_per_unit',(fx_currency,fx_date.isoformat(),fx)); audit_finance('SET_FX','EXCHANGE_RATE',fx_date.isoformat(),f'{fx_currency}: {fx}'); st.success(f'{fx_currency}/USD rate saved.'); st.rerun()
    # Reports
    with tabs[5]:
        allfuel=rows("SELECT * FROM fuel_transactions WHERE approval_status='APPROVED' ORDER BY transaction_date DESC"); allodo=rows('SELECT * FROM odometer_monthly ORDER BY report_month DESC'); allcomm=rows('SELECT * FROM convoy_commercial ORDER BY created_at DESC');
        for label,data,key in [('Fuel transactions',allfuel,'fuel'),('Monthly odometer',allodo,'odo'),('Truck revenue',allcomm,'revenue')]:
            st.subheader(label)
            df=pd.DataFrame(data)
            if not df.empty:
                x,y=st.columns(2)
                x.download_button(f'Download {label} Excel',excel_bytes(df),file_name=f'{key}_report.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=f'dl_{key}')
                y.download_button(f'Download {label} PDF',pdf_bytes(df,f'CONVOY MONITOR - {label}'),file_name=f'{key}_report.pdf',mime='application/pdf',key=f'dl_pdf_{key}')
                st.dataframe(df,use_container_width=True,hide_index=True)
        if is_admin and allfuel:
            st.subheader('Correct an approved fuel transaction')
            ids=[x['id'] for x in allfuel]
            with st.form('fuel_correction_form'):
                target=st.selectbox('Fuel transaction ID',ids)
                selected=next(x for x in allfuel if x['id']==target)
                a,b=st.columns(2); corrected_litres=a.number_input('Corrected litres',min_value=0.001,value=float(selected['litres'])); corrected_cost=b.number_input('Corrected total cost',min_value=0.0,value=float(selected['total_cost']))
                reason=st.text_input('Reason for correction (required)')
                if st.form_submit_button('Save audited correction'):
                    if not reason.strip(): st.error('A correction reason is mandatory.')
                    else:
                        execute('UPDATE fuel_transactions SET litres=?,total_cost=? WHERE id=?',(corrected_litres,corrected_cost,target)); audit_finance('CORRECT','FUEL_TRANSACTION',target,f'{selected["litres"]}L/{selected["total_cost"]} -> {corrected_litres}L/{corrected_cost}; reason={reason}'); st.success('Fuel transaction corrected and audit entry recorded.'); st.rerun()
        audits=rows('SELECT * FROM financial_audit ORDER BY created_at DESC LIMIT 500'); st.subheader('Financial audit trail'); st.dataframe(pd.DataFrame(audits),use_container_width=True,hide_index=True) if audits else st.info('No financial amendments logged yet.')

def demo_frame():
    now = utc_now()
    rows_ = [
        ["DEMO-01","DEMO-101","TOUR-101",-15.3875,28.3228,True,now-timedelta(minutes=1),62],
        ["DEMO-01","DEMO-102","TOUR-101",-15.3950,28.3300,False,now-timedelta(minutes=1),60],
        ["DEMO-01","DEMO-103","TOUR-101",-15.3750,28.3150,False,now-timedelta(minutes=1),58],
    ]
    return pd.DataFrame(rows_,columns=GPS_COLUMNS)


init_db()
login_gate()
LOGO_PATH = Path(__file__).with_name("eta_logo.jpg")
if LOGO_PATH.exists():
    import base64
    logo_b64 = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
    st.markdown(f"<div class='eta-brand'><img src='data:image/jpeg;base64,{logo_b64}'><div><div class='eta-brand-title'>CONVOY MONITOR</div><div class='eta-brand-sub'>{COMPANY} · FLEET INTELLIGENCE & CONTROL</div></div></div>", unsafe_allow_html=True)
else:
    st.title("CONVOY MONITOR")
st.caption(f"{COMPANY} | Fleet Intelligence, Convoy Control & Transit Reporting")
st.info("GPS feed: CSV upload / saved GPS history. Live provider integration requires the vendor API credentials and API specification.")

with st.sidebar:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), use_container_width=True)
    st.markdown("<div style='text-align:center;color:#E5BD55;font-weight:800;letter-spacing:.08em'>ETA LOGISTICS & SECURITY</div>", unsafe_allow_html=True)
    st.markdown(f"**Signed in:** {st.session_state['username']}")
    nav_items = [
        "Main Dashboard", "Create Convoy", "Convoy Monitoring", "Live GPS Tracking",
        "Fleet Management", "Fuel Management", "Fleet Performance", "Reports & Analytics"
    ]
    selected_page = st.radio("NAVIGATION", nav_items, index=0, key="main_navigation")
    st.divider()
    st.caption(f"Access: {st.session_state['user_role']}")
    render_user_admin()
    if st.button("Log out", use_container_width=True):
        for key in ["authenticated", "username", "user_role"]:
            st.session_state.pop(key, None)
        st.rerun()
    st.divider()
    st.header("Monitoring settings")
    limit_km = st.number_input("Maximum convoy separation (km)",0.5,100.0,DEFAULT_LIMIT_KM,0.5)
    warning_km = st.number_input("Warning threshold (km)",0.5,float(limit_km),min(WARNING_KM,float(limit_km)),0.5)
    stale_mins = st.number_input("Stale GPS threshold (minutes)",1,240,GPS_STALE_MINUTES,1)
    timezone_name = st.selectbox("Timezone for GPS timestamps without offset",["Africa/Lusaka","UTC"])
    uploaded = st.file_uploader("Upload GPS CSV",type=["csv"], disabled=st.session_state["user_role"]=="Viewer")
    if st.button("↻ Refresh GPS map", use_container_width=True):
        st.rerun()
    st.caption("Refresh reloads the latest positions already saved in the database. New GPS data must arrive from an upload or connected provider feed.")
    st.caption(f"Database: {DB_PATH.resolve()}")

if uploaded is not None:
    try:
        normalized = normalize_gps(pd.read_csv(uploaded),timezone_name)
        count = save_gps_history(normalized,"CSV_UPLOAD")
        st.success(f"Imported {len(normalized)} valid GPS fixes; {count} new history records saved permanently.")
    except Exception as exc:
        st.error(f"GPS import failed: {exc}")

# The demonstration source is clearly isolated and is never silently persisted as operational GPS.
all_registry = get_convoys()
active_registry = [c for c in all_registry if c["status"]=="ACTIVE"]
assigned_regs = sorted({r for c in active_registry for r in json.loads(c["registrations"])})
latest_rows = latest_gps(assigned_regs) if assigned_regs else []
latest_by_reg = {r["registration"]:r for r in latest_rows}

if selected_page == "Main Dashboard":
    st.header("FLEET OPERATIONS OVERVIEW")
    total_fleet = len(rows("SELECT registration FROM fleet_trucks WHERE status!='INACTIVE'"))
    active_count = len(active_registry)
    assigned_count = len(assigned_regs)
    gps_count = len(latest_rows)
    k1,k2,k3,k4=st.columns(4)
    k1.metric("Registered trucks", total_fleet)
    k2.metric("Active convoys", active_count)
    k3.metric("Trucks assigned", assigned_count)
    k4.metric("Latest GPS fixes", gps_count)
    st.markdown("<div style='border:1px solid #B88D2C;border-radius:12px;padding:16px;background:#111'><span style='color:#E5BD55;font-weight:800'>ETA OPERATIONS CONTROL</span><br>Use the navigation to create convoys, monitor every assigned truck, review GPS positions, manage fleet records and analyse performance.</div>",unsafe_allow_html=True)

if selected_page == "Create Convoy":
    st.header("CREATE & MANAGE CONVOYS")
    st.caption("Use the cards below to check each convoy, its assigned trucks and compliance with the configured separation rules. Choose Live GPS Tracking in the left navigation to view truck positions on the map.")
    st.divider()
    st.header("Convoy formation and control")
    with st.expander("➕ Create a convoy",expanded=True):
        with st.form("create_convoy",clear_on_submit=True):
            cid = st.text_input("Convoy ID",placeholder="e.g. ETA-026")
            commodity = st.text_input("Commodity",placeholder="Copper cathodes / copper concentrate")
            client = st.text_input("Client")
            registered_fleet = rows("SELECT registration FROM fleet_trucks WHERE status='AVAILABLE' ORDER BY registration")
            fleet_options = [x['registration'] for x in registered_fleet]
            regs = st.multiselect("Select trucks from registered available fleet only", fleet_options)
            lead = st.selectbox("Lead/reference truck registration", regs if regs else ["Select trucks first"])
            submit = st.form_submit_button("Create convoy",type="primary", disabled=st.session_state["user_role"]=="Viewer" or not fleet_options)
            if submit:
                regs = list(dict.fromkeys(x.strip().upper() for x in regs if x.strip()))
                if not cid.strip() or not commodity.strip() or not client.strip():
                    st.error("Convoy ID, commodity and client are required.")
                elif not 3 <= len(regs) <= 5:
                    st.error("A convoy must contain between 3 and 5 trucks.")
                elif lead.strip().upper() not in regs:
                    st.error("The lead/reference truck must be one of the assigned registrations.")
                elif any(cid.strip().casefold()==c["convoy_id"].casefold() for c in all_registry):
                    st.error("That convoy ID has already been used.")
                elif set(regs) & set(assigned_regs):
                    st.error("Already-assigned trucks: " + ", ".join(sorted(set(regs)&set(assigned_regs))))
                else:
                    create_convoy(cid,commodity,client,regs,lead.strip().upper())
                    st.success("Convoy created. Assignments will remain locked until offloading is confirmed.")
                    st.rerun()

    editable = [c for c in active_registry]
    if editable:
        with st.expander("Edit an active convoy", expanded=False):
            chosen_edit = st.selectbox("Select convoy to edit", [c["convoy_id"] for c in editable], key="edit_convoy_choice")
            current = next(c for c in editable if c["convoy_id"] == chosen_edit)
            current_regs = json.loads(current["registrations"])
            fleet_rows = rows("SELECT registration FROM fleet_trucks WHERE status='AVAILABLE' ORDER BY registration")
            already_used_elsewhere = {
                r for c in active_registry if c["convoy_id"] != chosen_edit
                for r in json.loads(c["registrations"])
            }
            eligible = sorted(set(x["registration"] for x in fleet_rows) - already_used_elsewhere - set(current_regs))
            choices = current_regs + eligible
            with st.form("edit_convoy_form"):
                new_client = st.text_input("Client", value=current["client_name"])
                new_commodity = st.text_input("Commodity", value=current["commodity"])
                new_regs = st.multiselect("Assigned trucks (3–5)", choices, default=current_regs)
                new_lead = st.selectbox("Lead/reference truck", new_regs or current_regs,
                                        index=(new_regs or current_regs).index(current["reference_registration"])
                                        if current["reference_registration"] in (new_regs or current_regs) else 0)
                save_edit = st.form_submit_button("Save convoy changes", type="primary",
                                                  disabled=st.session_state["user_role"]=="Viewer")
                if save_edit:
                    if not new_client.strip() or not new_commodity.strip():
                        st.error("Client and commodity are required.")
                    elif not 3 <= len(new_regs) <= 5:
                        st.error("A convoy must contain between 3 and 5 trucks.")
                    elif new_lead not in new_regs:
                        st.error("The reference truck must be assigned to this convoy.")
                    else:
                        update_convoy(chosen_edit, client_name=new_client.strip(),
                                      commodity=new_commodity.strip(),
                                      registrations=json.dumps(new_regs),
                                      reference_registration=new_lead)
                        st.success("Convoy updated.")
                        st.rerun()

if selected_page == "Convoy Monitoring":
    st.header("CONVOY MONITORING & EXCEPTIONS")
    st.caption("Review convoy status, separation warnings, GPS exceptions and parked trucks.")
    if active_registry:
        st.subheader("Active convoy controls")
        for c in active_registry:
            regs = json.loads(c["registrations"])
            a,b,d = st.columns([2,2,2])
            a.markdown(f"**{c['convoy_id']}**")
            a.caption(f"{c['client_name']} | {c['commodity']} | Lead: {c['reference_registration']}")
            parked = b.checkbox("Operator confirms parked",value=bool(c["manual_parked"]),key=f"park_{c['convoy_id']}", disabled=st.session_state["user_role"]=="Viewer")
            if int(parked)!=int(c["manual_parked"]):
                update_convoy(c["convoy_id"],manual_parked=int(parked)); st.rerun()
            if d.button("Confirm offloaded / close",key=f"off_{c['convoy_id']}", disabled=st.session_state["user_role"]=="Viewer"):
                add_event(c["convoy_id"],"OFFLOADING","DEPARTURE",source="OPERATOR",notes="Offloading confirmed; convoy closed")
                update_convoy(c["convoy_id"],status="OFFLOADED",offloaded_at=iso_now(),manual_parked=0)
                st.success(f"{c['convoy_id']} closed.")
                st.rerun()

# Refresh latest fixes after imports.
active_registry = get_convoys(active_only=True)
assigned_regs = sorted({r for c in active_registry for r in json.loads(c["registrations"])})
latest_rows = latest_gps(assigned_regs) if assigned_regs else []
latest_by_reg = {r["registration"]:r for r in latest_rows}
process_geofences(active_registry,latest_by_reg)

# Evaluate active assigned trucks against their designated lead.
monitor_rows=[]
now=utc_now()
for c in active_registry:
    regs=json.loads(c["registrations"])
    lead=latest_by_reg.get(c["reference_registration"])
    for reg in regs:
        fix=latest_by_reg.get(reg)
        if not fix:
            monitor_rows.append({"convoy_id":c["convoy_id"],"registration":reg,"latitude":None,"longitude":None,
                "distance_km":float("nan"),"speed_kmh":float("nan"),"gps_age_min":float("nan"),
                "stationary_min":0.0,"status":"GPS MISSING","gps_time":None})
            continue
        distance=haversine_km(lead["latitude"],lead["longitude"],fix["latitude"],fix["longitude"]) if lead else float("nan")
        age=(now-parse_utc(fix["gps_time"])).total_seconds()/60 if fix["gps_time"] else float("inf")
        stop=stationary_minutes(reg)
        status=status_for_truck(distance,age,stop,float(fix["speed_kmh"]),float(limit_km),int(stale_mins))
        monitor_rows.append({"convoy_id":c["convoy_id"],"registration":reg,"latitude":fix["latitude"],"longitude":fix["longitude"],
            "distance_km":distance,"speed_kmh":fix["speed_kmh"],"gps_age_min":age,"stationary_min":stop,
            "status":status,"gps_time":fix["gps_time"]})
monitor=pd.DataFrame(monitor_rows)

if selected_page == "Live GPS Tracking":
    st.header("LIVE GPS TRACKING MAP")
    st.caption("Use this page to inspect the latest reported location of each truck. Return to Convoy Monitoring for consolidated convoy status cards and rule checks.")
    st.divider()
    st.header("Live GPS fleet map")
    st.caption("Truck markers show the latest GPS fix received by CONVOY MONITOR. Select a marker to view its registration, convoy, speed, status and GPS timestamp. Map positions update when new GPS data is received and the dashboard refreshes.")
    map_rows = monitor.dropna(subset=["latitude", "longitude"]).copy() if not monitor.empty else pd.DataFrame()
    if not map_rows.empty:
        map_rows["marker_color"] = map_rows["status"].map({
            "OUTSIDE LIMIT": [220, 38, 38, 220],
            "APPROACHING LIMIT": [219, 39, 119, 220],
            "PARKED / STOPPED": [107, 114, 128, 220],
            "STALE GPS": [245, 158, 11, 220],
            "GPS TIME CHECK": [245, 158, 11, 220],
            "STOPPED (UNDER 15 MIN)": [107, 114, 128, 220],
            "GPS MISSING": [107, 114, 128, 180],
        }).apply(lambda value: value if isinstance(value, list) else [22, 163, 74, 220])
        map_rows["speed_label"] = map_rows["speed_kmh"].apply(lambda x: f"{float(x):.1f} km/h" if pd.notna(x) else "N/A")
        map_rows["gps_age_label"] = map_rows["gps_age_min"].apply(lambda x: f"{float(x):.0f} min ago" if pd.notna(x) else "No GPS fix")
        center_lat = float(map_rows["latitude"].mean())
        center_lon = float(map_rows["longitude"].mean())
        truck_layer = pdk.Layer(
            "ScatterplotLayer", data=map_rows, get_position="[longitude, latitude]",
            get_fill_color="marker_color", get_line_color=[255, 255, 255, 230],
            get_radius=140, radius_min_pixels=7, radius_max_pixels=18,
            line_width_min_pixels=1, pickable=True, auto_highlight=True,
        )
        deck = pdk.Deck(
            layers=[truck_layer],
            initial_view_state=pdk.ViewState(latitude=center_lat, longitude=center_lon, zoom=5, pitch=0),
            tooltip={"html": "<b>Truck:</b> {registration}<br/><b>Convoy:</b> {convoy_id}<br/><b>Status:</b> {status}<br/><b>Speed:</b> {speed_label}<br/><b>GPS:</b> {gps_age_label}", "style": {"backgroundColor": "#111827", "color": "white"}},
            map_style="light",
        )
        st.pydeck_chart(deck, use_container_width=True, height=520)
        st.caption(f"Showing {len(map_rows)} truck(s) with GPS coordinates. Trucks without a valid fix are listed in the convoy cards and monitoring table below.")
    else:
        st.info("No truck positions are available yet. Upload a GPS CSV or connect your GPS provider feed to display truck markers here.")

if selected_page == "Convoy Monitoring":
    st.divider()
    st.header("ACTIVE CONVOY STATUS CARDS")
    st.caption("Each convoy is shown as one complete card. Every assigned truck and its latest available operating/GPS information appears inside that card.")
    legend=st.columns(3)
    for col,label,color in zip(legend,["NORMAL · Within limits","WARNING · Attention required","CRITICAL · Rule breached"],["#D6AE42","#E9A83A","#E05252"]):
        col.markdown(f"<div style='background:{color};color:#080808;padding:10px;border-radius:9px;text-align:center;font-weight:800'>{label}</div>",unsafe_allow_html=True)
    fleet_lookup={x['registration']:x for x in rows("SELECT registration,driver_name,trailer_registration,fleet_number,make_model,capacity_tonnes,status FROM fleet_trucks")}
    if not active_registry:
        st.info("No active convoys. Create a convoy to begin monitoring.")
    for c in active_registry:
        group=monitor[monitor["convoy_id"]==c["convoy_id"]].copy() if not monitor.empty else pd.DataFrame()
        regs=json.loads(c["registrations"])
        maxdist=group["distance_km"].max() if not group.empty else float("nan")
        breach_count=int((group["status"]=="OUTSIDE LIMIT").sum()) if not group.empty else 0
        warning_count=int((group["distance_km"]>=warning_km).sum()) if not group.empty else 0
        missing_count=int((group["status"]=="GPS MISSING").sum()) if not group.empty else len(regs)
        stale_count=int(group["status"].isin(["STALE GPS","GPS TIME CHECK"]).sum()) if not group.empty else 0
        parked_count=int((group["status"]=="PARKED / STOPPED").sum()) if not group.empty else 0
        # CRITICAL is reserved for an actual maximum-separation breach.
        if breach_count:
            level,level_label="critical","CRITICAL"
        elif warning_count or missing_count or stale_count:
            level,level_label="warning","WARNING"
        else:
            level,level_label="normal","NORMAL"
        if c["manual_parked"] or (len(regs)>0 and parked_count==len(regs)):
            movement_label="PARKED / STATIONARY"
        elif parked_count:
            movement_label=f"{parked_count} TRUCK(S) STATIONARY"
        else:
            movement_label="MOVEMENT / GPS STATUS"
        truck_cards=[]
        for reg in regs:
            hit=group[group["registration"]==reg]
            row=hit.iloc[0].to_dict() if not hit.empty else {"status":"GPS MISSING","distance_km":float("nan"),"speed_kmh":float("nan"),"gps_age_min":float("nan"),"stationary_min":0,"gps_time":None}
            meta=fleet_lookup.get(reg,{})
            dist=f"{float(row['distance_km']):.1f} km" if pd.notna(row.get("distance_km")) else "No GPS"
            speed=f"{float(row['speed_kmh']):.1f} km/h" if pd.notna(row.get("speed_kmh")) else "—"
            age=f"{float(row['gps_age_min']):.0f} min" if pd.notna(row.get("gps_age_min")) else "No fix"
            gps_time=str(row.get("gps_time") or "No GPS record")
            truck_status=str(row.get("status","GPS MISSING"))
            truck_cards.append(f"<div class='truck-mini'><div><b>{html.escape(reg)}</b></div><div>Driver: {html.escape(str(meta.get('driver_name') or '—'))}</div><div>Trailer: {html.escape(str(meta.get('trailer_registration') or '—'))}</div><div>Truck: {html.escape(str(meta.get('make_model') or meta.get('fleet_number') or '—'))}</div><div>Distance from lead: {dist}</div><div>Speed: {speed}</div><div>GPS age: {age}</div><div>Last GPS: {html.escape(gps_time)}</div><div class='truck-status'>{html.escape(truck_status)}</div></div>")
        furthest=f"{maxdist:.1f} km" if pd.notna(maxdist) else "No GPS"
        card_html=(f"<div class='convoy-status-card {level}'>"
          f"<div class='convoy-card-head'><div class='convoy-card-name'>{html.escape(c['convoy_id'])}</div><span class='convoy-pill {level}'>{level_label}</span></div>"
          f"<div class='convoy-meta'><b>Client:</b> {html.escape(c['client_name'])} &nbsp; | &nbsp; <b>Commodity:</b> {html.escape(c['commodity'])}<br>"
          f"<b>Lead truck:</b> {html.escape(c['reference_registration'])} &nbsp; | &nbsp; <b>Assigned trucks:</b> {len(regs)}<br>"
          f"<b>Movement:</b> {movement_label}</div>"
          f"<div class='convoy-kpis'><span class='convoy-kpi'>Furthest from lead: <b>{furthest}</b></span><span class='convoy-kpi'>Critical breaches: <b>{breach_count}</b></span><span class='convoy-kpi'>Warnings: <b>{warning_count+missing_count+stale_count}</b></span><span class='convoy-kpi'>GPS missing: <b>{missing_count}</b></span></div>"
          f"<div class='truck-grid'>{''.join(truck_cards)}</div></div>")
        st.markdown(card_html,unsafe_allow_html=True)
    st.caption("NORMAL means no rule breach was detected in the latest available GPS records. WARNING includes approaching-limit and GPS-quality issues. CRITICAL means the configured maximum separation has been exceeded. GPS uploads are snapshots, not continuous tracking.")

if selected_page == "Fleet Performance":
    st.divider()
    st.header("FLEET PERFORMANCE — TOUR NUMBER ANALYSIS")
    st.caption("Each movement is a separate Tour Number. A truck can complete many tours without being treated as a duplicate truck. GPS kilometres are calculated from the ordered GPS points assigned to that Tour Number.")
    fleet_options=rows("SELECT registration,capacity_tonnes FROM fleet_trucks WHERE status!='INACTIVE' ORDER BY registration")
    convoy_options=get_convoys()
    if st.session_state.get('user_role') in ('Administrator','Controller') and fleet_options and convoy_options:
        with st.expander("Register a new Tour Number", expanded=False):
            with st.form("tour_register_form", clear_on_submit=True):
                tour_no=st.text_input("Tour Number",placeholder="e.g. TOUR-2026-001").strip().upper()
                a,b=st.columns(2)
                convoy_id=a.selectbox("Convoy",[c['convoy_id'] for c in convoy_options])
                registration=b.selectbox("Truck registration",[x['registration'] for x in fleet_options])
                truck_meta=next(x for x in fleet_options if x['registration']==registration)
                c1,c2=st.columns(2)
                start_date=c1.date_input("Tour start date",value=datetime.now().date())
                start_time=c1.time_input("Tour start time",value=datetime.now().time().replace(second=0,microsecond=0))
                has_end=c2.checkbox("Tour completed / enter end time",value=False)
                end_date=c2.date_input("Tour end date",value=datetime.now().date(),disabled=not has_end)
                end_time=c2.time_input("Tour end time",value=datetime.now().time().replace(second=0,microsecond=0),disabled=not has_end)
                start_dt=datetime.combine(start_date,start_time)
                end_dt=datetime.combine(end_date,end_time) if has_end else None
                d1,d2,d3=st.columns(3)
                rate=d1.number_input("Transport rate per tonne",min_value=0.0,step=1.0)
                currency=d2.selectbox("Rate currency",["USD","ZMW"])
                loaded=d3.number_input("Actual loaded tonnes",min_value=0.0,max_value=100.0,step=0.5)
                notes=st.text_input("Tour notes (optional)")
                if st.form_submit_button("Save Tour Number",type="primary"):
                    if not tour_no or rate<=0 or loaded<=0:
                        st.error("Enter a unique Tour Number, a rate above zero and actual loaded tonnes.")
                    elif loaded>float(truck_meta['capacity_tonnes']):
                        st.error(f"Loaded tonnes exceed this truck's registered maximum capacity of {truck_meta['capacity_tonnes']:.2f} tonnes.")
                    elif end_dt and end_dt<start_dt:
                        st.error("Tour end cannot be earlier than its start.")
                    elif rows("SELECT tour_number FROM tour_records WHERE tour_number=?",(tour_no,)):
                        st.error("That Tour Number already exists. Use a new unique Tour Number for another trip.")
                    else:
                        execute("INSERT INTO tour_records(tour_number,convoy_id,registration,start_time,end_time,rate_per_tonne,rate_currency,loaded_tonnes,capacity_tonnes,created_by,created_at,notes) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",(tour_no,convoy_id,registration,start_dt.isoformat(),end_dt.isoformat() if end_dt else None,float(rate),currency,float(loaded),float(truck_meta['capacity_tonnes']),st.session_state['username'],iso_now(),notes))
                        audit_finance('CREATE','TOUR',tour_no,f'{registration}; convoy={convoy_id}; rate={rate} {currency}/t; loaded={loaded}t')
                        st.success(f"Tour {tour_no} saved."); st.rerun()
    tours=rows("SELECT * FROM tour_records ORDER BY start_time DESC")
    if tours:
        perf_rows=[]
        for tour in tours:
            gps=rows("SELECT latitude,longitude,gps_time FROM gps_history WHERE registration=? AND tour_no=? ORDER BY gps_time",(tour['registration'],tour['tour_number']))
            gps_km=0.0
            for i in range(1,len(gps)):
                gps_km+=haversine_km(gps[i-1]['latitude'],gps[i-1]['longitude'],gps[i]['latitude'],gps[i]['longitude'])
            fuel=rows("SELECT litres,total_cost,currency,transaction_date FROM fuel_transactions WHERE approval_status='APPROVED' AND registration=? AND tour_no=?",(tour['registration'],tour['tour_number']))
            litres=sum(float(x['litres']) for x in fuel)
            fuel_cost_by_currency={}
            for f in fuel:
                cur=str(f['currency'] or 'ZMW').upper(); fuel_cost_by_currency[cur]=fuel_cost_by_currency.get(cur,0.0)+float(f['total_cost'])
            fuel_cost_native='; '.join(f'{v:,.2f} {k}' for k,v in fuel_cost_by_currency.items()) if fuel_cost_by_currency else 'Not allocated'
            max_revenue=float(tour['capacity_tonnes'])*float(tour['rate_per_tonne'])
            actual_revenue=float(tour['loaded_tonnes'])*float(tour['rate_per_tonne'])
            # Convert fuel expenditure to tour rate currency only where a dated FX rate is available.
            fuel_cost_rate=0.0; fx_complete=True
            for f in fuel:
                cur=str(f['currency'] or 'ZMW').upper(); amount=float(f['total_cost'])
                if cur==tour['rate_currency']:
                    fuel_cost_rate+=amount
                else:
                    fx=rows("SELECT usd_per_unit FROM exchange_rates WHERE currency=? AND rate_date<=? ORDER BY rate_date DESC LIMIT 1",(cur,str(f['transaction_date']))) if cur!='USD' else [{'usd_per_unit':1.0}]
                    target_fx=1.0 if tour['rate_currency']=='USD' else None
                    if tour['rate_currency']!='USD':
                        tfx=rows("SELECT usd_per_unit FROM exchange_rates WHERE currency=? AND rate_date<=? ORDER BY rate_date DESC LIMIT 1",(tour['rate_currency'],str(f['transaction_date'])))
                        target_fx=float(tfx[0]['usd_per_unit']) if tfx else None
                    if fx and target_fx and target_fx>0: fuel_cost_rate+=amount*float(fx[0]['usd_per_unit'])/target_fx
                    else: fx_complete=False
            fuel_cost_display=fuel_cost_rate if fx_complete and fuel else None
            perf_rows.append({"Tour Number":tour['tour_number'],"Convoy":tour['convoy_id'],"Truck":tour['registration'],"Start":tour['start_time'],"End":tour['end_time'] or 'In progress',"GPS distance (km)":round(gps_km,2) if len(gps)>=2 else None,"Fuel issued (L)":round(litres,2) if fuel else None,"Fuel (L/100km)":round(litres/gps_km*100,2) if gps_km>0 and fuel else None,"Fuel cost":fuel_cost_native,"Max capacity (t)":tour['capacity_tonnes'],"Loaded (t)":tour['loaded_tonnes'],"Rate / tonne":f"{tour['rate_per_tonne']:,.2f} {tour['rate_currency']}","Revenue at max capacity":max_revenue,"Actual trip revenue":actual_revenue,"Fuel cost in rate currency":fuel_cost_display,"Revenue after fuel":actual_revenue-fuel_cost_display if fuel_cost_display is not None else None,"Max-capacity revenue after fuel":max_revenue-fuel_cost_display if fuel_cost_display is not None else None})
        perf=pd.DataFrame(perf_rows)
        st.subheader("Tour-by-tour performance")
        st.caption("GPS distance is the sum of consecutive GPS point-to-point distances for the same truck and Tour Number. Fuel is allocated only when the fuel transaction has the matching Tour Number. Revenue at maximum capacity is a capacity-based estimate; actual trip revenue uses loaded tonnes.")
        st.dataframe(perf,use_container_width=True,hide_index=True)
        valid_km=perf.dropna(subset=['GPS distance (km)'])
        if not valid_km.empty:
            longest=valid_km.sort_values('GPS distance (km)',ascending=False).iloc[0]
            st.success(f"Highest distance: {longest['Truck']} — {longest['Tour Number']} ({longest['GPS distance (km)']:,.1f} km)")
        valid_fuel=perf.dropna(subset=['Fuel issued (L)'])
        if not valid_fuel.empty:
            most_fuel=valid_fuel.sort_values('Fuel issued (L)',ascending=False).iloc[0]
            st.warning(f"Highest fuel issued: {most_fuel['Truck']} — {most_fuel['Tour Number']} ({most_fuel['Fuel issued (L)']:,.1f} L)")
        st.download_button("Download Tour performance Excel",excel_bytes(perf),file_name="tour_performance_report.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",key="tour_perf_download")
    else:
        st.info("No Tour Numbers registered yet. Create a Tour Number above, upload GPS records with the matching tour_no, and allocate fuel transactions to that same Tour Number.")
    st.caption("Important: fuel issued is not necessarily fuel consumed. Revenue after fuel is a contribution after fuel only, not net profit. It excludes driver allowances, maintenance, tyres, tolls, border costs, insurance and other operating expenses. GPS distance requires at least two timestamped GPS fixes for the truck and Tour Number.")

if selected_page == "Reports & Analytics":
    st.divider()
    st.header("Checkpoint milestones")
    st.caption("Geofence entry/exit can automatically record arrival/departure. Kazungula and GRB crossing should be confirmed by an operator because a GPS radius alone cannot prove a completed crossing.")
    if active_registry:
        chosen=st.selectbox("Convoy for milestone entry",[c["convoy_id"] for c in active_registry],key="milestone_convoy")
        cp=st.selectbox("Checkpoint",CHECKPOINTS)
        typ=st.selectbox("Milestone",MILESTONE_TYPES[cp])
        note=st.text_input("Operator note (optional)")
        if st.button("Record milestone",type="primary", disabled=st.session_state["user_role"]=="Viewer"):
            add_event(chosen,cp,typ,source="OPERATOR",notes=note)
            st.success(f"{chosen}: {cp} {typ} recorded.")
        evs=get_events(chosen)
        if evs:
            st.dataframe(pd.DataFrame(evs)[["checkpoint","event_type","event_time","source","notes"]],use_container_width=True,hide_index=True)
    else:
        st.info("Milestone entry becomes available when a convoy is active.")

    with st.expander("Geofence configuration"):
        st.warning("The default coordinates are disabled placeholders. Enter verified operational coordinates and enable each geofence before relying on automatic events.")
        fences=get_geofences()
        for f in fences:
            with st.form(f"fence_{f['checkpoint']}"):
                st.markdown(f"**{f['checkpoint']}**")
                x,y,z=st.columns(3)
                lat=x.number_input("Latitude",value=float(f["latitude"]),format="%.6f",key=f"lat_{f['checkpoint']}")
                lon=y.number_input("Longitude",value=float(f["longitude"]),format="%.6f",key=f"lon_{f['checkpoint']}")
                radius=z.number_input("Radius (km)",min_value=0.1,max_value=30.0,value=float(f["radius_km"]),key=f"rad_{f['checkpoint']}")
                enabled=st.checkbox("Enable geofence",value=bool(f["enabled"]),key=f"en_{f['checkpoint']}")
                if st.form_submit_button("Save geofence", disabled=st.session_state["user_role"]=="Viewer"):
                    execute("UPDATE checkpoint_geofences SET latitude=?,longitude=?,radius_km=?,enabled=? WHERE checkpoint=?",
                            (lat,lon,radius,int(enabled),f["checkpoint"]))
                    st.success(f"{f['checkpoint']} geofence saved."); st.rerun()

    st.divider()
    st.header("Find a specific truck")
    st.caption("Search by full or partial horse/trailer registration. The lookup checks active assignments and offloaded convoy history.")
    truck_query = st.text_input(
        "Truck registration search",
        placeholder="e.g. ABC123 or part of a registration",
        key="truck_registration_search",
    ).strip().casefold()

    if truck_query:
        registry_matches = []
        for convoy_record in get_convoys():
            convoy_regs = json.loads(convoy_record["registrations"])
            for registration in convoy_regs:
                if truck_query in registration.casefold():
                    registry_matches.append({
                        "Truck registration": registration,
                        "Convoy ID": convoy_record["convoy_id"],
                        "Client": convoy_record["client_name"],
                        "Commodity": convoy_record["commodity"],
                        "Assignment status": convoy_record["status"],
                        "Reference truck": convoy_record["reference_registration"],
                        "Manual parked": "Yes" if convoy_record["manual_parked"] else "No",
                        "Offloaded at": convoy_record["offloaded_at"] or "",
                    })

        if registry_matches:
            matches_df = pd.DataFrame(registry_matches)
            st.dataframe(matches_df, use_container_width=True, hide_index=True)
            active_match_regs = set(
                matches_df.loc[matches_df["Assignment status"] == "ACTIVE", "Truck registration"]
            )
            if active_match_regs and not monitor.empty:
                live_matches = monitor[monitor["registration"].isin(active_match_regs)].copy()
                if not live_matches.empty:
                    st.markdown("**Latest monitoring information**")
                    st.dataframe(live_matches, use_container_width=True, hide_index=True)
                else:
                    st.info("The truck is assigned to an active convoy, but no GPS fix has been received yet.")
            elif not active_match_regs:
                st.info("This truck appears only in offloaded convoy history; it is not currently assigned to an active convoy.")
        else:
            st.warning("No truck registration matching that search was found in convoy assignments.")

    st.header("Truck monitoring detail")
    if not monitor.empty:
        st.dataframe(monitor,use_container_width=True,hide_index=True)
    else:
        st.info("Truck-level GPS details will appear after valid GPS history is imported.")

    st.header("Reports — convoys still in transit")
    report=build_transit_report(active_registry,latest_by_reg)
    st.caption("All ACTIVE convoys are included, including manually parked or automatically stationary convoys. A convoy leaves this report only after an operator confirms offloading.")
    st.dataframe(report,use_container_width=True,hide_index=True)
    try:
        data_xlsx=excel_bytes(report)
        st.download_button("⬇ Download Excel — Convoys in Transit",data=data_xlsx,
            file_name=f"convoys_in_transit_{utc_now():%Y%m%d_%H%M}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")
    except Exception as exc:
        st.error(f"Excel export unavailable: {exc}. Install openpyxl from requirements.txt.")

    with st.expander("Offloaded convoy history"):
        closed=[c for c in get_convoys() if c["status"]=="OFFLOADED"]
        if closed:
            st.dataframe(pd.DataFrame([{"Convoy ID":c["convoy_id"],"Client":c["client_name"],"Commodity":c["commodity"],
                "Registrations":", ".join(json.loads(c["registrations"])),"Offloaded at":c["offloaded_at"]} for c in closed]),
                use_container_width=True,hide_index=True)
        else:
            st.write("No offloaded convoys recorded yet.")

    

if selected_page in ("Fleet Management", "Fuel Management"):
    if selected_page == "Fleet Management":
        st.header("FLEET MANAGEMENT")
        st.caption("Maintain registered trucks, drivers, trailers, fleet capacity and availability.")
    else:
        st.header("FUEL MANAGEMENT")
        st.caption("Upload fuel reports, validate duplicates, approve transactions and review fuel records.")
    render_finance_module()

if selected_page == "Reports & Analytics":
    st.header("REPORTS & ANALYTICS")
    st.caption("Operational milestones, transit reports, offloaded history, financial reports and audit records.")
    render_finance_module()

st.caption(f"{APP_NAME} | {COMPANY} | Signed in as {st.session_state['username']} | Database: {DB_PATH.resolve()}")
