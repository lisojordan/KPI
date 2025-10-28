# pcf_bot4.py
# Requisitos: python >=3.10, google-api-python-client, google-auth-oauthlib, pandas, numpy,
# xlsxwriter, openpyxl, plotly, requests (no se usa API FX), zoneinfo

import os
import re
import json
import base64
import mimetypes
import time as pytime
import shutil
from decimal import Decimal, InvalidOperation
from collections import defaultdict
from datetime import datetime, time, timedelta, timezone, date
from email.message import EmailMessage
from email.utils import parsedate_to_datetime, parseaddr
import argparse
import pickle
import logging
from logging.handlers import RotatingFileHandler

import numpy as np
import pandas as pd
from zoneinfo import ZoneInfo

from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials

try:
    from openpyxl.utils.exceptions import InvalidFileException
except Exception:
    InvalidFileException = Exception

# ================= Config =================
SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.send",
]
ART = ZoneInfo("America/Argentina/Buenos_Aires")

OUT_XLSX = "pcf_panel_por_area.xlsx"
OUT_HTML = "pcf_dashboard.html"
LOGO_URL = "https://acdn-us.mitiendanube.com/stores/001/256/819/themes/common/logo-103273082-1651087536-9b3ec8ec061074b4f22d0c048a92a3441651087536-480-0.webp"

EMAIL_TO = [
    "l.a.martinez@dunlop.com.ar",
    "lisandro_martinez@hotmail.com",
    "lisojordan@gmail.com",
]

VIAJES_XLSX_PATH = r"\\datos\D\Producción\Ponce facturacion\VIAJES DUNLOP 2025 PONCE.xlsx"

STATE_DIR = ".pcfbot"
STATE_FILE = os.path.join(STATE_DIR, "state.json")
DF_ALL_PKL = os.path.join(STATE_DIR, "df_all.pkl")
LAST_OK_HTML = os.path.join(STATE_DIR, "last_ok_html.path")

# Cantidad de meses para barras y tablas
BARS_MONTHS = 84

# Filtro de outliers para HTML
MAX_HOURS_HTML = 360.0  # h hábiles

# Listas base
COMERCIAL = {
    "c.e.olmedo@dunlop.com.ar","a.i.orazi@dunlop.com.ar","e.d.reidmaier@dunlop.com.ar",
    "r.f.igounet@dunlop.com.ar","r.v.giaccio@dunlop.com.ar","j.p.lomazzi@dunlop.com.ar",
    "j.i.freije@dunlop.com.ar","m.b.stutz@dunlop.com.ar","m.clarke@dunlop.com.ar",
}
INGENIERIA = {
    "e.sakayeva@dunlop.com.ar","j.i.pereira@dunlop.com.ar","j.r.garcia@dunlop.com.ar",
    "l.a.martinez@dunlop.com.ar","g.d.siliprandi@dunlop.com.ar","g.spangenberg@dunlop.com.ar",
    "j.v.fidalgo@dunlop.com.ar","n.b.agis@dunlop.com.ar","j.c.moriconi@dunlop.com.ar",
    "m.b.giurbino_rosas@dunlop.com.ar","m.e.valenzuela@dunlop.com.ar",
}
COSTOS = {"c.d.weber@dunlop.com.ar"}
CALIDAD = {"n.a.maya_gonzalez@dunlop.com.ar","f.g.kaliman@dunlop.com.ar","a.g.colecchia@dunlop.com.ar"}

# Regex
PCF_RX = re.compile(
    r"(?i)\bPCF[\s_\-\/]*([0-9]{3,})(?:[\s_\-\/]*[-_\/][\s_\-\/]*\d+)?"
)
RE_PREFIX = re.compile(r'^(?:(?:re|fw|fwd|rv|答复|転送|回复)\s*:)+\s*', re.IGNORECASE)
FACT_NAME_RX = re.compile(r"^fact.*\.txt$", re.IGNORECASE)

MESES_ES = [
    "enero","febrero","marzo","abril","mayo","junio",
    "julio","agosto","septiembre","octubre","noviembre","diciembre"
]

# SLA
SLA_HOURS_ING  = 24.0
SLA_HOURS_COST = 24.0
SLA_HOURS_QUAL = 36.0

# Alarmas
ALARM_BUSINESS_HOURS = 40.0

# ==== FX desde CSV local ====
FX_CSV_PATH = r"C:\Users\Lisandro\PCFbot\tipos-de-cambio-historicos.csv"
FX_COL_PRIORITY = ["dolar_oficial_venta", "dolar_referencia_com_3500", "dolar_estadounidense"]
FX_MAX_BACK_DAYS = 15  # fallback hacia atrás

# ================= Logging =================
def setup_logging():
    os.makedirs(STATE_DIR, exist_ok=True)
    log_path = os.path.join(STATE_DIR, "pcfbot.log")

    fh = RotatingFileHandler(log_path, maxBytes=1_500_000, backupCount=3, encoding="utf-8")
    ch = logging.StreamHandler()
    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    fh.setFormatter(fmt)
    ch.setFormatter(fmt)

    root = logging.getLogger()
    root.handlers.clear()
    root.setLevel(logging.INFO)
    root.addHandler(fh)
    root.addHandler(ch)

setup_logging()

# ================= Estado =================
def ensure_state_dir():
    os.makedirs(STATE_DIR, exist_ok=True)

def _state_defaults():
    return {
        "ignored_alarms": [],
        "start_year": None,
        "last_internal_ms": None,
        "kpi_log_history": {},           # "YYYY-MM" -> {pct, fact_value, fact_date, viajes_sum, sheet}
        "fact_global_history": {},       # "YYYY-MM" -> {"value": float, "date": "YYYY-MM-DD", "fname": str}
    }

def load_state():
    ensure_state_dir()
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                st = json.load(f)
        except Exception:
            st = {}
    else:
        st = {}
    defaults = _state_defaults()
    for k, v in defaults.items():
        st.setdefault(k, v)
    return st

def save_state(st):
    ensure_state_dir()
    tmp = STATE_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=2)
    os.replace(tmp, STATE_FILE)

# ================= Gmail Auth =================
def gmail_service():
    creds = None
    token_path = os.path.join(STATE_DIR, "token.json")
    if os.path.exists(token_path):
        creds = Credentials.from_authorized_user_file(token_path, SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except Exception:
                creds = None
        if not creds:
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0, prompt="consent", access_type="offline")
        with open(token_path, "w", encoding="utf-8") as f:
            f.write(creds.to_json())
    return build("gmail", "v1", credentials=creds)

# ================= Email send =================
def send_results_via_email(svc, to_addrs, subject: str, body_text: str, attachments: list[str]):
    msg = EmailMessage()
    msg["To"] = ", ".join(to_addrs)
    msg["Subject"] = subject
    msg.set_content(body_text)

    for path in attachments:
        if not os.path.exists(path):
            continue
        ctype, enc = mimetypes.guess_type(path)
        if ctype is None or enc is not None:
            ctype = "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        with open(path, "rb") as f:
            data = f.read()
        fname = os.path.basename(path)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=fname)

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode()
    backoff = 1
    for _ in range(6):
        try:
            svc.users().messages().send(userId="me", body={"raw": raw}).execute()
            logging.info(f"Email enviado a {msg['To']}")
            return
        except HttpError as e:
            code = getattr(e, "status_code", None) or getattr(getattr(e, "resp", None), "status", None)
            if code in (403, 429, 500, 503):
                pytime.sleep(backoff)
                backoff = min(backoff * 2, 60)
                continue
            raise

# ================= Helpers =================
def norm_subject(s: str) -> str:
    return RE_PREFIX.sub("", s or "").strip()

def iter_parts(payload):
    stack = [payload]
    while stack:
        p = stack.pop()
        if p.get("parts"):
            stack.extend(p["parts"])
        yield p

def get_hdr(headers, name):
    nl = name.lower()
    for h in headers:
        if h["name"].lower() == nl:
            return h["value"]
    return ""

def parse_msg(msg):
    headers = msg["payload"]["headers"]
    subj = get_hdr(headers, "Subject")
    from_raw = get_hdr(headers, "From")
    from_email = parseaddr(from_raw)[1].lower()
    date_s = get_hdr(headers, "Date")
    internal = int(msg.get("internalDate", "0"))
    try:
        dt = parsedate_to_datetime(date_s)
        dt = dt.replace(tzinfo=timezone.utc) if dt.tzinfo is None else dt.astimezone(timezone.utc)
    except Exception:
        dt = datetime.fromtimestamp(internal/1000, tz=timezone.utc)
    filenames = [p.get("filename") for p in iter_parts(msg["payload"]) if p.get("filename")]
    return subj, from_email, dt, filenames, internal

def _norm_tokens(s: str) -> str:
    return re.sub(r'[_\s\-\/]+', ' ', s or '').strip()

def normalize_pcf_tag(s: str) -> str:
    if not s:
        return s
    m = PCF_RX.search(s)
    if not m:
        m2 = re.search(r"(\d{3,})", s)
        return f"PCF {m2.group(1)}" if m2 else s
    digits = m.group(1)
    return f"PCF {digits}"

def extract_pcf_all(subject, filenames):
    found = set()
    base = _norm_tokens(norm_subject(subject or ""))
    for m in PCF_RX.finditer(base):
        found.add(f"PCF {m.group(1)}")
    for fn in filenames or []:
        if not fn:
            continue
        norm_fn = _norm_tokens(fn)
        for m in PCF_RX.finditer(norm_fn):
            found.add(f"PCF {m.group(1)}")
    return sorted(found)

def _extract_msg_text(msg) -> str:
    texts = []
    for part in iter_parts(msg.get("payload", {})):
        mime = part.get("mimeType") or ""
        body = part.get("body", {})
        data = None
        if "data" in body:
            try:
                data = base64.urlsafe_b64decode(body["data"].encode())
            except Exception:
                data = None
        elif "attachmentId" in body and mime in ("text/plain","text/html","text/csv","application/octet-stream"):
            try:
                att = msg["_svc"].users().messages().attachments().get(
                    userId="me", messageId=msg["id"], id=body["attachmentId"]
                ).execute()
                data = base64.urlsafe_b64decode(att["data"].encode())
            except Exception:
                data = None
        if not data:
            continue
        try:
            s = data.decode("utf-8", errors="ignore")
        except Exception:
            try:
                s = data.decode("latin-1", errors="ignore")
            except Exception:
                s = ""
        if "html" in mime:
            s = re.sub(r"<[^>]+>", " ", s)
        texts.append(s)
    return " ".join(texts) if texts else ""

# ================= Horas hábiles =================
def business_hours_overlap(start_utc, end_utc, tz=ART, h0=8, h1=17) -> float:
    if end_utc is None or start_utc is None or end_utc <= start_utc:
        return 0.0
    s = start_utc.astimezone(tz)
    e = end_utc.astimezone(tz)
    day = s.date()
    end_day = e.date()
    total = timedelta(0)
    while day <= end_day:
        if datetime.combine(day, time(0, 0), tzinfo=tz).weekday() < 5:
            ws = datetime.combine(day, time(h0, 0), tzinfo=tz)
            we = datetime.combine(day, time(h1, 0), tzinfo=tz)
            a = max(ws, s)
            b = min(we, e)
            if b > a:
                total += (b - a)
        day += timedelta(1)
    return total.total_seconds() / 3600.0

# ================= Gmail scan =================
def gmail_list_with_backoff(svc, **kwargs):
    backoff = 1
    while True:
        try:
            logging.debug(f"Gmail list kwargs={kwargs}")
            return svc.users().messages().list(userId="me", **kwargs).execute()
        except HttpError as e:
            code = getattr(e, "status_code", None) or getattr(getattr(e, "resp", None), "status", None)
            if code in (403, 429, 500, 503):
                pytime.sleep(backoff)
                backoff = min(backoff * 2, 60)
                continue
            raise

def gmail_get_with_backoff(svc, msg_id):
    backoff = 1
    for _ in range(6):
        try:
            m = svc.users().messages().get(userId="me", id=msg_id, format="full").execute()
            m["_svc"] = svc
            return m
        except HttpError as e:
            code = getattr(e, "status_code", None) or getattr(getattr(e, "resp", None), "status", None)
            if code in (403, 429, 500, 503):
                pytime.sleep(backoff)
                backoff = min(backoff * 2, 60)
                continue
            raise

def build_query(start_year: int, days_back: int, last_internal_ms: int | None) -> str:
    base = '(-in:spam -in:trash) (subject:PCF OR filename:PCF)'
    if last_internal_ms:
        return f'{base} newer_than:{days_back}d'
    else:
        return f'{base} after:{start_year}/01/01'

def collect_messages(svc, gmail_query: str, last_internal_ms: int | None):
    pcf_bucket = defaultdict(list)
    next_token = None
    max_internal_ms = last_internal_ms or 0

    thread_to_pcfs: dict[str, set[str]] = {}
    digits_to_pcf: dict[str, str] = {}

    # Cargar histórico para normalizar etiquetas
    hist_df = None
    if os.path.exists(DF_ALL_PKL):
        try:
            with open(DF_ALL_PKL, "rb") as f:
                hist_df = pickle.load(f)
            if isinstance(hist_df, pd.DataFrame) and not hist_df.empty and "PCF" in hist_df.columns:
                for t in hist_df["PCF"].dropna().unique().tolist():
                    digits_m = re.search(r"(\d{3,})", str(t))
                    if digits_m:
                        digits = digits_m.group(1)
                        digits_to_pcf[digits] = f"PCF {digits}"
        except Exception:
            pass

    while True:
        resp = gmail_list_with_backoff(svc, q=gmail_query, maxResults=500, pageToken=next_token)
        for meta in resp.get("messages", []):
            m = gmail_get_with_backoff(svc, meta["id"])
            subj, from_email, dt, filenames, internal = parse_msg(m)
            thread_id = m.get("threadId")

            if last_internal_ms and internal <= last_internal_ms:
                continue

            tags = set(extract_pcf_all(subj, filenames))

            if not tags and thread_id in thread_to_pcfs and thread_to_pcfs[thread_id]:
                tags = set(thread_to_pcfs[thread_id])

            if not tags and from_email in COSTOS:
                body_text = _extract_msg_text(m)
                combined = f"{subj or ''} {body_text or ''}"
                for num in re.findall(r"\b(\d{3,})\b", combined):
                    if num in digits_to_pcf:
                        tags.add(digits_to_pcf[num])

            if tags:
                if thread_id:
                    thread_to_pcfs.setdefault(thread_id, set()).update(tags)
                for t in tags:
                    dm = re.search(r"(\d{3,})", t)
                    if dm:
                        digits = dm.group(1)
                        digits_to_pcf.setdefault(digits, f"PCF {digits}")

                for ptag in tags:
                    pcf_bucket[ptag].append({
                        "subj": subj, "from": from_email, "dt": dt,
                        "msg_id": meta["id"], "thread_id": thread_id,
                    })

            if internal > max_internal_ms:
                max_internal_ms = internal

        next_token = resp.get("nextPageToken")
        if not next_token:
            break

    return pcf_bucket, max_internal_ms

# ================= Contactos dinámicos =================
def load_contacts():
    path = os.path.join(STATE_DIR, "contacts.json")

    def _to_set(lst):
        return set([s.lower() for s in lst]) if lst else set()

    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                j = json.load(f)
            c1 = _to_set(j.get("COMERCIAL"))
            c2 = _to_set(j.get("INGENIERIA"))
            c3 = _to_set(j.get("COSTOS"))
            c4 = _to_set(j.get("CALIDAD"))
            return (c1 or COMERCIAL, c2 or INGENIERIA, c3 or COSTOS, c4 or CALIDAD)
        except Exception as e:
            logging.warning(f"No se pudo leer contacts.json: {e}")
    return COMERCIAL, INGENIERIA, COSTOS, CALIDAD

# ================= DataFrames =================
def build_dataframes(pcf_bucket):
    global COMERCIAL, INGENIERIA, COSTOS, CALIDAD
    COMERCIAL, INGENIERIA, COSTOS, CALIDAD = load_contacts()

    rows = []
    for pcf, lst in pcf_bucket.items():
        lst.sort(key=lambda x: x["dt"])
        inicio = next((x for x in lst if x["from"] in COMERCIAL), None)
        if not inicio:
            continue
        t0 = inicio["dt"]
        asunto_base = norm_subject(inicio["subj"])

        ing_msg    = next((x for x in lst if x["dt"] > t0 and x["from"] in INGENIERIA), None)
        costos_msg = next((x for x in lst if x["dt"] > t0 and x["from"] in COSTOS), None)
        calidad_msg= next((x for x in lst if x["dt"] > t0 and x["from"] in CALIDAD), None)

        ing_dt = ing_msg["dt"] if ing_msg else None
        costos_dt = costos_msg["dt"] if costos_msg else None
        calidad_dt = calidad_msg["dt"] if calidad_msg else None

        rows.append({
            "PCF": pcf,
            "Asunto": asunto_base,
            "Iniciador (Comercial)": inicio["from"],
            "Fecha inicio (UTC)": t0.isoformat(),
            "Fecha inicio (ART)": t0.astimezone(ART).isoformat(),

            "Primera resp. Ingeniería (UTC)": ing_dt.isoformat() if ing_dt else None,
            "Primera resp. Ingeniería (ART)": ing_dt.astimezone(ART).isoformat() if ing_dt else None,
            "Δ a Ingeniería [h hábiles]": business_hours_overlap(t0, ing_dt) if ing_dt else None,
            "Resp Ingeniería": ing_msg["from"] if ing_msg else None,

            "Primera resp. Costos (UTC)": costos_dt.isoformat() if costos_dt else None,
            "Primera resp. Costos (ART)": costos_dt.astimezone(ART).isoformat() if costos_dt else None,
            "Δ a Costos [h hábiles]": business_hours_overlap(t0, costos_dt) if costos_dt else None,
            "Resp Costos": costos_msg["from"] if costos_msg else None,

            "Primera resp. Calidad (UTC)": calidad_dt.isoformat() if calidad_dt else None,
            "Primera resp. Calidad (ART)": calidad_dt.astimezone(ART).isoformat() if calidad_dt else None,
            "Δ a Calidad [h hábiles]": business_hours_overlap(t0, calidad_dt) if calidad_dt else None,
            "Resp Calidad": calidad_msg["from"] if calidad_msg else None,

            "Thread ID (primero)": inicio["thread_id"],
        })
    df_all = pd.DataFrame(rows)
    if df_all.empty:
        return df_all, df_all

    df_all["PCF"] = df_all["PCF"].astype(str).map(normalize_pcf_tag)

    df_all["t0"]    = pd.to_datetime(df_all["Fecha inicio (ART)"],    utc=True, errors="coerce").dt.tz_convert(ART)
    df_all["ting"]  = pd.to_datetime(df_all["Primera resp. Ingeniería (ART)"], utc=True, errors="coerce").dt.tz_convert(ART)
    df_all["tcost"] = pd.to_datetime(df_all["Primera resp. Costos (ART)"],     utc=True, errors="coerce").dt.tz_convert(ART)
    df_all["tcal"]  = pd.to_datetime(df_all["Primera resp. Calidad (ART)"],    utc=True, errors="coerce").dt.tz_convert(ART)

    df_all["Hrs hábiles ING"]     = pd.to_numeric(df_all["Δ a Ingeniería [h hábiles]"], errors="coerce")
    df_all["Hrs hábiles COSTOS"]  = pd.to_numeric(df_all["Δ a Costos [h hábiles]"], errors="coerce")
    df_all["Hrs hábiles CALIDAD"] = pd.to_numeric(df_all["Δ a Calidad [h hábiles]"], errors="coerce")

    t0_local_naive = df_all["t0"].dt.tz_localize(None)
    df_all["Mes"]    = t0_local_naive.dt.to_period("M").dt.to_timestamp()
    df_all["Semana"] = t0_local_naive.dt.to_period("W-MON").apply(lambda p: p.start_time)
    df_all["Año"]    = t0_local_naive.dt.year

    df_all["SLA_ING"]     = df_all["Hrs hábiles ING"].le(SLA_HOURS_ING)
    df_all["SLA_COSTOS"]  = df_all["Hrs hábiles COSTOS"].le(SLA_HOURS_COST)
    df_all["SLA_CALIDAD"] = df_all["Hrs hábiles CALIDAD"].le(SLA_HOURS_QUAL)

    df_complete = df_all[
        df_all["Δ a Ingeniería [h hábiles]"].notna()
        & df_all["Δ a Costos [h hábiles]"].notna()
        & df_all["Δ a Calidad [h hábiles]"].notna()
    ].copy()

    return df_all, df_complete

# ================= Agregados =================
def build_aggregates(df_all: pd.DataFrame, df: pd.DataFrame):
    if df_all.empty:
        return {}, {}, [], pd.DataFrame()

    # Volúmenes por mes
    m_cnt_tot = (
        df_all.groupby("Mes", as_index=False)["PCF"]
        .nunique()
        .rename(columns={"PCF": "PCF emitidos"})
        .sort_values("Mes")
    )
    now_art = datetime.now(ART)
    mes_actual = pd.Timestamp(datetime(now_art.year, now_art.month, 1))
    if not m_cnt_tot.empty:
        ultimo_mes_datos = m_cnt_tot["Mes"].max().to_period("M").to_timestamp()
        end_month = max(ultimo_mes_datos, mes_actual)
    else:
        end_month = mes_actual

    full_idx = pd.period_range(end=end_month.to_period("M"),
                               periods=BARS_MONTHS, freq="M").to_timestamp()

    m_cnt_full = (
        m_cnt_tot.set_index("Mes")
                 .reindex(full_idx, fill_value=0)
                 .astype({"PCF emitidos": int})
                 .rename_axis("Mes")
                 .reset_index()
                 .sort_values("Mes")
    )
    barsN = m_cnt_full.copy()

    # Métricas por mes
    metrics = df.groupby("Mes").agg(
        ing_avg=("Hrs hábiles ING","mean"),
        cost_avg=("Hrs hábiles COSTOS","mean"),
        qual_avg=("Hrs hábiles CALIDAD","mean"),
        ing_p50=("Hrs hábiles ING", lambda s: np.nanpercentile(s.dropna(), 50) if s.notna().any() else np.nan),
        ing_p75=("Hrs hábiles ING", lambda s: np.nanpercentile(s.dropna(), 75) if s.notna().any() else np.nan),
        ing_p90=("Hrs hábiles ING", lambda s: np.nanpercentile(s.dropna(), 90) if s.notna().any() else np.nan),
    ).reset_index().sort_values("Mes")

    m_avg48 = (
        metrics.set_index("Mes")
               .reindex(full_idx)
               .rename_axis("Mes")
               .reset_index()
               .sort_values("Mes")
               .rename(columns={
                   "ing_avg":"Prom. hrs hábiles ING",
                   "cost_avg":"Prom. hrs hábiles COSTOS",
                   "qual_avg":"Prom. hrs hábiles CALIDAD",
                   "ing_p50":"P50 ING", "ing_p75":"P75 ING", "ing_p90":"P90 ING"
               })
    )
    monthly = {
        "cnt_tot": m_cnt_tot,
        "barsN": barsN,
        "avg48": m_avg48
    }
    monthly["last24avg"] = m_avg48.sort_values("Mes").tail(24).reset_index(drop=True)

    # Pies año actual
    yr = int(datetime.now(ART).year)
    y_all = df_all[df_all["Año"] == yr]
    y_comp = df[df["Año"] == yr]

    def _safe_value_counts(df_, col):
        if df_ is None or df_.empty or col not in df_.columns:
            return pd.DataFrame(columns=["Label","PCF"])
        s = df_[col].dropna()
        if s.empty:
            return pd.DataFrame(columns=["Label","PCF"])
        out = s.value_counts(dropna=False).reset_index()
        out.columns = ["Label","PCF"]
        out["PCF"] = pd.to_numeric(out["PCF"], errors="coerce").fillna(0).astype(int)
        out = out.sort_values(["PCF","Label"], ascending=[False, True]).reset_index(drop=True)
        return out

    pies = {
        "year": yr,
        "comm": _safe_value_counts(y_all, "Iniciador (Comercial)"),
        "ing":  _safe_value_counts(y_comp, "Resp Ingeniería"),
        "cost": _safe_value_counts(y_comp, "Resp Costos"),
        "qual": _safe_value_counts(y_comp, "Resp Calidad"),
    }
    for k in ("comm","ing","cost","qual"):
        if not pies[k].empty:
            pies[k] = pies[k][pies[k]["PCF"] > 0]

    # Tarjetas KPI 12 meses
    now_art = datetime.now(ART)
    base = datetime(now_art.year, now_art.month, 1, tzinfo=ART)
    months_12 = []
    for k in range(11, -1, -1):
        mstart = (base - pd.DateOffset(months=k)).to_pydatetime().replace(tzinfo=ART)
        mend = (mstart + pd.DateOffset(months=1) - pd.DateOffset(seconds=1)).to_pydatetime().replace(tzinfo=ART)
        months_12.append((mstart, mend))

    month_kpis = []
    def _area_stats(sub, col_hours, thr_hours, lim_avg):
        s = pd.to_numeric(sub[col_hours], errors="coerce").dropna()
        if s.empty:
            return None, None, "amarillo"
        avg = float(s.mean())
        pct = float((s <= thr_hours).mean() * 100.0)
        ok = (avg < lim_avg and pct >= 80.0)
        borderline = (not ok) and ((avg < lim_avg * 1.10) or (pct >= 72.0))
        status = "verde" if ok else ("amarillo" if borderline else "rojo")
        return avg, pct, status

    for mstart, mend in months_12:
        sub = df[(df["t0"] >= mstart) & (df["t0"] <= mend)]
        sub_all = df_all[(df_all["t0"] >= mstart) & (df_all["t0"] <= mend)]
        pcf_mes = int(sub_all["PCF"].nunique()) if not sub_all.empty else 0

        ing_avg, ing_pct, ing_stat     = _area_stats(sub, "Hrs hábiles ING",     24, 8)
        cost_avg, cost_pct, cost_stat  = _area_stats(sub, "Hrs hábiles COSTOS",  24, 8)
        qual_avg, qual_pct, qual_stat  = _area_stats(sub, "Hrs hábiles CALIDAD", 36, 36)
        month_kpis.append({
            "label": mstart.strftime("%Y-%m"),
            "pcf": pcf_mes,
            "avg_ing": ing_avg, "avg_cost": cost_avg, "avg_qual": qual_avg,
            "sla_ing": ing_pct, "sla_cost": cost_pct, "sla_qual": qual_pct,
            "sem_ing": ing_stat, "sem_cost": cost_stat, "sem_qual": qual_stat,
        })

    # Alarmas 90 días
    now_art2 = datetime.now(ART)
    base3 = now_art2 - pd.DateOffset(days=90)
    pending = df_all[(df_all["t0"] >= base3)]
    alarms = []
    for _, r in pending.iterrows():
        miss = []
        if pd.isna(r["Δ a Ingeniería [h hábiles]"]): miss.append("Ingeniería")
        if pd.isna(r["Δ a Costos [h hábiles]"]):     miss.append("Costos")
        if pd.isna(r["Δ a Calidad [h hábiles]"]):    miss.append("Calidad")
        if miss:
            now_utc = datetime.now(timezone.utc)
            t0_utc = pd.to_datetime(r["Fecha inicio (UTC)"], errors="coerce", utc=True)
            if pd.notna(t0_utc) and business_hours_overlap(t0_utc, now_utc) > ALARM_BUSINESS_HOURS:
                alarms.append({
                    "PCF": r["PCF"],
                    "Emisor": r["Iniciador (Comercial)"],
                    "Fecha": r["t0"].astimezone(ART).strftime("%Y-%m-%d %H:%M"),
                    "Sector sin respuesta": ", ".join(miss)
                })
    alarms_df = pd.DataFrame(alarms)
    return monthly, pies, month_kpis, alarms_df

# ================= TXT helpers (parsing numéricas ES) =================
def _parse_decimal_es_all(s: str) -> list[Decimal]:
    """
    Extrae números estilo ES: permite puntos de miles y coma decimal.
    Ej: '1.144.237.441,75' -> Decimal('1144237441.75')
    """
    # Encontrar tokens con posibles miles(.) y decimales(,)
    num_rx = re.compile(r"\d{1,3}(?:\.\d{3})*(?:,\d+)?|\d+(?:,\d+)?")
    vals = []
    for m in num_rx.finditer(s or ""):
        token = m.group(0)
        try:
            # Normalizar: quitar puntos de miles y cambiar coma por punto
            d = Decimal(token.replace(".", "").replace(",", "."))
            vals.append(d)
        except InvalidOperation:
            continue
    return vals

def _decode_bytes_best(data: bytes) -> str | None:
    for enc in ("utf-8","latin-1","cp1252"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return None

def _last_nonempty_line(text: str) -> str | None:
    for line in reversed([ln.strip() for ln in (text or "").splitlines()]):
        if line:
            return line
    return None

def _get_first_value_of_last_line(text: str) -> Decimal | None:
    last = _last_nonempty_line(text or "")
    if not last:
        return None
    nums = _parse_decimal_es_all(last)
    return nums[0] if nums else None

def _get_last_value_of_last_line(text: str) -> Decimal | None:
    last = _last_nonempty_line(text or "")
    if not last:
        return None
    nums = _parse_decimal_es_all(last)
    return nums[-1] if nums else None

# ================= TXT “fact*.txt” =================
def _gmail_query_window_art(d0: date, d1_excl: date) -> str:
    return f'after:{d0.strftime("%Y/%m/%d")} before:{d1_excl.strftime("%Y/%m/%d")} filename:txt -in:spam -in:trash'

def get_facturado_ml_hoy(svc, max_days_back: int = 3) -> tuple[Decimal|None, str|None, str]:
    query = 'newer_than:4d filename:txt -in:spam -in:trash'
    try:
        resp = gmail_list_with_backoff(svc, q=query, maxResults=200)
    except HttpError as e:
        reason = f"Gmail list error: {e}"
        logging.warning(reason)
        return None, None, reason

    metas = resp.get("messages", [])
    if not metas:
        reason = "No se hallaron txt recientes"
        logging.info(reason)
        return None, None, reason

    by_day_latest: dict[date, tuple[int, str, Decimal]] = {}
    for meta in metas:
        try:
            m = gmail_get_with_backoff(svc, meta["id"])
            internal = int(m.get("internalDate","0"))
            dt_utc = datetime.fromtimestamp(internal/1000, tz=timezone.utc)
            d_art = dt_utc.astimezone(ART).date()
            for part in iter_parts(m.get("payload", {})):
                fname = (part.get("filename") or "").strip()
                mime  = part.get("mimeType") or ""
                if not fname or not FACT_NAME_RX.match(fname):
                    continue
                if mime not in ("text/plain","application/octet-stream","text/csv","text/html"):
                    continue
                body = part.get("body", {})
                data = None
                if "data" in body:
                    data = base64.urlsafe_b64decode(body["data"].encode())
                elif "attachmentId" in body:
                    att = svc.users().messages().attachments().get(
                        userId="me", messageId=m["id"], id=body["attachmentId"]
                    ).execute()
                    data = base64.urlsafe_b64decode(att["data"].encode())
                if not data:
                    continue
                text = _decode_bytes_best(data)
                if not text:
                    continue
                val = _get_first_value_of_last_line(text)
                if val is None:
                    continue
                prev = by_day_latest.get(d_art)
                if prev is None or internal > prev[0]:
                    by_day_latest[d_art] = (internal, fname, val)
        except Exception as e:
            logging.warning(f"Error leyendo fact del día: {e}")
            continue

    if not by_day_latest:
        reason = "No se pudo extraer el primer valor de la última línea en los txt recientes"
        logging.info(reason)
        return None, None, reason

    today = datetime.now(ART).date()
    for d in (today - timedelta(days=k) for k in range(0, max_days_back+1)):
        if d in by_day_latest:
            _, fname, val = by_day_latest[d]
            reason = f"Usado FACTURADO MERCADO LOCAL del {d.isoformat()} de {fname}"
            logging.info(f"Facturado ML (KPI Logística) OK: {val} | {reason}")
            return val, fname, reason

    reason = f"No se halló fact*.txt utilizable en últimos {max_days_back} días"
    logging.info(reason)
    return None, None, reason

def _fact_last_of_month(svc, y: int, m: int) -> tuple[Decimal|None, str|None, str|None, str]:
    start = datetime(y, m, 1, tzinfo=ART).date()
    end_excl = (datetime(y+1,1,1,tzinfo=ART).date() if m==12 else datetime(y,m+1,1,tzinfo=ART).date())
    q = _gmail_query_window_art(start, end_excl)
    try:
        resp = gmail_list_with_backoff(svc, q=q, maxResults=500)
    except HttpError as e:
        return None, None, None, f"Gmail list error: {e}"

    metas = resp.get("messages", [])
    if not metas:
        return None, None, None, "sin_mensajes"

    best = None  # (dt_art, internal, value, fname)
    for meta in metas:
        try:
            mobj = gmail_get_with_backoff(svc, meta["id"])
            internal = int(mobj.get("internalDate","0"))
            dt_utc = datetime.fromtimestamp(internal/1000, tz=timezone.utc)
            dt_art = dt_utc.astimezone(ART)
            for part in iter_parts(mobj.get("payload", {})):
                fname = (part.get("filename") or "").strip()
                mime  = part.get("mimeType") or ""
                if not fname or not FACT_NAME_RX.match(fname):
                    continue
                if mime not in ("text/plain","application/octet-stream","text/csv","text/html"):
                    continue
                body = part.get("body", {})
                data = None
                if "data" in body:
                    att_data = body["data"].encode()
                    data = base64.urlsafe_b64decode(att_data)
                elif "attachmentId" in body:
                    att = mobj["_svc"].users().messages().attachments().get(
                        userId="me", messageId=mobj["id"], id=body["attachmentId"]
                    ).execute()
                    data = base64.urlsafe_b64decode(att["data"].encode())
                if not data:
                    continue
                text = _decode_bytes_best(data)
                if not text:
                    continue
                val = _get_first_value_of_last_line(text)
                if val is None:
                    continue
                if best is None or (dt_art, internal) > (best[0], best[1]):
                    best = (dt_art, internal, val, fname)
        except Exception:
            continue

    if not best:
        return None, None, None, "sin_fact_util"

    dt_art, _, val, fname = best
    return val, dt_art.strftime("%Y-%m-%d"), fname, "ok"

# ====== Excel: lectura segura con copia temporal ======
def _excel_open_status(path: str):
    if not os.path.exists(path):
        return False, "file_missing"
    if not os.access(path, os.R_OK):
        return False, "no_read_permission"
    try:
        with pd.ExcelFile(path, engine="openpyxl") as xf:
            sheet_names = xf.sheet_names
        return True, sheet_names
    except FileNotFoundError:
        return False, "file_missing"
    except PermissionError:
        return False, "file_locked_or_permission"
    except InvalidFileException:
        return False, "invalid_file"
    except Exception as e:
        logging.warning(f"Error abriendo Excel: {e}")
        return False, "open_error"

def _candidate_sheet_names(dt: datetime) -> list[str]:
    dt = dt.astimezone(ART)
    mes_l = MESES_ES[dt.month - 1]
    mes3  = mes_l[:3]
    yy2   = dt.year % 100
    mnum  = f"{dt.month:02d}"
    y4    = dt.year
    candidates = [
        f"{mes_l}{yy2:02d}",
        f"{mes3}{yy2:02d}",
        f"{mes3}-{yy2:02d}",
        f"{mes3.upper()}{yy2:02d}",
        f"{mes3.upper()}-{yy2:02d}",
        f"{mes_l.capitalize()}{yy2:02d}",
        f"{mnum}-{yy2:02d}",
        f"{mnum}{yy2:02d}",
        f"{mnum}-{y4}",
    ]
    seen=set(); out=[]
    for c in candidates:
        if c not in seen:
            out.append(c); seen.add(c)
    return out

def _make_temp_copy(path: str) -> tuple[str, str]:
    try:
        folder = os.path.dirname(path) or "."
        base = os.path.basename(path)
        name, ext = os.path.splitext(base)
        stamp = datetime.now().strftime("%Y%m%d%H%M%S")
        temp_path = os.path.join(folder, f"{name}.pcfbot.tmp.{stamp}{ext}")
        shutil.copy2(path, temp_path)
        return temp_path, "ok"
    except Exception as e:
        logging.warning(f"No se pudo copiar Excel temporal: {e}")
        return path, "copy_failed"

def _sum_by_headers_row3_xlsx(path: str, dt: datetime) -> tuple[Decimal | None, str | None, str]:
    ok, info = _excel_open_status(path)
    if not ok:
        reason = info
        logging.warning(f"Excel acceso falló: {reason} | {path}")
        return None, None, reason

    sheet_names = set(info)
    candidates = _candidate_sheet_names(dt)
    for sheet in candidates:
        if sheet not in sheet_names:
            continue
        try:
            df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl", header=None)
        except Exception as e:
            logging.warning(f"No se pudo leer hoja '{sheet}': {e}")
            continue

        if df.shape[0] < 4:
            logging.info(f"Hoja '{sheet}' sin al menos 4 filas")
            return None, sheet, "range_empty"

        headers = df.iloc[2, :].astype(str).str.strip().str.upper()
        target_cols = [i for i, v in enumerate(headers) if v in ("INT","AMBA")]
        if not target_cols:
            logging.info(f"Hoja '{sheet}' sin columnas 'INT' o 'AMBA' en fila 3")
            return None, sheet, "headers_missing"

        sub = df.iloc[3:300, target_cols]
        vals = sub.to_numpy().ravel()
        if vals.size == 0:
            logging.info(f"Hoja '{sheet}' sin rango utilizable para INT/AMBA")
            return None, sheet, "range_empty"

        total = Decimal("0")
        for val in vals:
            if val is None or (isinstance(val, float) and (np.isnan(val) or np.isinf(val))):
                continue
            try:
                if isinstance(val, (int, float)):
                    total += Decimal(str(val))
                else:
                    total += Decimal(str(val).replace(".", "").replace(",", "."))  # ES → US
            except (InvalidOperation, ValueError):
                continue
        logging.info(f"VIAJES leído de hoja '{sheet}' (INT+AMBA filas 4..300): {total}")
        return total, sheet, "ok"

    logging.warning(f"No se encontró ninguna hoja candidata en {path} para {dt:%Y-%m}. Probadas: {candidates}")
    return None, None, "sheet_missing"

def _sum_by_headers_row3_xlsx_safe(path: str, dt: datetime) -> tuple[Decimal | None, str | None, str]:
    temp_path, copy_reason = _make_temp_copy(path)
    try:
        total, sheet, reason = _sum_by_headers_row3_xlsx(temp_path, dt)
        if reason != "ok" and copy_reason != "ok" and temp_path != path:
            total, sheet, reason = _sum_by_headers_row3_xlsx(path, dt)
        return total, sheet, reason
    finally:
        try:
            if temp_path and os.path.exists(temp_path) and temp_path != path:
                os.remove(temp_path)
        except Exception:
            pass

# ================= VIAJES categorías (para barras apiladas) =================
_CAT_LABELS_RAW = ["INTERIOR","LOCAL","RETIROS LOCALES","EXPO","IMPO/RETIROS","MANTENIMIENTO","MATERIA PRIMA","COMPRAS"]
_VAL_LABELS = ["INT","AMBA","EXPO2","IMPO/RETIROS3"]

def _read_sheet_upper(path: str, sheet: str):
    df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl", header=None)
    if df.shape[0] < 4:
        return None, "range_empty"
    headers = df.iloc[2, :].astype(str).str.strip().str.upper()
    return (df, headers), "ok"

def _sum_row_vals_decimal(row_vals) -> Decimal:
    total = Decimal("0")
    for v in row_vals:
        if v is None or (isinstance(v, float) and (np.isnan(v) or np.isinf(v))):
            continue
        try:
            if isinstance(v, (int, float)):
                total += Decimal(str(v))
            else:
                total += Decimal(str(v).replace(".", "").replace(",", "."))  # ES → US
        except (InvalidOperation, ValueError):
            continue
    return total

def _stack_by_categories_month(path: str, dt: datetime) -> tuple[dict, str, str]:
    ok, info = _excel_open_status(path)
    if not ok:
        return {}, None, info
    sheet_names = set(info)
    candidates = _candidate_sheet_names(dt)
    for sheet in candidates:
        if sheet not in sheet_names:
            continue
        try:
            (df, headers), status = _read_sheet_upper(path, sheet)
            if status != "ok":
                continue
        except Exception as e:
            logging.warning(f"Stack cats: error leyendo '{sheet}': {e}")
            continue

        cat_idx = {}
        for i, h in enumerate(headers):
            h2 = h.strip().upper()
            if h2 in _CAT_LABELS_RAW:
                key = "COMPRAS" if h2 in ("MATERIA PRIMA","COMPRAS") else h2
                cat_idx[key] = i

        val_idx = [i for i, h in enumerate(headers) if h in _VAL_LABELS]

        if not cat_idx or not val_idx:
            return {}, sheet, "headers_missing"

        res = {k: Decimal("0") for k in sorted(set(cat_idx.keys()))}
        end_row = min(df.shape[0], 350)
        for cat, j in cat_idx.items():
            col_vals = []
            for r in range(3, end_row):
                cell = df.iat[r, j]
                if isinstance(cell, str):
                    mark = cell.strip().upper()
                elif pd.isna(cell):
                    mark = ""
                else:
                    mark = str(cell).strip().upper()
                if mark == "X":
                    row_vals = [df.iat[r, k] if k < df.shape[1] else None for k in val_idx]
                    col_vals.append(_sum_row_vals_decimal(row_vals))
            res[cat] += sum(col_vals, start=Decimal("0"))
        return res, sheet, "ok"

    return {}, None, "sheet_missing"

def build_stack_viajes_last24(path: str) -> list[dict]:
    now = datetime.now(ART)
    out = []
    for k in range(23, -1, -1):
        dt = (now - pd.DateOffset(months=k)).to_pydatetime().replace(tzinfo=ART)
        label = f"{dt.year:04d}-{dt.month:02d}"
        vals, sheet, reason = _stack_by_categories_month(path, dt)
        rec = {"label": label, "sheet": sheet, "reason": reason, "data": {}}
        for cat, decv in vals.items():
            rec["data"][cat] = float(decv)
        out.append(rec)
    return out

# ================= FACTURACIÓN GLOBAL (último valor última línea) =================
def _fact_global_last_of_month(svc, y: int, m: int) -> tuple[Decimal|None, str|None, str|None, str]:
    start = datetime(y, m, 1, tzinfo=ART)
    if m == 12:
        end_excl = datetime(y+1, 1, 1, tzinfo=ART)
    else:
        end_excl = datetime(y, m+1, 1, tzinfo=ART)
    q = _gmail_query_window_art(start.date(), end_excl.date())
    try:
        resp = gmail_list_with_backoff(svc, q=q, maxResults=500)
    except HttpError as e:
        return None, None, None, f"Gmail list error: {e}"

    metas = resp.get("messages", [])
    if not metas:
        return None, None, None, "sin_mensajes"

    best = None
    for meta in metas:
        try:
            mobj = gmail_get_with_backoff(svc, meta["id"])
            internal = int(mobj.get("internalDate","0"))
            dt_utc = datetime.fromtimestamp(internal/1000, tz=timezone.utc)
            dt_art = dt_utc.astimezone(ART)
            for part in iter_parts(mobj.get("payload", {})):
                fname = (part.get("filename") or "").strip()
                mime  = part.get("mimeType") or ""
                if not fname or not FACT_NAME_RX.match(fname):
                    continue
                if mime not in ("text/plain","application/octet-stream","text/csv","text/html"):
                    continue
                body = part.get("body", {})
                data = None
                if "data" in body:
                    att_data = body["data"].encode()
                    data = base64.urlsafe_b64decode(att_data)
                elif "attachmentId" in body:
                    att = mobj["_svc"].users().messages().attachments().get(
                        userId="me", messageId=mobj["id"], id=body["attachmentId"]
                    ).execute()
                    data = base64.urlsafe_b64decode(att["data"].encode())
                if not data:
                    continue
                text = _decode_bytes_best(data)
                if not text:
                    continue
                # Para el Global usar el último valor de la última línea
                val = _get_last_value_of_last_line(text)
                if val is None:
                    continue
                if best is None or (dt_art, internal) > (best[0], best[1]):
                    best = (dt_art, internal, val, fname)
        except Exception:
            continue

    if not best:
        return None, None, None, "sin_fact_util"

    dt_art, _, val, fname = best
    return val, dt_art.strftime("%Y-%m-%d"), fname, "ok"

def build_fact_global_history(svc, state, months_back: int = 36, rebuild: bool=False):
    now = datetime.now(ART)
    hist = {} if rebuild else (state.get("fact_global_history", {}) or {})

    for k in range(months_back-1, -1, -1):
        dt = (now - pd.DateOffset(months=k)).to_pydatetime().replace(tzinfo=ART)
        y, m = dt.year, dt.month
        label = f"{y:04d}-{m:02d}"
        if not rebuild and label in hist and hist[label].get("value") is not None:
            continue
        logging.info(f"[FACT GLOBAL] Procesando {label}")
        val, dstr, fname, reason = _fact_global_last_of_month(svc, y, m)
        if reason != "ok":
            logging.info(f"[FACT GLOBAL] {label}: {reason}")
        hist[label] = {
            "value": float(val) if val is not None else None,
            "date": dstr,
            "fname": fname
        }

    state["fact_global_history"] = hist
    save_state(state)
    logging.info("[FACT GLOBAL] Historial actualizado.")

def _fact_global_last36_from_state(state):
    hist = state.get("fact_global_history", {}) or {}
    if not hist:
        return []
    labels = sorted(hist.keys())[-36:]
    out = []
    for lab in labels:
        rec = hist.get(lab, {})
        out.append({"label": lab, "value": rec.get("value"), "date": rec.get("date"), "fname": rec.get("fname")})
    return out

# ==== FX CSV helpers ====
def load_usd_series_from_csv(csv_path: str) -> pd.Series:
    """
    Lee el CSV de tipos de cambio y devuelve una Serie diaria con el USD oficial.
    Prioridad de columnas: FX_COL_PRIORITY.
    Index: fecha normalizada, frecuencia diaria con ffill.
    """
    df = pd.read_csv(csv_path)
    if "indice_tiempo" not in df.columns:
        raise ValueError("El CSV no tiene la columna 'indice_tiempo'.")
    col = None
    for c in FX_COL_PRIORITY:
        if c in df.columns:
            col = c
            break
    if not col:
        raise ValueError(f"No se encontró ninguna columna FX válida. Busqué: {FX_COL_PRIORITY}")
    s = (
        df[["indice_tiempo", col]]
        .rename(columns={"indice_tiempo": "d", col: "v"})
        .dropna(subset=["v"])
    )
    s["d"] = pd.to_datetime(s["d"]).dt.normalize()
    s = s.sort_values("d").set_index("d")["v"].astype(float)
    idx = pd.date_range(start=s.index.min(), end=s.index.max(), freq="D")
    s = s.reindex(idx).ffill()
    s.index.name = "d"
    return s

def build_fact_global_usd_series_from_csv(state: dict, csv_path: str) -> tuple[list[dict], list[dict], str | None]:
    """
    Convierte FACTURACIÓN GLOBAL ARS a USD usando la serie del CSV.
    Devuelve:
      - lista: {label, value(USD), date, rate_used, rate_date}
      - debug: {label, date, ars, usd_of, used, reason}
      - csv_warn: advertencia si el CSV no cubre el mes en curso
    """
    hist = state.get("fact_global_history", {}) or {}
    if not hist:
        return [], [], "Sin FACTURACIÓN GLOBAL en estado."

    s = load_usd_series_from_csv(csv_path)
    out, debug = [], []

    today = datetime.now(ART).date()
    first_of_month = today.replace(day=1)
    csv_warn = None
    if s.index.max().date() < first_of_month:
        csv_warn = (
            f"FX CSV desactualizado: último día {s.index.max().date().isoformat()}. "
            f"Actualizá el archivo para el mes en curso."
        )

    for lab in sorted(hist.keys()):
        rec = hist[lab] or {}
        ars = rec.get("value")
        dstr = rec.get("date")
        if ars is None or not dstr:
            debug.append({"label": lab, "reason": "sin_valor_o_fecha"})
            continue

        dt = pd.to_datetime(dstr).normalize()
        rate = s.get(dt)
        used_date = dt
        reason = "ok"

        if pd.isna(rate):
            found = False
            for k in range(1, FX_MAX_BACK_DAYS + 1):
                prev = dt - pd.Timedelta(days=k)
                val = s.get(prev)
                if pd.notna(val):
                    rate = val
                    used_date = prev
                    reason = f"fallback_{k}d"
                    found = True
                    break
            if not found:
                debug.append({
                    "label": lab, "date": dstr, "ars": ars,
                    "usd_of": None, "used": None, "reason": "sin_cotizacion_en_ventana_csv"
                })
                continue

        usd = float(ars) / float(rate)
        out.append({
            "label": lab,
            "value": usd,
            "date": dstr,
            "rate_used": float(rate),
            "rate_date": used_date.strftime("%Y-%m-%d")
        })
        debug.append({
            "label": lab, "date": dstr, "ars": ars,
            "usd_of": float(rate), "used": used_date.strftime("%Y-%m-%d"), "reason": reason
        })
    return out, debug, csv_warn

# ================= Export Excel =================
def export_excel(df_all, df, monthly):
    try:
        with pd.ExcelWriter(OUT_XLSX, engine="xlsxwriter", datetime_format="yyyy-mm-dd hh:mm:ss") as wr:
            df_all_out = df_all.copy()
            df_comp_out = df.copy()

            for col in ["t0","ting","tcost","tcal"]:
                if col in df_all_out.columns:
                    df_all_out[col] = df_all_out[col].astype(str)
                if col in df_comp_out.columns:
                    df_comp_out[col] = df_comp_out[col].astype(str)

            df_all_out.to_excel(wr, sheet_name="data_raw", index=False)
            df_comp_out.to_excel(wr, sheet_name="data_complete", index=False)

            ws_name = "mes"
            wb = wr.book
            hdr_fmt = wb.add_format({"bold": True, "bg_color": "#F2F2F2"})

            m_cntN = monthly.get("barsN", pd.DataFrame())
            if not m_cntN.empty:
                m_cntN_out = m_cntN.copy()
                m_cntN_out.columns = ["Mes", "PCF emitidos"]
                m_cntN_out.to_excel(wr, sheet_name=ws_name, index=False, startrow=0, startcol=0)

            m_avgN = monthly.get("avg48", pd.DataFrame())
            if not m_avgN.empty:
                m_avgN.to_excel(wr, sheet_name=ws_name, index=False, startrow=0, startcol=4)

            wsM = wr.sheets[ws_name]

            if not m_cntN.empty:
                n1 = len(m_cntN)
                wsM.write(0, 0, f"Mes (últ. {BARS_MONTHS})", hdr_fmt)
                wsM.write(0, 1, "PCF emitidos", hdr_fmt)
                ch1 = wb.add_chart({"type": "column"})
                ch1.add_series({
                    "name":       "PCF emitidos",
                    "categories": [ws_name, 1, 0, n1, 0],
                    "values":     [ws_name, 1, 1, n1, 1],
                })
                ch1.set_title({"name": f"PCF emitidos por mes (últimos {BARS_MONTHS})"})
                ch1.set_x_axis({"name": "Mes"})
                ch1.set_y_axis({"name": "Cantidad"})
                wsM.insert_chart(20, 0, ch1)

            last24 = monthly.get("last24avg", pd.DataFrame())
            if not last24.empty:
                n2 = len(last24)
                wsM.write(0, 4, "Mes (últ. 24)", hdr_fmt)
                wsM.write(0, 5, "ING", hdr_fmt)
                wsM.write(0, 6, "COSTOS", hdr_fmt)
                wsM.write(0, 7, "CALIDAD", hdr_fmt)
                wsM.write(0, 8, "OBJ_ING_COST_24H", hdr_fmt)
                wsM.write(0, 9, "OBJ_CAL_36H", hdr_fmt)
                for i, (_, row) in enumerate(last24.iterrows()):
                    wsM.write(1+i, 4, row["Mes"].strftime("%Y-%m"))
                    wsM.write(1+i, 5, float(row["Prom. hrs hábiles ING"]) if pd.notna(row["Prom. hrs hábiles ING"]) else None)
                    wsM.write(1+i, 6, float(row["Prom. hrs hábiles COSTOS"]) if pd.notna(row["Prom. hrs hábiles COSTOS"]) else None)
                    wsM.write(1+i, 7, float(row["Prom. hrs hábiles CALIDAD"]) if pd.notna(row["Prom. hrs hábiles CALIDAD"]) else None)
                    wsM.write(1+i, 8, SLA_HOURS_ING)
                    wsM.write(1+i, 9, SLA_HOURS_QUAL)

                ch2 = wb.add_chart({"type": "line"})
                ch2.add_series({"name":"ING",     "categories":[ws_name,1,4, n2,4], "values":[ws_name,1,5, n2,5]})
                ch2.add_series({"name":"COSTOS",  "categories":[ws_name,1,4, n2,4], "values":[ws_name,1,6, n2,6]})
                ch2.add_series({"name":"CALIDAD", "categories":[ws_name,1,4, n2,4], "values":[ws_name,1,7, n2,7]})
                ch2.add_series({"name":"Objetivo 24h (Ing/Cost)", "categories":[ws_name,1,4, n2,4], "values":[ws_name,1,8, n2,8]})
                ch2.add_series({"name":"Objetivo 36h (Calidad)",  "categories":[ws_name,1,4, n2,4], "values":[ws_name,1,9, n2,9]})
                ch2.set_title({"name":"Promedio horas hábiles a 1ª respuesta (24 meses)"})
                ch2.set_x_axis({"name":"Mes"})
                ch2.set_y_axis({"name":"Horas"})
                wsM.insert_chart(20, 8, ch2)

        logging.info(f"Excel generado -> {OUT_XLSX}")
    except Exception as e:
        logging.exception(f"Error exportando Excel: {e}")

# ================= Export HTML (con toggle ARS/USD) =================
def export_html(
    df_all, df, monthly, pies, month_kpis, alarms_df,
    kpi_pct_logistica: float | None = None,
    kpi_log_flag: str | None = None,
    kpi_log_reason: str | None = None,
    kpi_hist: list | None = None,
    fact_global_hist: list | None = None,      # ARS
    stack24: list | None = None,
    fact_global_usd: list | None = None,       # USD convertido
    fx_debug: list | None = None,
    csv_warn: str | None = None                # Aviso CSV FX desactualizado
):
    import json
    import pandas as pd
    import numpy as np
    from string import Template
    try:
        import plotly.graph_objects as go
        from plotly.utils import PlotlyJSONEncoder
        has_plotly = True
    except Exception:
        has_plotly = False

    def _apply_dark(fig):
        if not has_plotly:
            return fig
        fig.update_layout(
            paper_bgcolor="#0b0c10",
            plot_bgcolor="#121417",
            font=dict(color="#e6e6e6")
        )
        return fig

    figs_json = {}
    comm_table_html = ""
    ing_table_html  = ""
    cost_table_html = ""
    qual_table_html = ""
    kpi_hist_table_html = ""
    fact_global_table_html = ""
    stack24_summary_html = ""

    logo_url = LOGO_URL

    def _pie_table_html(dfpie, title):
        if dfpie is None or dfpie.empty:
            return f"<h6 class='mt-2'>{title}</h6><div class='text-muted'>Sin datos</div>"
        dfp = dfpie.copy()
        dfp["PCF"] = pd.to_numeric(dfp["PCF"], errors="coerce").fillna(0).astype(int)
        total = int(dfp["PCF"].sum())
        dfp["%"] = np.where(total > 0, (dfp["PCF"] / total * 100.0), 0.0)
        dfp = dfp.sort_values(["PCF","Label"], ascending=[False, True])
        rows = "".join(
            f"<tr><td>{label}</td><td class='text-end'>{pcf}</td><td class='text-end'>{pct:.2f}%</td></tr>"
            for label, pcf, pct in dfp[["Label","PCF","%"]].itertuples(index=False, name=None)
        )
        return (
            f"<h6 class='mt-2'>{title}</h6>"
            "<table class='table table-sm table-bordered' style='width:auto'>"
            "<thead><tr><th>Label</th><th>PCF</th><th>%</th></tr></thead>"
            f"<tbody>{rows}"
            f"<tr><th>Total</th><th class='text-end'>{total}</th><th class='text-end'>100.00%</th></tr>"
            "</tbody></table>"
        )

    # KPI Logística 12m
    if has_plotly and kpi_hist:
        hist_sorted = sorted(kpi_hist, key=lambda d: d["label"])
        x = [d["label"][2:] for d in hist_sorted]
        y = [d["pct"] for d in hist_sorted]
        import plotly.graph_objects as go
        from plotly.utils import PlotlyJSONEncoder
        f_log = go.Figure()
        f_log.add_hline(y=4, line_dash="dash", annotation_text="Objetivo 4%", annotation_position="top left")
        f_log.add_trace(go.Scatter(x=x, y=y, mode="lines+markers", name="% Logística"))
        f_log.update_layout(
            title="% Logística (VIAJES/FACT) – últimos 12 meses",
            xaxis_title="Mes",
            yaxis_title="%", yaxis=dict(range=[0, 10])
        )
        _apply_dark(f_log)
        figs_json["kpi_log_hist"] = json.dumps(f_log, cls=PlotlyJSONEncoder)

        def _fmt_dec(x):
            try:
                return f"{pd.to_numeric(x):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            except Exception:
                return "-" if x is None else str(x)

        rows = []
        for d in hist_sorted:
            rows.append(
                "<tr>"
                f"<td>{d['label']}</td>"
                f"<td class='text-end'>{_fmt_dec(d.get('fact_value'))}</td>"
                f"<td>{d.get('fact_date','-')}</td>"
                f"<td class='text-end'>{_fmt_dec(d.get('viajes_sum'))}</td>"
                f"<td>{d.get('sheet','-')}</td>"
                f"<td class='text-end'>{_fmt_dec(d.get('pct'))}%</td>"
                "</tr>"
            )
        kpi_hist_table_html = (
            "<h6 class='mt-2'>Detalle KPI Logística 12 meses</h6>"
            "<table class='table table-sm table-bordered' style='width:auto'>"
            "<thead><tr><th>Mes</th><th>Facturado ML</th><th>Fecha archivo</th>"
            "<th>VIAJES sumado</th><th>Hoja</th><th>%</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table>"
        )

    # Principales + tortas
    if has_plotly and df_all is not None and not df_all.empty:
        import plotly.graph_objects as go
        from plotly.utils import PlotlyJSONEncoder
        m_cnt_series = (
            df_all.groupby(df_all["Mes"].dt.to_period("M"))["PCF"]
                 .nunique()
                 .sort_index()
        )
        end_per = pd.Period(pd.Timestamp.today(), freq="M")
        months_asc = pd.period_range(end=end_per, periods=12, freq="M")
        pcf_por_mes = m_cnt_series.to_dict()
        x_labels_12 = [p.to_timestamp().strftime("%y-%m") for p in months_asc]
        y_vals_12   = [int(pcf_por_mes.get(p, 0)) for p in months_asc]

        marker_colors_12 = ["#1f77b4"] * 12
        for i, p in enumerate(months_asc):
            if p == end_per:
                marker_colors_12[i] = "#ff7f0e"

        f1 = go.Figure([go.Bar(
            x=x_labels_12, y=y_vals_12,
            marker=dict(color=marker_colors_12),
            name="PCF emitidos"
        )])
        f1.update_layout(
            title="PCF emitidos por mes (últimos 12)",
            xaxis_title="Mes",
            yaxis_title="Cantidad",
            bargap=0.15
        )
        _apply_dark(f1)
        figs_json["bars12"] = json.dumps(f1, cls=PlotlyJSONEncoder)

    avg24_df = monthly.get("last24avg", pd.DataFrame())
    avg24_table_html = ""
    if has_plotly and avg24_df is not None and not avg24_df.empty:
        import plotly.graph_objects as go
        from plotly.utils import PlotlyJSONEncoder
        dfv = avg24_df.copy().sort_values("Mes")
        x_avg = dfv["Mes"].dt.strftime("%y-%m").tolist()
        y_ing  = dfv["Prom. hrs hábiles ING"].astype(float).tolist()
        y_cost = dfv["Prom. hrs hábiles COSTOS"].astype(float).tolist()
        y_qual = dfv["Prom. hrs hábiles CALIDAD"].astype(float).tolist()

        f_avg = go.Figure()
        f_avg.add_trace(go.Scatter(x=x_avg, y=y_ing,  mode="lines+markers", name="ING"))
        f_avg.add_trace(go.Scatter(x=x_avg, y=y_cost, mode="lines+markers", name="COSTOS"))
        f_avg.add_trace(go.Scatter(x=x_avg, y=y_qual, mode="lines+markers", name="CALIDAD"))
        f_avg.add_hline(y=24, line_dash="dash", line_color="#FFFFFF", line_width=3,
                        annotation_text="Objetivo 24 h ING/COST", annotation_position="top left")
        f_avg.add_hline(y=36, line_dash="dash", line_color="#FFFFFF", line_width=3,
                        annotation_text="Objetivo 36 h CALIDAD",  annotation_position="bottom left")
        f_avg.update_layout(title="Promedio horas hábiles a 1ª respuesta – últimos 24 meses",
                            xaxis_title="Mes", yaxis_title="Horas")
        _apply_dark(f_avg)
        figs_json["avg24"] = json.dumps(f_avg, cls=PlotlyJSONEncoder)

        def _fmt(v):
            try: return f"{float(v):.2f}"
            except: return "-"
        rows = "".join(
            f"<tr><td>{m.strftime('%Y-%m')}</td>"
            f"<td class='text-end'>{_fmt(ing)}</td>"
            f"<td class='text-end'>{_fmt(cost)}</td>"
            f"<td class='text-end'>{_fmt(qual)}</td></tr>"
            for m, ing, cost, qual in zip(dfv["Mes"], y_ing, y_cost, y_qual)
        )
        avg24_table_html = (
            "<h6 class='mt-2'>Detalle promedio 24 meses</h6>"
            "<table class='table table-sm table-bordered' style='width:auto'>"
            "<thead><tr><th>Mes</th><th>ING</th><th>COSTOS</th><th>CALIDAD</th></tr></thead>"
            f"<tbody>{rows}</tbody></table>"
        )
    else:
        avg24_table_html = "<div class='text-muted'>Sin datos</div>"

    # Tortas
    def _pie_fig(dfpie, title):
        import plotly.graph_objects as go
        fig = go.Figure()
        if dfpie is not None and not dfpie.empty:
            labs = dfpie["Label"].astype(str).tolist()
            vals = pd.to_numeric(dfpie["PCF"], errors="coerce").fillna(0).astype(int).tolist()
            fig = go.Figure([go.Pie(
                labels=labs,
                values=vals,
                textinfo="percent",
                hovertemplate="%{label}<br>%{percent} (%{value})<extra></extra>"
            )])
        fig.update_layout(title=title)
        return _apply_dark(fig)

    yr = pies.get("year", pd.Timestamp.today().year)
    if has_plotly:
        from plotly.utils import PlotlyJSONEncoder
        pie_comm = _pie_fig(pies.get("comm"), f"Comercial – % de PCF emitidos – {yr}")
        pie_ing  = _pie_fig(pies.get("ing"),  f"Ingeniería – % de PCF respondidos – {yr}")
        pie_cos  = _pie_fig(pies.get("cost"), f"Costos – % de PCF respondidos – {yr}")
        pie_qual = _pie_fig(pies.get("qual"), f"Calidad – % de PCF respondidos – {yr}")

        comm_table_html = _pie_table_html(pies.get("comm"), "Control Comercial – PCF y % del total")
        ing_table_html  = _pie_table_html(pies.get("ing"),  "Control Ingeniería – PCF y % del total")
        cost_table_html = _pie_table_html(pies.get("cost"), "Control Costos – PCF y % del total")
        qual_table_html = _pie_table_html(pies.get("qual"), "Control Calidad – PCF y % del total")

        figs_json.update({
            "pie_comm": json.dumps(pie_comm, cls=PlotlyJSONEncoder),
            "pie_ing":  json.dumps(pie_ing,  cls=PlotlyJSONEncoder),
            "pie_cos":  json.dumps(pie_cos,  cls=PlotlyJSONEncoder),
            "pie_qual": json.dumps(pie_qual, cls=PlotlyJSONEncoder),
        })

    # Barras apiladas VIAJES 24 meses
    if has_plotly and stack24:
        import plotly.graph_objects as go
        from plotly.utils import PlotlyJSONEncoder
        cats = sorted(set().union(*[rec.get("data", {}).keys() for rec in stack24]))
        x = [rec["label"][2:] for rec in stack24]
        f_stack = go.Figure()
        for cat in cats:
            y = [rec["data"].get(cat, 0.0) for rec in stack24]
            f_stack.add_trace(go.Bar(name=cat, x=x, y=y))
        f_stack.update_layout(
            title="VIAJES por categoría – últimos 24 meses",
            xaxis_title="Mes",
            yaxis_title="Suma INT+AMBA+EXPO2+IMPO/RETIROS3",
            barmode="stack"
        )
        _apply_dark(f_stack)
        figs_json["stack24"] = json.dumps(f_stack, cls=PlotlyJSONEncoder)

        # Resumen tablas
        df_stack = pd.DataFrame([{**{"label": rec["label"]}, **rec.get("data", {})} for rec in stack24]).fillna(0.0)
        totals = df_stack.drop(columns=["label"]).sum().to_dict() if not df_stack.empty else {}
        last_row = df_stack.tail(1).to_dict(orient="records")[0] if not df_stack.empty else {}
        last_label = last_row.pop("label", "-") if last_row else "-"
        cols = sorted(totals.keys())
        rows_tot = "".join(f"<tr><td>{c}</td><td class='text-end'>{totals.get(c,0.0):,.2f}</td></tr>" for c in cols)
        rows_last = "".join(f"<tr><td>{c}</td><td class='text-end'>{last_row.get(c,0.0):,.2f}</td></tr>" for c in cols)
        stack24_summary_html = (
            "<div class='row'><div class='col-lg-6'>"
            "<h6 class='mt-2'>Totales 24 meses por categoría</h6>"
            "<table class='table table-sm table-bordered' style='width:auto'>"
            "<thead><tr><th>Categoría</th><th>Total</th></tr></thead>"
            f"<tbody>{rows_tot}</tbody></table>"
            "</div><div class='col-lg-6'>"
            f"<h6 class='mt-2'>Desglose último mes ({last_label})</h6>"
            "<table class='table table-sm table-bordered' style='width:auto'>"
            "<thead><tr><th>Categoría</th><th>Valor</th></tr></thead>"
            f"<tbody>{rows_last}</tbody></table>"
            "</div></div>"
        )

    # FACTURACIÓN GLOBAL ARS + USD con TOGGLE
    ars_sorted = sorted([d for d in (fact_global_hist or []) if d.get("value") is not None], key=lambda d: d["label"])
    usd_sorted = sorted([d for d in (fact_global_usd or []) if d.get("value") is not None], key=lambda d: d["label"])

    x_ars = [d["label"][2:] for d in ars_sorted]
    y_ars = [d["value"] for d in ars_sorted]

    # Para la tabla y el toggle necesitamos alinear ARS y USD por label
    by_lab_ars = {d["label"]: d for d in ars_sorted}
    by_lab_usd = {d["label"]: d for d in usd_sorted}

    # Serie USD para gráfico, siguiendo el orden de ARS (36 meses)
    y_usd_aligned = []
    for lab in [d["label"] for d in ars_sorted]:
        y_usd_aligned.append(by_lab_usd.get(lab, {}).get("value"))

    if has_plotly:
        import plotly.graph_objects as go
        from plotly.utils import PlotlyJSONEncoder
        f_fg = go.Figure()
        # Guardamos ambos traces y luego alternamos en el frontend
        f_fg.add_trace(go.Bar(x=x_ars, y=y_ars, name="ARS"))
        f_fg.add_trace(go.Bar(x=x_ars, y=y_usd_aligned, name="USD", visible=False))
        f_fg.update_layout(title="FACTURACIÓN GLOBAL – últimos 36 meses",
                           xaxis_title="Mes", yaxis_title="Valor", barmode="group")
        _apply_dark(f_fg)
        figs_json["fact_global_toggle"] = json.dumps(f_fg, cls=PlotlyJSONEncoder)

        # Tabla con ARS, USD y cotización usada
        rows = []
        for lab in [d["label"] for d in ars_sorted]:
            a = by_lab_ars.get(lab)
            u = by_lab_usd.get(lab, {})
            usd_v = u.get("value")
            rate = u.get("rate_used")
            rdate = u.get("rate_date")
            rows.append(
                "<tr>"
                f"<td>{lab}</td>"
                f"<td class='text-end'>{a['value']:.2f}</td>"
                f"<td class='text-end'>{usd_v:.2f}" if usd_v is not None else "<td class='text-end'>-"
                + "</td>"
                f"<td class='text-end'>{rate:.2f}" if rate is not None else "<td class='text-end'>-"
                + "</td>"
                f"<td>{rdate or '-'}</td>"
                f"<td>{a.get('date','-')}</td>"
                f"<td>{a.get('fname','-')}</td>"
                "</tr>"
            )
        fact_global_table_html = (
            "<h6 class='mt-2'>Detalle FACTURACIÓN GLOBAL</h6>"
            "<table class='table table-sm table-bordered' style='width:auto'>"
            "<thead><tr><th>Mes</th><th>ARS</th><th>USD</th><th>USD_OF usado</th>"
            "<th>Fecha USD usada</th><th>Fecha archivo</th><th>Archivo</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table>"
        )

    # FX depurador
    fx_table_html = "<div class='text-muted'>Sin info</div>"
    if fx_debug:
        def _fmt(v):
            try: return f"{float(v):,.2f}"
            except: return "-" if v is None else str(v)
        rows = []
        for d in sorted(fx_debug, key=lambda z: z.get("label","")):
            rows.append(
                "<tr>"
                f"<td>{d.get('label','-')}</td>"
                f"<td>{d.get('date','-')}</td>"
                f"<td class='text-end'>{_fmt(d.get('ars'))}</td>"
                f"<td class='text-end'>{_fmt(d.get('usd_of'))}</td>"
                f"<td>{d.get('used','-')}</td>"
                f"<td>{d.get('reason','-')}</td>"
                "</tr>"
            )
        fx_table_html = (
          "<div class='alert mt-2'>Depurador FX (CSV): justifica la conversión por mes.</div>"
          "<table class='table table-sm table-bordered' style='width:auto'>"
          "<thead><tr><th>Mes</th><th>Fecha registro</th><th>ARS</th><th>USD_OF</th><th>Fecha USD usada</th><th>Motivo</th></tr></thead>"
          f"<tbody>{''.join(rows) if rows else '<tr><td colspan=6>Sin info</td></tr>'}</tbody></table>"
        )

    # Meses para selector y tarjetas
    month_labels_json = json.dumps([m["label"] for m in month_kpis])
    month_data_json   = json.dumps(month_kpis)

    # Alarmas
    if alarms_df is not None and not alarms_df.empty:
        rows = []
        for _, r in alarms_df.iterrows():
            rows.append(f"<tr><td>{r['PCF']}</td><td>{r['Emisor']}</td><td>{r['Fecha']}</td><td>{r['Sector sin respuesta']}</td></tr>")
        alarms_html_rows = "".join(rows)
    else:
        alarms_html_rows = "<tr><td colspan='4'>Sin alarmas</td></tr>"

    # KPI logística tarjeta
    if kpi_pct_logistica is not None:
        thumb = "👍" if kpi_pct_logistica <= 4.0 else "👎"
        flag_html = f"<span class='badge text-bg-warning ms-2'>{kpi_log_flag}</span>" if kpi_log_flag else ""
        reason_html = f"<div class='kpi-reason'>{kpi_log_reason}</div>" if kpi_log_reason else ""
        special_kpi_html = f"""
        <div class="grid" style="margin-bottom:12px;">
          <div class="card-kpi neutral" style="text-align:left;">
            <div class="kpi-sub">% Gasto Logística (VIAJES / Facturado ML){flag_html}</div>
            <div class="kpi-val">{kpi_pct_logistica:.2f}% {thumb}</div>
            {reason_html}
          </div>
        </div>
        """
    else:
        reason_html = f"<div class='kpi-reason'>{kpi_log_reason}</div>" if kpi_log_reason else ""
        special_kpi_html = f"""
        <div class="grid" style="margin-bottom:12px;">
          <div class="card-kpi neutral" style="text-align:left;">
            <div class="kpi-sub">% Gasto Logística (VIAJES / Facturado ML)</div>
            <div class="kpi-val">–</div>
            {reason_html}
          </div>
        </div>
        """

    # Aviso CSV FX
    warn_html = f"<div class='alert alert-warning mt-2'>{csv_warn}</div>" if csv_warn else ""

    # ---------- HTML ----------
    plotly_cdn = '<script src="https://cdn.plot.ly/plotly-latest.min.js"></script>' if has_plotly else ''
    plotly_init = f""" <script>
document.addEventListener('DOMContentLoaded', function() {{
  const figs = {{
    bars12: {figs_json.get("bars12","null")},
    avg24: {figs_json.get("avg24","null")},
    pie_comm: {figs_json.get("pie_comm","null")},
    pie_ing:  {figs_json.get("pie_ing","null")},
    pie_cos:  {figs_json.get("pie_cos","null")},
    pie_qual: {figs_json.get("pie_qual","null")},
    kpi_log_hist: {figs_json.get("kpi_log_hist","null")},
    stack24: {figs_json.get("stack24","null")},
    fact_global_toggle: {figs_json.get("fact_global_toggle","null")}
  }};
  const cfgInteractive = {{responsive:true}};
  const cfgStaticLock = {{responsive:true, staticPlot:true}};

  if (figs.bars12) Plotly.newPlot('bars12', figs.bars12.data, figs.bars12.layout, cfgInteractive);
  if (figs.avg24) Plotly.newPlot('avg24', figs.avg24.data, figs.avg24.layout, cfgInteractive);
  if (figs.pie_comm) Plotly.newPlot('pie_comm', figs.pie_comm.data, figs.pie_comm.layout, cfgInteractive);
  if (figs.pie_ing)  Plotly.newPlot('pie_ing',  figs.pie_ing.data,  figs.pie_ing.layout,  cfgInteractive);
  if (figs.pie_cos)  Plotly.newPlot('pie_cos',  figs.pie_cos.data,  figs.pie_cos.layout,  cfgInteractive);
  if (figs.pie_qual) Plotly.newPlot('pie_qual', figs.pie_qual.data, figs.pie_qual.layout, cfgInteractive);
  if (figs.kpi_log_hist) Plotly.newPlot('kpi_log_hist', figs.kpi_log_hist.data, figs.kpi_log_hist.layout, cfgStaticLock);
  if (figs.stack24) Plotly.newPlot('stack24', figs.stack24.data, figs.stack24.layout, cfgStaticLock);

  // Fact Global toggle ARS/USD
  if (figs.fact_global_toggle) {{
    Plotly.newPlot('fact_global', figs.fact_global_toggle.data, figs.fact_global_toggle.layout, cfgStaticLock);
    let modeUSD = false;
    const btn = document.getElementById('btnToggleFG');
    const lbl = document.getElementById('lblFGUnits');
    function setMode(usd) {{
      modeUSD = usd;
      const vis = usd ? [false, true] : [true, false];
      Plotly.restyle('fact_global', {{visible: vis[0]}}, [0]);
      Plotly.restyle('fact_global', {{visible: vis[1]}}, [1]);
      lbl.textContent = usd ? '(USD)' : '(ARS)';
      btn.textContent = usd ? 'Ver en ARS' : 'Ver en USD';
    }}
    btn.addEventListener('click', () => setMode(!modeUSD));
    setMode(false);
  }}

  // Selector de mes
  const monthData = {json.dumps(month_kpis)};
  const monthLabels = {json.dumps([m['label'] for m in month_kpis])};
  const monthSel = document.getElementById('monthSel');
  monthSel.innerHTML = '';
  if (Array.isArray(monthLabels) && monthLabels.length > 0) {{
    for (let i = 0; i < monthLabels.length; i++) {{
      const opt = document.createElement('option');
      opt.value = String(i);
      opt.textContent = monthLabels[i];
      monthSel.appendChild(opt);
    }}
    monthSel.value = String(monthLabels.length - 1);
  }} else {{
    const opt = document.createElement('option');
    opt.value = '0';
    opt.textContent = 'Sin datos';
    monthSel.appendChild(opt);
  }}

  function kpiCard(title, value, stat, opts) {{
    opts = opts || {{}};
    let v;
    if (value === null || value === undefined) v = '-';
    else v = value;
    let border = '2px solid #3a3f47', bg = '#121417';
    if (!opts.neutral) {{
      border = stat === 'verde' ? '2px solid #2ecc71'
            : stat === 'amarillo' ? '2px solid #f1c40f'
            : '2px solid #e74c3c';
      bg = stat === 'verde' ? 'rgba(46,204,113,0.10)'
         : stat === 'amarillo' ? 'rgba(241,196,15,0.10)'
         : 'rgba(231,76,60,0.10)';
    }}
    const showIcon = !opts.neutral && opts.showIcon !== false;
    const icon = stat === 'verde' ? '👍' : (stat === 'rojo' ? '👎' : '⚠️');
    const iconHtml = showIcon ? ` <span>${{icon}}</span>` : '';
    return '<div class="card-kpi" style="border:'+border+'; background:'+bg+';">'
         +   '<div class="kpi-sub">'+title+'</div>'
         +   '<div class="kpi-val">'+v+iconHtml+'</div>'
         + '</div>';
  }}

  function renderFor(idx) {{
    const rec = (Array.isArray(monthData) && monthData[idx]) ? monthData[idx] : {{}};
    const kpis = [
      {{ title: 'PCF del mes', value: rec.pcf, stat: 'amarillo', opts: {{ neutral: true, showIcon: false }} }},
      {{ title: 'Tiempo Medio Respuesta ING',     value: (rec.avg_ing!=null? rec.avg_ing.toFixed(1)+' h': null),  stat: rec.sem_ing }},
      {{ title: 'Respuestas ≤24 h - ING',         value: (rec.sla_ing!=null? Number(rec.sla_ing).toFixed(1)+'%': null), stat: rec.sem_ing }},
      {{ title: 'Tiempo Medio Respuesta COSTOS',  value: (rec.avg_cost!=null? rec.avg_cost.toFixed(1)+' h': null), stat: rec.sem_cost }},
      {{ title: 'Respuestas ≤24 h - COSTOS',      value: (rec.sla_cost!=null? Number(rec.sla_cost).toFixed(1)+'%': null), stat: rec.sem_cost }},
      {{ title: 'Tiempo Medio Respuesta CALIDAD', value: (rec.avg_qual!=null? rec.avg_qual.toFixed(1)+' h': null), stat: rec.sem_qual }},
      {{ title: 'Respuestas ≤36 h - CALIDAD',     value: (rec.sla_qual!=null? Number(rec.sla_qual).toFixed(1)+'%': null), stat: rec.sem_qual }},
    ];
    document.getElementById('kpiCards').innerHTML =
      kpis.map(k => kpiCard(k.title, k.value, k.stat, k.opts||{{}})).join('');
  }}

  monthSel.addEventListener('change', e => renderFor(parseInt(e.target.value, 10)));
  renderFor(Math.max(0, (monthLabels || []).length - 1));

  // Botones Mostrar/Ocultar datos
  document.querySelectorAll('.btn-toggle').forEach(btn => {{
    const targetSel = btn.getAttribute('data-target');
    btn.textContent = 'Mostrar datos';
    const el = document.querySelector(targetSel);
    if (el) el.style.display = 'none';
    btn.addEventListener('click', () => {{
      const tgt = document.querySelector(targetSel);
      if (!tgt) return;
      const visible = tgt.style.display !== 'none';
      tgt.style.display = visible ? 'none' : 'block';
      btn.textContent = visible ? 'Mostrar datos' : 'Ocultar datos';
    }});
  }});
}});
</script> """

    tmpl = Template(r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>PCF Dashboard</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
$plotly_cdn
<link rel="stylesheet" href="https://cdn.datatables.net/v/bs5/dt-2.0.7/datatables.min.css"/>
<script src="https://cdn.datatables.net/v/bs5/dt-2.0.7/datatables.min.js"></script>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
<style>
body { padding: 18px; background:#0b0c10; color:#e6e6e6; }
.header { display:flex; align-items:center; gap:16px; margin-bottom:16px; }
.header img { height:56px; }
@media (min-width: 992px) {
  .header img { height:80px; }
}
.header .logo-spacer { visibility:hidden; }
.header h2 { flex:1; text-align:center; }
.card-kpi { text-align:center; padding:16px; border-radius:12px; box-shadow:0 1px 6px rgba(0,0,0,.4); background:#121417; border:1px solid #22252b; }
.card-kpi.neutral { border:2px solid #3a3f47; }
.grid { display:grid; gap:16px; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); }
.plot { height: 380px; margin-bottom: 12px; background:#121417; border-radius:12px; }
.kpi-val { font-size:28px; font-weight:600; color:#f5f5f5; }
.kpi-sub { font-size:14px; color:#b8b8b8; }
.section { margin-top: 24px; }
.table-sm td, .table-sm th { padding:.25rem .5rem; }
.table, .table-bordered { color:#e6e6e6; }
.table thead th { background:#1a1f26; color:#e6e6e6; }
.table-striped > tbody > tr:nth-of-type(odd) { --bs-table-accent-bg: #171a1f; }
.btn-toggle { margin-bottom:8px; }
hr { border-color:#2a2f37; }
select, .form-select { background:#121417; color:#e6e6e6; border:1px solid #2a2f37; }
.badge { font-weight:500; }
.text-muted { color:#c8c8c8 !important; }
.kpi-reason { color:#ff4d4d !important; font-size:12px; }
a, a:link, a:visited { color:#8ab4f8; }
.alert { background:#1a1f26; border:1px solid #3a3f47; color:#e6e6e6; }
.headbar { display:flex; align-items:center; gap:12px; }
#lblFGUnits { font-size:0.9rem; opacity:0.85; }
</style>
</head>
<body>

<div class="header">
  <img src="$logo_url" alt="Dunlop">
  <h2 class="fw-bold m-0">Tablero de control - Gerencia Industrial</h2>
  <img src="$logo_url" alt="" class="logo-spacer">
</div>

$warn_html
$special_kpi_html

<div class="mb-3">
  <label class="form-label">Mes del tablero (últimos 12 meses)</label>
  <select id="monthSel" class="form-select" style="max-width:240px;"></select>
</div>

<div id="kpiCards" class="grid"></div>

<div class="section"><div id="bars12" class="plot"></div></div>

<h4 class="section">Tiempo de respuesta PCFs</h4>
<div class="section"><div id="avg24" class="plot"></div></div>
<button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_avg24">Mostrar datos</button>
<div id="tbl_avg24" style="display:none;">$avg24_table_html</div>

<h4 class="section">Distribución año actual</h4>

<div class="row">
  <div class="col-lg-6">
    <div id="pie_comm" class="plot"></div>
    <button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_comm">Mostrar datos</button>
    <div id="tbl_comm" style="display:none;">$comm_table_html</div>
  </div>
  <div class="col-lg-6">
    <div id="pie_ing" class="plot"></div>
    <button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_ing">Mostrar datos</button>
    <div id="tbl_ing" style="display:none;">$ing_table_html</div>
  </div>
</div>
<div class="row">
  <div class="col-lg-6">
    <div id="pie_cos" class="plot"></div>
    <button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_cos">Mostrar datos</button>
    <div id="tbl_cos" style="display:none;">$cost_table_html</div>
  </div>
  <div class="col-lg-6">
    <div id="pie_qual" class="plot"></div>
    <button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_qual">Mostrar datos</button>
    <div id="tbl_qual" style="display:none;">$qual_table_html</div>
  </div>
</div>

<h4 class="section">KPI Logística – Evolución 12 meses</h4>
<div class="section"><div id="kpi_log_hist" class="plot"></div></div>
<button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_kpi_hist">Mostrar datos</button>
<div id="tbl_kpi_hist" style="display:none;">$kpi_hist_table_html</div>

<h4 class="section">VIAJES por categoría – últimos 24 meses</h4>
<div class="section"><div id="stack24" class="plot"></div></div>
<button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_stack24">Mostrar datos</button>
<div id="tbl_stack24" style="display:none;">$stack24_summary_html</div>

<div class="headbar section">
  <h4 class="m-0">FACTURACIÓN GLOBAL – últimos 36 meses <span id="lblFGUnits">(ARS)</span></h4>
  <button id="btnToggleFG" class="btn btn-outline-light btn-sm" type="button">Ver en USD</button>
</div>
<div class="section"><div id="fact_global" class="plot"></div></div>
<button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_fact_global">Mostrar datos</button>
<div id="tbl_fact_global" style="display:none;">$fact_global_table_html</div>

<h4 class="section">Conversión a USD – Depurador</h4>
<button class="btn btn-secondary btn-sm btn-toggle" data-target="#tbl_fx_debug">Mostrar depurador FX</button>
<div id="tbl_fx_debug" style="display:none;">$fx_table_html</div>

<h4 class="section">Alarmas (últimos 90 días)</h4>
<table class="table table-striped table-bordered" style="width:100%">
  <thead><tr><th>PCF</th><th>Emisor</th><th>Fecha</th><th>Sector sin respuesta</th></tr></thead>
  <tbody>
    $alarms_html_rows
  </tbody>
</table>

$plotly_init
</body>
</html>
""")

    html = tmpl.safe_substitute(
        plotly_cdn=plotly_cdn,
        logo_url=logo_url,
        special_kpi_html=special_kpi_html,
        warn_html=warn_html,
        alarms_html_rows=alarms_html_rows,
        comm_table_html=comm_table_html,
        ing_table_html=ing_table_html,
        cost_table_html=cost_table_html,
        avg24_table_html=avg24_table_html,
        qual_table_html=qual_table_html,
        kpi_hist_table_html=kpi_hist_table_html,
        stack24_summary_html=stack24_summary_html,
        fact_global_table_html=fact_global_table_html,
        fx_table_html=fx_table_html,
        plotly_init=plotly_init,
    )

    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)

    try:
        ensure_state_dir()
        with open(LAST_OK_HTML, "w", encoding="utf-8") as f:
            f.write(os.path.abspath(OUT_HTML))
    except Exception:
        pass

    logging.info(f"HTML generado -> {OUT_HTML}")

# ================= Pipeline =================
def run_pipeline(svc, start_year: int, days_back: int, include_logistica_kpi: bool, state: dict, daily_log_kpi: bool=True):
    last_internal_ms = state.get("last_internal_ms")
    gmail_query = build_query(start_year, days_back, last_internal_ms)

    pcf_bucket, max_internal_ms = collect_messages(svc, gmail_query, last_internal_ms)
    df_all_new, _ = build_dataframes(pcf_bucket)

    hist_df = None
    if os.path.exists(DF_ALL_PKL):
        try:
            with open(DF_ALL_PKL, "rb") as f:
                hist_df = pickle.load(f)
        except Exception:
            hist_df = None

    frames = []
    if hist_df is not None and not hist_df.empty:
        if "PCF" in hist_df.columns:
            hist_df = hist_df.copy()
            hist_df["PCF"] = hist_df["PCF"].astype(str).map(normalize_pcf_tag)
        frames.append(hist_df)
    if df_all_new is not None and not df_all_new.empty:
        frames.append(df_all_new)

    if len(frames) == 0:
        df_all = pd.DataFrame()
    elif len(frames) == 1:
        df_all = frames[0].copy()
    else:
        union_cols = sorted(set().union(*[f.columns for f in frames]))
        frames = [f.reindex(columns=union_cols) for f in frames]
        df_all = (pd.concat(frames, ignore_index=True)
                    .sort_values(["PCF","Fecha inicio (UTC)"])
                    .drop_duplicates(subset=["PCF"], keep="first"))

    if df_all.empty:
        logging.info("Sin datos históricos ni nuevos. No se regeneran salidas.")
        if os.path.exists(LAST_OK_HTML):
            try:
                with open(LAST_OK_HTML, "r", encoding="utf-8") as f:
                    last_html_path = f.read().strip()
                return {
                    "subject": "PCF – Sin novedades",
                    "body": f"Sin PCF nuevos. {datetime.now(ART):%Y-%m-%d %H:%M} ART.",
                    "attachments": [last_html_path] if os.path.exists(last_html_path) else []
                }
            except Exception:
                pass
        return {
            "subject": "PCF – Sin novedades",
            "body": f"Sin PCF nuevos. {datetime.now(ART):%Y-%m-%d %H:%M} ART.",
            "attachments": []
        }

    df_complete = df_all[
        df_all["Δ a Ingeniería [h hábiles]"].notna()
        & df_all["Δ a Costos [h hábiles]"].notna()
        & df_all["Δ a Calidad [h hábiles]"].notna()
    ].copy()

    mask_excess = (
        (df_all["Hrs hábiles ING"].notna()     & (df_all["Hrs hábiles ING"]     > MAX_HOURS_HTML)) |
        (df_all["Hrs hábiles COSTOS"].notna()  & (df_all["Hrs hábiles COSTOS"]  > MAX_HOURS_HTML)) |
        (df_all["Hrs hábiles CALIDAD"].notna() & (df_all["Hrs hábiles CALIDAD"] > MAX_HOURS_HTML))
    )
    n_drop = int(mask_excess.sum())
    if n_drop > 0:
        logging.info(f"HTML: excluyendo {n_drop} PCF por > {MAX_HOURS_HTML} h hábiles en alguna respuesta")

    df_all_html = df_all[~mask_excess].copy()
    df_html = df_all_html[
        df_all_html["Δ a Ingeniería [h hábiles]"].notna()
        & df_all_html["Δ a Costos [h hábiles]"].notna()
        & df_all_html["Δ a Calidad [h hábiles]"].notna()
    ].copy()

    monthly_html, pies_html, month_kpis_html, alarms_df_html = build_aggregates(df_all_html, df_html)

    ignored = set(state.get("ignored_alarms", []))
    if alarms_df_html is not None and not alarms_df_html.empty and ignored:
        alarms_df_html = alarms_df_html[~alarms_df_html["PCF"].astype(str).isin(ignored)].copy()

    # KPI logística del día
    kpi_pct_logistica = None
    kpi_log_flag = None
    kpi_log_reason = None
    if include_logistica_kpi and daily_log_kpi:
        now_art = datetime.now(ART)
        try:
            fact_val, _, fact_reason = get_facturado_ml_hoy(svc, max_days_back=3)
            kpi_log_reason = fact_reason
            viajes_sum, hoja_mes, viajes_reason = _sum_by_headers_row3_xlsx_safe(VIAJES_XLSX_PATH, now_art)
            if fact_val and viajes_sum and fact_val != 0:
                kpi_pct_logistica = float((viajes_sum / fact_val) * 100)
                hoy_iso = now_art.date().isoformat()
                if (fact_reason and hoy_iso not in fact_reason):
                    kpi_log_flag = "Facturado desactualizado"
                if viajes_reason and viajes_reason != "ok":
                    kpi_log_reason = (kpi_log_reason or "") + f" | VIAJES: {viajes_reason}"
                label = f"{now_art.year:04d}-{now_art.month:02d}"
                state.setdefault("kpi_log_history", {})
                state["kpi_log_history"][label] = {
                    "pct": kpi_pct_logistica,
                    "fact_value": float(fact_val),
                    "fact_date": hoy_iso,
                    "viajes_sum": float(viajes_sum),
                    "sheet": hoja_mes
                }
            else:
                logging.warning("KPI logística del día no calculable.")
        except Exception as e:
            logging.exception(f"Error calculando KPI logística: {e}")
            kpi_pct_logistica = None

    # Historias y series
    kpi_hist_last12 = _kpi_hist_last12_from_state(state)
    fact_global_last36 = _fact_global_last36_from_state(state)
    stack24 = build_stack_viajes_last24(VIAJES_XLSX_PATH)

    # Conversión a USD usando CSV local
    fx_usd_series = []
    fx_usd_debug = []
    csv_warn = None
    try:
        fx_usd_series, fx_usd_debug, csv_warn = build_fact_global_usd_series_from_csv(state, FX_CSV_PATH)
    except Exception as e:
        fx_usd_debug = [{"label":"-", "reason":f"error_fx_csv:{e}"}]
        csv_warn = f"Error leyendo FX CSV: {e}"

    export_excel(df_all, df_complete, monthly_html)
    export_html(df_all_html, df_html, monthly_html, pies_html, month_kpis_html, alarms_df_html,
                kpi_pct_logistica=kpi_pct_logistica,
                kpi_log_flag=kpi_log_flag,
                kpi_log_reason=kpi_log_reason,
                kpi_hist=kpi_hist_last12,
                fact_global_hist=fact_global_last36,
                stack24=stack24,
                fact_global_usd=fx_usd_series,
                fx_debug=fx_usd_debug,
                csv_warn=csv_warn)

    if max_internal_ms and (not last_internal_ms or max_internal_ms > last_internal_ms):
        state["last_internal_ms"] = max_internal_ms
    state.setdefault("start_year", start_year)
    save_state(state)
    try:
        with open(DF_ALL_PKL,"wb") as f:
            pickle.dump(df_all, f, protocol=pickle.HIGHEST_PROTOCOL)
    except Exception as e:
        logging.warning(f"No se pudo guardar DF_ALL_PKL: {e}")

    warn_line = f"\nAviso: {csv_warn}" if csv_warn else ""
    cuerpo = f"Se adjunta {OUT_HTML}. Generado el {datetime.now(ART).strftime('%Y-%m-%d %H:%M')} ART.{warn_line}"
    return {"subject": "PCF – Dashboard HTML",
            "body": cuerpo,
            "attachments": [OUT_HTML]}

# ================= KPI Logística histórico =================
def _month_bounds(y: int, m: int):
    start = datetime(y, m, 1, tzinfo=ART)
    if m == 12:
        end_excl = datetime(y+1, 1, 1, tzinfo=ART)
    else:
        end_excl = datetime(y, m+1, 1, tzinfo=ART)
    return start, end_excl

def build_kpi_log_history(svc, state, months_back: int):
    now = datetime.now(ART)
    hist = state.get("kpi_log_history", {}) or {}

    for k in range(months_back-1, -1, -1):
        dt = (now - pd.DateOffset(months=k)).to_pydatetime().replace(tzinfo=ART)
        y, m = dt.year, dt.month
        label = f"{y:04d}-{m:02d}"
        logging.info(f"[KPI HIST] Procesando {label}")
        fact_val, fact_date, _, reason = _fact_last_of_month(svc, y, m)
        if reason != "ok":
            logging.info(f"[KPI HIST] {label} fact: {reason}")
        viajes_sum, sheet, v_reason = _sum_by_headers_row3_xlsx_safe(VIAJES_XLSX_PATH, dt)
        if v_reason != "ok":
            logging.info(f"[KPI HIST] {label} viajes: {v_reason}")

        pct = None
        if fact_val and viajes_sum and fact_val != 0:
            pct = float((viajes_sum / fact_val) * 100)

        hist[label] = {
            "pct": pct,
            "fact_value": float(fact_val) if fact_val is not None else None,
            "fact_date": fact_date,
            "viajes_sum": float(viajes_sum) if viajes_sum is not None else None,
            "sheet": sheet
        }

    state["kpi_log_history"] = hist
    save_state(state)
    logging.info("[KPI HIST] Actualizado.")

def _kpi_hist_last12_from_state(state):
    hist = state.get("kpi_log_history", {}) or {}
    if not hist:
        return []
    labels = sorted(hist.keys())[-12:]
    out = []
    for lab in labels:
        rec = hist.get(lab, {})
        out.append({
            "label": lab,
            "pct": rec.get("pct"),
            "fact_value": rec.get("fact_value"),
            "fact_date": rec.get("fact_date"),
            "viajes_sum": rec.get("viajes_sum"),
            "sheet": rec.get("sheet"),
        })
    return out

# ================= Main =================
def main():
    parser = argparse.ArgumentParser(description="PCF Bot Dashboard")
    parser.add_argument("--start-year", type=int, default=None, help="Año inicial si no hay estado previo")
    parser.add_argument("--days-back", type=int, default=5, help="Ventana delta si ya hay estado")
    parser.add_argument("--daemon", action="store_true", help="Ejecutar en modo residente 20:00/22:00")

    parser.add_argument("--full-rescan-years", type=int, default=None,
                        help="Ignora estado y reescanea los últimos N años completos (desde enero)")
    parser.add_argument("--purge-state", action="store_true",
                        help="Elimina .pcfbot/state.json y df_all.pkl antes de correr")

    parser.add_argument("--no-log-kpi", action="store_true",
                        help="Desactiva el KPI de logística en esta corrida manual")

    parser.add_argument("--build-log-history", type=int, default=None,
                        help="Construye historial KPI logística de los últimos N meses")

    parser.add_argument("--build-fact-global", action="store_true",
                        help="Construye historial FACTURACIÓN GLOBAL de los últimos 36 meses (usar --months-back para cambiar)")

    parser.add_argument("--months-back", type=int, default=36,
                        help="Cantidad de meses hacia atrás para historiales")

    parser.add_argument("--rebuild-fact-global", action="store_true",
                        help="Reconstruye toda la serie FACTURACIÓN GLOBAL ignorando cache")

    parser.add_argument("--debug", action="store_true",
                        help="Nivel de log DEBUG")

    args = parser.parse_args()

    if args.debug:
        logging.getLogger().setLevel(logging.DEBUG)

    state = load_state()

    if args.purge_state:
        try:
            if os.path.exists(STATE_FILE): os.remove(STATE_FILE)
            if os.path.exists(DF_ALL_PKL): os.remove(DF_ALL_PKL)
            state = _state_defaults()
            logging.info("Estado purgado.")
        except Exception as e:
            logging.warning(f"No se pudo purgar estado: {e}")

    if args.full_rescan_years:
        start_year = datetime.now(ART).year - args.full_rescan_years
        state["start_year"] = start_year
        state["last_internal_ms"] = None
        save_state(state)
        logging.info(f"Full rescan activado. start_year={start_year}")

    svc = gmail_service()

    start_year = state.get("start_year") or args.start_year or 2024
    state["start_year"] = start_year
    save_state(state)

    if args.build_log_history is not None:
        build_kpi_log_history(svc, state, months_back=args.build_log_history)
        return

    if args.build_fact_global:
        rebuild = bool(args.rebuild_fact_global)
        build_fact_global_history(svc, state, months_back=args.months_back, rebuild=rebuild)
        return

    if args.daemon:
        # Loop simple 20:00/22:00
        res_now = run_pipeline(svc, start_year, args.days_back,
                               include_logistica_kpi=True, state=state, daily_log_kpi=True)
        send_results_via_email(svc, EMAIL_TO, res_now["subject"], res_now["body"], res_now["attachments"])
        last_run_20 = None
        last_send_22 = None
        pending_for_send = None
        while True:
            now = datetime.now(ART)
            tgt20 = now.replace(hour=20, minute=0, second=0, microsecond=0)
            tgt22 = now.replace(hour=22, minute=0, second=0, microsecond=0)
            if now >= tgt20 and (last_run_20 is None or last_run_20.date() != now.date()):
                try:
                    pending_for_send = run_pipeline(
                        svc, start_year, args.days_back,
                        include_logistica_kpi=True, state=state, daily_log_kpi=True
                    )
                    last_run_20 = now
                    logging.info(f"Pipeline 20:00 generado {now.date()}")
                except Exception as e:
                    logging.exception(f"Error pipeline 20:00: {e}")
            if now >= tgt22 and (last_send_22 is None or last_send_22.date() != now.date()):
                try:
                    to_send = pending_for_send or res_now
                    send_results_via_email(svc, EMAIL_TO, to_send["subject"], to_send["body"], to_send["attachments"])
                    last_send_22 = now
                    logging.info(f"Envío 22:00 realizado {now.date()}")
                except Exception as e:
                    logging.exception(f"Error envío 22:00: {e}")
            pytime.sleep(60)
        # no return

    # corrida normal
    res = run_pipeline(svc, start_year, args.days_back,
                       include_logistica_kpi=not args.no_log_kpi, state=state, daily_log_kpi=not args.no_log_kpi)
    send_results_via_email(svc, EMAIL_TO, res["subject"], res["body"], res["attachments"])

if __name__ == "__main__":
    main()
