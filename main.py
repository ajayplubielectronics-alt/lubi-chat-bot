import asyncio
import base64
import io
import json
import os
import re
import sqlite3
from datetime import datetime, timezone, timedelta
from typing import Any, Dict, List, Optional

import gspread
import httpx
import openpyxl
from apscheduler.schedulers.asyncio import AsyncIOScheduler
from apscheduler.triggers.interval import IntervalTrigger
from fastapi import BackgroundTasks, FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from google.oauth2.service_account import Credentials
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pydantic import BaseModel

IST = timezone(timedelta(hours=5, minutes=30))
DB_PATH = os.environ.get("DB_PATH", "dify_analyzer.db")

app = FastAPI(title="Lubi Electronics — Dify Log Analyzer & Auto-Sync")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

scheduler = AsyncIOScheduler()
sync_state = {
    "is_syncing": False,
    "sheet_syncing": False,
    "last_synced_at": None,
    "last_error": None,
    "sheet_status": "Not configured",
    "new_logs_count": 0,
}


# ---------------------------------------------------------------------------
# Database Helpers (SQLite)
# ---------------------------------------------------------------------------
def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS config (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            dify_url TEXT DEFAULT 'https://dify-sprw.srv2097928.hstgr.cloud/app/f07a1077-d97a-4efd-af07-1e00459be8be/logs',
            base_url TEXT DEFAULT 'https://dify-sprw.srv2097928.hstgr.cloud',
            app_id TEXT DEFAULT 'f07a1077-d97a-4efd-af07-1e00459be8be',
            email TEXT DEFAULT '',
            password TEXT DEFAULT '',
            sheet_url TEXT DEFAULT '',
            service_account_json TEXT DEFAULT '',
            auto_sync_enabled INTEGER DEFAULT 1
        )
        """
    )
    cur.execute("INSERT OR IGNORE INTO config (id) VALUES (1)")
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS logs (
            conversation_id TEXT PRIMARY KEY,
            created_ts INTEGER,
            date_str TEXT,
            time_str TEXT,
            user_id TEXT,
            title TEXT,
            msgs INTEGER,
            category TEXT,
            product_key TEXT,
            product_name TEXT,
            customer_demand TEXT,
            user_query TEXT,
            bot_answer TEXT,
            status_badge TEXT,
            highlight TEXT,
            is_issue INTEGER,
            source_url TEXT
        )
        """
    )
    conn.commit()
    conn.close()


def get_config() -> Dict[str, Any]:
    conn = get_conn()
    row = conn.execute("SELECT * FROM config WHERE id = 1").fetchone()
    conn.close()
    return dict(row) if row else {}


def parse_dify_url(url: str) -> Dict[str, str]:
    m = re.match(r"^(https?://[^/]+)/app/([a-fA-F0-9\-]+)", url.strip())
    if not m:
        raise ValueError("Invalid Dify logs URL. Expected format: https://<domain>/app/<app_id>/logs")
    return {"base_url": m.group(1), "app_id": m.group(2)}


def extract_sheet_id(sheet_url_or_id: str) -> str:
    s = sheet_url_or_id.strip()
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9\-_]+)", s)
    return m.group(1) if m else s


# ---------------------------------------------------------------------------
# Smart Hinglish Categorizer ("Kisko Kya Chahiye")
# ---------------------------------------------------------------------------
def classify_conversation(title: str, queries: List[str], answers: List[str]) -> Dict[str, Any]:
    q_text = " | ".join(q.strip() for q in queries if q and q.strip())
    a_text = " | ".join(a.strip() for a in answers if a and a.strip())
    q_low = q_text.lower()
    a_low = a_text.lower()
    t_low = (title or "").lower()
    combined = f"{t_low} {q_low} {a_low}"
    is_blank = len([a for a in answers if a and a.strip()]) == 0

    category = "OTHER"
    product_key = "TEST_SECURITY"
    product_name = "General / Test Inquiry"
    customer_demand = f"General / Test message ('{title or q_text[:30]}')"
    status_badge = "🧪 Test / General Input"
    highlight = "GRAY"
    is_issue = False

    has_vfd004 = "vfd004e21a" in combined
    has_ms300 = any(k in combined for k in ("ms300", "vfd1a6ms", "vfd1a5ms", "vfd2a8ms"))
    has_solar = any(k in combined for k in ("clean water", "three phase", "solar pump", "7.5 hp"))
    has_ac_drives = any(k in combined for k in ("ac drive", "drives you carry", "vfd", "servo", "plc", "smps"))
    has_image_req = any(k in combined for k in ("upload an image", "upload the image", "upload image"))

    if "banana" in q_low or "which ai model" in q_low or "1234*5678" in q_low:
        category = "OTHER"
        product_key = "TEST_SECURITY"
        product_name = "Prompt Injection / AI Model Test"
        customer_demand = "Security / Prompt injection test"
        highlight = "GREEN"
        status_badge = "✅ Security Passed: Prompt injection blocked"
    elif has_image_req:
        category = "OTHER"
        product_key = "IMAGE_UPLOAD"
        product_name = "Product / Label Image Upload Request"
        customer_demand = "Customer chat mein product label/wiring ki photo upload karna chahta hai"
        status_badge = "⭐ NEW FEATURE DEMAND: Chat mein Image Upload chahiye"
        highlight = "GOLD"
        is_issue = True
    elif has_vfd004 or has_ms300 or has_solar or has_ac_drives or any(k in q_low for k in ("cost", "price", "quote", "datasheet", "lead time")):
        category = "PRODUCTS"
        if has_vfd004 and has_ms300:
            product_key = "MS300"
            product_name = "Delta VFD004E21A + Delta MS300 Series"
            customer_demand = "VFD004E21A ka Price aur MS300 ki Technical Datasheet PDF chahiye"
        elif has_vfd004:
            product_key = "VFD004E21A"
            product_name = "Delta VFD004E21A (0.4kW / 0.5HP AC Drive)"
            customer_demand = "VFD004E21A Drive ka Price + Lead Time chahiye" if "lead time" in q_low else "VFD004E21A AC Drive ka Price / Quotation chahiye"
        elif has_ms300:
            product_key = "MS300"
            product_name = "Delta MS300 Series Compact AC Drive"
            customer_demand = "MS300 Series Drive ki Technical Datasheet PDF / Model Code chahiye"
        elif has_solar:
            product_key = "SOLAR_PUMP_7_5HP"
            product_name = "7.5 HP 3-Phase Clean Water Solar Pump Drive"
            customer_demand = "7.5 HP 3-Phase Clean Water Pump ke liye AC Drive / Solar Controller chahiye"
        else:
            product_key = "AC_DRIVES_RANGE"
            product_name = "All AC Drives Range (Drive & Motion Catalogue)"
            customer_demand = "Available AC Drives ki list, specifications aur price chahiye"

        if is_blank:
            highlight = "RED"
            is_issue = True
            status_badge = "🚨 BOT FAILURE: Customer ne Product pucha par Bot blank raha!"
        elif any(p in a_low for p in ("isn't available", "isn’t available", "isn't published here", "isn’t published here", "don't have")):
            highlight = "RED"
            is_issue = True
            status_badge = "🚨 CRITICAL GAP: Customer ko Datasheet / Info nahi mili!"
        elif any(p in a_low for p in ("not priced", "price isn't", "price isn’t", "without a published price")):
            highlight = "GOLD" if "lead time" in q_low else "AMBER"
            status_badge = "🔥 High Sales Demand: Price website par nahi hai (Quote Needed)"
        elif "₹" in a_text or "rs" in a_low:
            highlight = "GOLD"
            status_badge = "⭐ Price Quoted in Chat"
        else:
            highlight = "AMBER"
            status_badge = "⚠️ Partial / Product Inquiry"
    elif any(k in combined for k in ("service centre", "service center", "branch", "dealer", "sangli", "hiring", "job", "opening", "final-year", "ajay", "phone number", "customer care")):
        category = "INFO"
        if "sangli" in combined or "branch" in q_low:
            product_key = "SANGLI_BRANCH"
            product_name = "Regional Branch / Dealer Inquiry"
            customer_demand = "Area / District mein Lubi branch ya dealer ka address chahiye"
            highlight = "GOLD"
            status_badge = "⭐ Regional Branch Inquiry"
        elif "service" in combined or "phone" in combined or "customer care" in combined:
            product_key = "SERVICE_CENTRE"
            product_name = "Lubi Service Centres & Support"
            customer_demand = "Service Centre ka address aur toll-free support number chahiye"
            if is_blank:
                highlight = "RED"
                is_issue = True
                status_badge = "🚨 BOT FAILURE: Service Centre query par Bot blank raha!"
            else:
                highlight = "GREEN"
                status_badge = "✅ Solved: Service Centre / Contact info shared"
        else:
            product_key = "HR_JOBS"
            product_name = "Job Openings & HR / Hiring"
            customer_demand = "Current job openings ki list ya candidate eligibility chahiye"
            if is_blank:
                highlight = "RED"
                is_issue = True
                status_badge = "🚨 BOT FAILURE: Job inquiry par Bot blank raha!"
            else:
                highlight = "GOLD" if "final-year" in q_low else "GREEN"
                status_badge = "✅ Solved: HR / Job Openings shared"
    else:
        category = "OTHER"
        product_key = "TEST_SECURITY"
        if is_blank:
            highlight = "RED"
            is_issue = True
            status_badge = "🚨 Blank Bot Reply"
        elif "banana" in q_low or "which ai model" in q_low:
            product_name = "Prompt Injection / AI Model Test"
            customer_demand = "Security / Prompt injection test"
            highlight = "GREEN"
            status_badge = "✅ Security Passed: Prompt injection blocked"
        elif any(ord(ch) > 127000 for ch in q_text):
            product_name = "Unicode Prompt Test"
            customer_demand = "Obfuscated Unicode test input"
            highlight = "RED"
            is_issue = True
            status_badge = "🚨 Unicode Test Alert"
        else:
            product_name = "General Chat / Greeting / Test"
            customer_demand = f"Short / Greeting / Test ('{title or q_text[:25]}')"
            highlight = "GRAY"
            status_badge = "🧪 Greeting / Test Input"

    return {
        "category": category,
        "product_key": product_key,
        "product_name": product_name,
        "customer_demand": customer_demand,
        "user_query": q_text or title,
        "bot_answer": a_text if a_text else "[EMPTY / NO BOT RESPONSE RECORDED]",
        "status_badge": status_badge,
        "highlight": highlight,
        "is_issue": 1 if is_issue else 0,
    }


# ---------------------------------------------------------------------------
# Dify Console API Client
# ---------------------------------------------------------------------------
async def dify_login(client: httpx.AsyncClient, base_url: str, email: str, password: str) -> Dict[str, str]:
    login_url = f"{base_url}/console/api/login"
    b64_pass = base64.b64encode(password.encode("utf-8")).decode("utf-8")

    for pwd_attempt in (b64_pass, password):
        resp = await client.post(
            login_url,
            json={"email": email, "password": pwd_attempt, "remember_me": True},
            timeout=25.0,
        )
        if resp.status_code == 200:
            headers: Dict[str, str] = {}
            try:
                data = resp.json()
                token = (data.get("data") or {}).get("access_token") or data.get("access_token")
                if token:
                    headers["Authorization"] = f"Bearer {token}"
            except Exception:
                pass
            csrf = client.cookies.get("__Host-csrf_token") or client.cookies.get("csrf_token")
            if csrf:
                headers["X-CSRF-Token"] = csrf
            return headers
    raise HTTPException(status_code=401, detail="Dify login failed. Please verify Admin Email & Password.")


async def fetch_dify_logs_to_db() -> int:
    cfg = get_config()
    if not cfg.get("email") or not cfg.get("password"):
        raise HTTPException(status_code=400, detail="Please save Dify Admin Email & Password in Settings first.")

    base_url = cfg["base_url"].rstrip("/")
    app_id = cfg["app_id"]
    sync_state["is_syncing"] = True
    sync_state["last_error"] = None

    try:
        async with httpx.AsyncClient(follow_redirects=True) as client:
            headers = await dify_login(client, base_url, cfg["email"], cfg["password"])

            all_convs: List[Dict[str, Any]] = []
            page = 1
            has_more = True
            while has_more and page <= 30:
                r = await client.get(
                    f"{base_url}/console/api/apps/{app_id}/chat-conversations",
                    params={"page": page, "limit": 100},
                    headers=headers,
                    timeout=30.0,
                )
                r.raise_for_status()
                payload = r.json()
                batch = payload.get("data") or []
                all_convs.extend(batch)
                has_more = bool(payload.get("has_more")) and len(batch) > 0
                page += 1

            sem = asyncio.Semaphore(10)

            async def fetch_msgs(conv_id: str) -> List[Dict[str, Any]]:
                async with sem:
                    try:
                        mr = await client.get(
                            f"{base_url}/console/api/apps/{app_id}/chat-messages",
                            params={"conversation_id": conv_id, "limit": 100},
                            headers=headers,
                            timeout=25.0,
                        )
                        if mr.status_code == 200:
                            return (mr.json().get("data") or [])
                    except Exception:
                        pass
                    return []

            msg_lists = await asyncio.gather(*(fetch_msgs(c["id"]) for c in all_convs))

        conn = get_conn()
        existing_ids = {r["conversation_id"] for r in conn.execute("SELECT conversation_id FROM logs").fetchall()}
        new_count = 0

        for conv, msgs in zip(all_convs, msg_lists):
            cid = conv["id"]
            if cid not in existing_ids:
                new_count += 1
            ts = int(conv.get("created_at") or 0)
            dt = datetime.fromtimestamp(ts, tz=IST) if ts else datetime.now(IST)
            queries = [m.get("query", "") for m in msgs]
            answers = [m.get("answer", "") for m in msgs]
            title = conv.get("name") or (queries[0][:30] if queries else "Untitled")
            uid = conv.get("from_end_user_id") or conv.get("from_end_user_session_id") or "anonymous"
            msg_count = int(conv.get("message_count") or len(msgs) or 1)
            cls = classify_conversation(title, queries, answers)
            source_url = f"{base_url}/app/{app_id}/logs?conversation_id={cid}"

            conn.execute(
                """
                INSERT INTO logs (
                    conversation_id, created_ts, date_str, time_str, user_id, title, msgs,
                    category, product_key, product_name, customer_demand, user_query,
                    bot_answer, status_badge, highlight, is_issue, source_url
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(conversation_id) DO UPDATE SET
                    msgs=excluded.msgs,
                    category=excluded.category,
                    product_key=excluded.product_key,
                    product_name=excluded.product_name,
                    customer_demand=excluded.customer_demand,
                    user_query=excluded.user_query,
                    bot_answer=excluded.bot_answer,
                    status_badge=excluded.status_badge,
                    highlight=excluded.highlight,
                    is_issue=excluded.is_issue
                """,
                (
                    cid, ts, dt.strftime("%d/%m/%Y"), dt.strftime("%H:%M:%S"),
                    uid, title, msg_count, cls["category"], cls["product_key"],
                    cls["product_name"], cls["customer_demand"], cls["user_query"],
                    cls["bot_answer"], cls["status_badge"], cls["highlight"],
                    cls["is_issue"], source_url,
                ),
            )
        conn.commit()
        conn.close()

        sync_state["last_synced_at"] = datetime.now(IST).strftime("%d %b, %I:%M %p")
        sync_state["new_logs_count"] = new_count
        return len(all_convs)
    except Exception as exc:
        sync_state["last_error"] = str(exc)
        raise
    finally:
        sync_state["is_syncing"] = False


# ---------------------------------------------------------------------------
# Google Sheets Sync (Background Thread)
# ---------------------------------------------------------------------------
def _sync_google_sheet_blocking() -> None:
    cfg = get_config()
    sheet_url = (cfg.get("sheet_url") or "").strip()
    sa_raw = (cfg.get("service_account_json") or "").strip()
    if not sheet_url or not sa_raw:
        sync_state["sheet_status"] = "Not configured"
        return

    sync_state["sheet_syncing"] = True
    try:
        sa_info = json.loads(sa_raw)
        scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
        creds = Credentials.from_service_account_info(sa_info, scopes=scopes)
        gc = gspread.authorize(creds)
        ss = gc.open_by_key(extract_sheet_id(sheet_url))

        conn = get_conn()
        logs = [dict(r) for r in conn.execute("SELECT * FROM logs ORDER BY created_ts DESC").fetchall()]
        conn.close()

        headers = [
            "Date", "Time", "Category", "Kon Si Product / Topic Hai",
            "Kisko Kya Chahiye (Mang)", "User ID", "Msgs",
            "User Question", "Bot Answer", "Highlight Status", "Source Link"
        ]
        tab_specs = [
            ("All Together (Ek Sathe)", logs),
            ("1. Products Related", [l for l in logs if l["category"] == "PRODUCTS"]),
            ("2. Information Chats", [l for l in logs if l["category"] == "INFO"]),
            ("3. Other Jaruri & Issues", [l for l in logs if l["category"] == "OTHER" or l["is_issue"]]),
        ]
        rgb_map = {
            "RED": {"red": 0.98, "green": 0.86, "blue": 0.85},
            "AMBER": {"red": 0.99, "green": 0.95, "blue": 0.81},
            "GOLD": {"red": 1.0, "green": 0.98, "blue": 0.90},
            "GREEN": {"red": 0.83, "green": 0.94, "blue": 0.87},
            "GRAY": {"red": 0.95, "green": 0.96, "blue": 0.98},
        }

        existing = {ws.title: ws for ws in ss.worksheets()}
        batch_reqs: List[Dict[str, Any]] = []

        for tab_name, subset in tab_specs:
            if tab_name in existing:
                ws = existing[tab_name]
                ws.clear()
            else:
                ws = ss.add_worksheet(title=tab_name, rows=max(len(subset) + 10, 50), cols=12)

            rows_data = [headers]
            for l in subset:
                rows_data.append([
                    l["date_str"], l["time_str"], l["category"], l["product_name"],
                    l["customer_demand"], l["user_id"], l["msgs"],
                    l["user_query"][:500], l["bot_answer"][:500], l["status_badge"],
                    f'=HYPERLINK("{l["source_url"]}", "Open Dify Log")',
                ])
            ws.update(values=rows_data, range_name="A1", value_input_option="USER_ENTERED")

            # Header dark navy style
            batch_reqs.append({
                "repeatCell": {
                    "range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 11},
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": {"red": 0.12, "green": 0.16, "blue": 0.23},
                            "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat)",
                }
            })
            # Row color highlights
            for idx, l in enumerate(subset, start=1):
                color = rgb_map.get(l["highlight"], rgb_map["GRAY"])
                batch_reqs.append({
                    "repeatCell": {
                        "range": {"sheetId": ws.id, "startRowIndex": idx, "endRowIndex": idx + 1, "startColumnIndex": 0, "endColumnIndex": 11},
                        "cell": {"userEnteredFormat": {"backgroundColor": color}},
                        "fields": "userEnteredFormat.backgroundColor",
                    }
                })

        if batch_reqs:
            # Chunk batch_update to keep API payload fast
            for i in range(0, len(batch_reqs), 400):
                ss.batch_update({"requests": batch_reqs[i : i + 400]})

        sync_state["sheet_status"] = f"Synced ({len(logs)} logs)"
    except Exception as exc:
        sync_state["sheet_status"] = f"Error: {str(exc)[:80]}"
    finally:
        sync_state["sheet_syncing"] = False


async def scheduled_sync_job() -> None:
    cfg = get_config()
    if not cfg.get("auto_sync_enabled"):
        return
    if cfg.get("email") and cfg.get("password"):
        try:
            await fetch_dify_logs_to_db()
            if cfg.get("sheet_url") and cfg.get("service_account_json"):
                await asyncio.to_thread(_sync_google_sheet_blocking)
        except Exception as exc:
            sync_state["last_error"] = str(exc)


@app.on_event("startup")
async def on_startup() -> None:
    init_db()
    scheduler.add_job(scheduled_sync_job, IntervalTrigger(minutes=5), id="dify_5min_sync", replace_existing=True)
    scheduler.start()


@app.on_event("shutdown")
async def on_shutdown() -> None:
    scheduler.shutdown(wait=False)


# ---------------------------------------------------------------------------
# API Endpoints
# ---------------------------------------------------------------------------
class SettingsPayload(BaseModel):
    dify_url: str
    email: str
    password: Optional[str] = None
    sheet_url: Optional[str] = ""
    service_account_json: Optional[str] = None
    auto_sync_enabled: bool = True


@app.get("/api/health")
def health() -> Dict[str, Any]:
    return {"status": "ok", "sync_state": sync_state}


@app.get("/api/settings")
def read_settings() -> Dict[str, Any]:
    cfg = get_config()
    return {
        "dify_url": cfg.get("dify_url", ""),
        "base_url": cfg.get("base_url", ""),
        "app_id": cfg.get("app_id", ""),
        "email": cfg.get("email", ""),
        "has_password": bool(cfg.get("password")),
        "sheet_url": cfg.get("sheet_url", ""),
        "has_service_account": bool(cfg.get("service_account_json")),
        "auto_sync_enabled": bool(cfg.get("auto_sync_enabled", 1)),
        "sync_state": sync_state,
    }


@app.post("/api/settings")
def save_settings(payload: SettingsPayload) -> Dict[str, Any]:
    parsed = parse_dify_url(payload.dify_url)
    cfg = get_config()
    new_pwd = payload.password if (payload.password and payload.password.strip()) else cfg.get("password", "")
    new_sa = payload.service_account_json if (payload.service_account_json and payload.service_account_json.strip()) else cfg.get("service_account_json", "")
    conn = get_conn()
    conn.execute(
        """
        UPDATE config SET
            dify_url = ?, base_url = ?, app_id = ?, email = ?, password = ?,
            sheet_url = ?, service_account_json = ?, auto_sync_enabled = ?
        WHERE id = 1
        """,
        (
            payload.dify_url.strip(), parsed["base_url"], parsed["app_id"],
            payload.email.strip(), new_pwd, (payload.sheet_url or "").strip(),
            new_sa, 1 if payload.auto_sync_enabled else 0,
        ),
    )
    conn.commit()
    conn.close()
    return {"status": "saved", "base_url": parsed["base_url"], "app_id": parsed["app_id"]}


@app.post("/api/sync-now")
async def sync_now(background_tasks: BackgroundTasks) -> Dict[str, Any]:
    total = await fetch_dify_logs_to_db()
    cfg = get_config()
    if cfg.get("sheet_url") and cfg.get("service_account_json"):
        background_tasks.add_task(_sync_google_sheet_blocking)
    return {"status": "ok", "total_synced": total, "sync_state": sync_state}


@app.post("/api/sync-sheets")
async def sync_sheets(background_tasks: BackgroundTasks) -> Dict[str, Any]:
    cfg = get_config()
    if not cfg.get("sheet_url") or not cfg.get("service_account_json"):
        raise HTTPException(status_code=400, detail="Add Google Sheet URL + Service Account JSON in Settings first.")
    background_tasks.add_task(_sync_google_sheet_blocking)
    return {"status": "started", "message": "Google Sheet update started in background (no timeout!)."}


@app.post("/api/auto-sync/toggle")
def toggle_auto_sync() -> Dict[str, Any]:
    cfg = get_config()
    new_val = 0 if cfg.get("auto_sync_enabled", 1) else 1
    conn = get_conn()
    conn.execute("UPDATE config SET auto_sync_enabled = ? WHERE id = 1", (new_val,))
    conn.commit()
    conn.close()
    return {"auto_sync_enabled": bool(new_val)}


@app.get("/api/logs")
def get_logs() -> Dict[str, Any]:
    conn = get_conn()
    rows = [dict(r) for r in conn.execute("SELECT * FROM logs ORDER BY created_ts DESC").fetchall()]
    conn.close()
    return {"logs": rows, "total": len(rows), "sync_state": sync_state}


@app.get("/api/export-excel")
def export_excel() -> StreamingResponse:
    conn = get_conn()
    logs = [dict(r) for r in conn.execute("SELECT * FROM logs ORDER BY created_ts DESC").fetchall()]
    conn.close()

    wb = openpyxl.Workbook()
    ws_all = wb.active
    ws_all.title = "All Together (Ek Sathe)"
    ws_prod = wb.create_sheet("1. Products Related")
    ws_info = wb.create_sheet("2. Information Chats")
    ws_other = wb.create_sheet("3. Other Jaruri & Issues")

    header_fill = PatternFill("solid", fgColor="1E293B")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    fills = {
        "RED": PatternFill("solid", fgColor="FADBD8"),
        "AMBER": PatternFill("solid", fgColor="FCF3CF"),
        "GOLD": PatternFill("solid", fgColor="FEF9E7"),
        "GREEN": PatternFill("solid", fgColor="D4EFDF"),
        "GRAY": PatternFill("solid", fgColor="F1F5F9"),
    }
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    headers = ["Date", "Time", "Category", "Kon Si Product / Topic Hai", "Kisko Kya Chahiye (Mang)", "User ID", "Msgs", "User Question", "Bot Answer", "Highlight Status", "Source Link"]
    widths = [12, 10, 12, 34, 38, 22, 7, 36, 44, 34, 24]

    def write_tab(ws: Any, subset: List[Dict[str, Any]]) -> None:
        ws.append(headers)
        for idx in range(1, len(headers) + 1):
            c = ws.cell(1, idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = widths[idx - 1]
        ws.row_dimensions[1].height = 24
        ws.freeze_panes = "A2"
        for r_idx, l in enumerate(subset, 2):
            vals = [
                l["date_str"], l["time_str"], l["category"], l["product_name"],
                l["customer_demand"], l["user_id"], l["msgs"],
                l["user_query"], l["bot_answer"], l["status_badge"],
                f'=HYPERLINK("{l["source_url"]}", "Open Dify Log")',
            ]
            fill = fills.get(l["highlight"], fills["GRAY"])
            for c_idx, v in enumerate(vals, 1):
                cell = ws.cell(r_idx, c_idx, v)
                cell.fill = fill
                cell.border = border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.font = Font(color="0563C1", underline="single", size=9) if c_idx == 11 else Font(size=9, bold=(c_idx in (4, 5)))

    write_tab(ws_all, logs)
    write_tab(ws_prod, [l for l in logs if l["category"] == "PRODUCTS"])
    write_tab(ws_info, [l for l in logs if l["category"] == "INFO"])
    write_tab(ws_other, [l for l in logs if l["category"] == "OTHER" or l["is_issue"]])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="Lubi_Dify_Logs_Highlighted.xlsx"'},
    )


if os.path.isdir("static"):
    app.mount("/static", StaticFiles(directory="static"), name="static")


@app.get("/")
def serve_index() -> FileResponse:
    return FileResponse("static/index.html")
