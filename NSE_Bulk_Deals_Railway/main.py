"""
NSE Bulk Deals — Telegram Bot for Railway.app
Sends NSE Bulk Deals Excel file to Telegram every weekday at 8:30 PM IST.
Supports /fetch command for manual on-demand data retrieval.
"""

import os, sys, time, datetime, requests, schedule, threading
import pandas as pd
from io import StringIO
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import pytz

# ── CONFIG (from environment variables) ───────────────────────────────────────
BOT_TOKEN  = os.environ.get("BOT_TOKEN",  "8847960018:AAELy0XTc_Yv0k4gZZBvM_VZP82DomR08a8")
CHAT_ID    = os.environ.get("CHAT_ID",    "1755360257")
IST        = pytz.timezone("Asia/Kolkata")
EXCEL_FILE = Path("/app/data/NSE_Bulk_Deals.xlsx")
EXCEL_FILE.parent.mkdir(parents=True, exist_ok=True)

TELEGRAM_API = f"https://api.telegram.org/bot{BOT_TOKEN}"

NSE_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.nseindia.com/",
}

RETRY_ATTEMPTS = 3
RETRY_DELAY    = 2  # seconds between retries

# ── HELPERS ───────────────────────────────────────────────────────────────────

def now_ist():
    return datetime.datetime.now(IST)

def today_ist():
    return now_ist().date()

def log(level, msg):
    """Timestamped log line: [LEVEL HH:MM:SS] msg"""
    ts = now_ist().strftime("%H:%M:%S")
    print(f"[{level:<5} {ts}] {msg}", flush=True)

# ── NSE FETCH ─────────────────────────────────────────────────────────────────

def get_nse_session():
    s = requests.Session()
    s.headers.update(NSE_HEADERS)
    home_url = "https://www.nseindia.com"
    try:
        log("INFO", f"Initialising NSE session → GET {home_url}")
        resp = s.get(home_url, timeout=15)
        log("INFO", f"Session init: HTTP {resp.status_code} ({len(resp.content)} bytes)")
        time.sleep(2)
    except requests.exceptions.Timeout:
        log("WARN", f"Session init timed out after 15 s — continuing anyway")
    except Exception as e:
        log("WARN", f"Session init error: {type(e).__name__}: {e}")
    return s

def _fetch_with_retry(session, url, timeout, label):
    """
    GET *url* up to RETRY_ATTEMPTS times.
    Returns the Response on success, raises the last exception on total failure.
    """
    last_exc = None
    for attempt in range(1, RETRY_ATTEMPTS + 1):
        try:
            log("INFO", f"[{label}] Attempt {attempt}/{RETRY_ATTEMPTS} → GET {url}")
            r = session.get(url, timeout=timeout)
            log("INFO", f"[{label}] HTTP {r.status_code} ({len(r.content)} bytes)")
            r.raise_for_status()
            return r
        except requests.exceptions.Timeout as e:
            last_exc = e
            log("WARN", f"[{label}] Attempt {attempt} timed out after {timeout} s")
        except requests.exceptions.HTTPError as e:
            last_exc = e
            log("WARN", f"[{label}] Attempt {attempt} HTTP error: {e} — body preview: {r.text[:200]!r}")
        except requests.exceptions.ConnectionError as e:
            last_exc = e
            log("WARN", f"[{label}] Attempt {attempt} connection error: {e}")
        except Exception as e:
            last_exc = e
            log("WARN", f"[{label}] Attempt {attempt} unexpected error: {type(e).__name__}: {e}")

        if attempt < RETRY_ATTEMPTS:
            log("INFO", f"[{label}] Waiting {RETRY_DELAY} s before retry...")
            time.sleep(RETRY_DELAY)

    raise last_exc

def _extract_records(data):
    """
    Recursively search a parsed JSON response for the first list of dicts
    that looks like tabular records.  Handles structures such as:
      - [{"symbol": ...}, ...]                  → top-level list
      - {"data": [...]}                          → single "data" key
      - {"data": {"bulk_deals": [...]}}          → nested dict under "data"
      - {"records": [...]}                       → "records" key
      - {"bulk_deals": [...]}                    → any key whose value is a list
    Returns the list (possibly empty) — never raises.
    """
    if isinstance(data, list):
        # Top-level list — use it directly if it contains dicts
        if data and isinstance(data[0], dict):
            return data
        return data  # return as-is even if empty; caller will log

    if not isinstance(data, dict):
        return []

    # Priority order: well-known key names first
    for key in ("data", "records", "bulk_deals", "bulkDeals", "results", "items"):
        val = data.get(key)
        if isinstance(val, list):
            if val and isinstance(val[0], dict):
                return val
            if not val:
                continue  # empty list — keep looking
        if isinstance(val, dict):
            # One level deeper (e.g. {"data": {"bulk_deals": [...]}})
            nested = _extract_records(val)
            if nested:
                return nested

    # Fallback: return the first list-of-dicts found among all keys
    for key, val in data.items():
        if isinstance(val, list) and val and isinstance(val[0], dict):
            log("INFO", f"[API] Using fallback key '{key}' for records extraction")
            return val

    # Last resort: return the dict wrapped in a list so at least one row appears
    log("WARN", "[API] Could not find a records array — returning raw dict as single row")
    return [data]


def fetch_bulk_deals(trade_date):
    log("INFO", f"Fetching NSE Bulk Deals for {trade_date.strftime('%d-%b-%Y')} ...")
    session = get_nse_session()

    # ── Try 1: JSON API ───────────────────────────────────────────────────────
    api_url = "https://www.nseindia.com/api/snapshot-capital-market-largedeal?index=bulk_deals"
    try:
        r = _fetch_with_retry(session, api_url, timeout=20, label="API")

        # Validate JSON before parsing
        content_type = r.headers.get("Content-Type", "")
        raw = r.text
        if not raw.strip():
            log("WARN", "[API] Response body is empty — skipping")
        elif "application/json" not in content_type and not raw.strip().startswith(("{", "[")):
            log("WARN", f"[API] Unexpected content-type '{content_type}' — body preview: {raw[:300]!r}")
        else:
            try:
                data = r.json()
            except ValueError as e:
                log("WARN", f"[API] JSON decode failed: {e} — body preview: {raw[:300]!r}")
                data = None

            if data is not None:
                # ── Debug: log the response structure ────────────────────────
                if isinstance(data, dict):
                    log("INFO", f"[API] Response keys: {list(data.keys())}")
                    log("INFO", f"[API] Response preview (500 chars): {str(data)[:500]!r}")
                elif isinstance(data, list):
                    log("INFO", f"[API] Response is a list with {len(data)} items")
                    log("INFO", f"[API] First item preview: {str(data[0])[:300]!r}" if data else "[API] List is empty")
                else:
                    log("INFO", f"[API] Response type: {type(data).__name__} — preview: {str(data)[:300]!r}")

                # ── Extract the records array from the response ───────────────
                records = _extract_records(data)
                log("INFO", f"[API] Extracted {len(records)} record(s) from response")

                df = pd.DataFrame(records)
                if not df.empty:
                    df.columns = [c.strip() for c in df.columns]
                    df.insert(0, "Date", trade_date.strftime("%d-%b-%Y"))
                    log("OK", f"{len(df)} records fetched via JSON API")
                    return df
                else:
                    log("WARN", "[API] JSON parsed successfully but DataFrame is empty — check response structure above")

    except Exception as e:
        log("WARN", f"[API] All {RETRY_ATTEMPTS} attempts failed: {type(e).__name__}: {e}")

    # ── Try 2: CSV archive ────────────────────────────────────────────────────
    date_str = trade_date.strftime("%d%m%Y")
    csv_url  = f"https://archives.nseindia.com/archives/equities/bhavcopy/bulk{date_str}.csv"
    try:
        r = _fetch_with_retry(session, csv_url, timeout=20, label="CSV")

        raw = r.text
        if not raw.strip():
            log("WARN", "[CSV] Response body is empty — skipping")
        else:
            try:
                df = pd.read_csv(StringIO(raw))
            except Exception as e:
                log("WARN", f"[CSV] CSV parse failed: {e} — body preview: {raw[:300]!r}")
                df = pd.DataFrame()

            if not df.empty:
                df.columns = [c.strip() for c in df.columns]
                df.insert(0, "Date", trade_date.strftime("%d-%b-%Y"))
                log("OK", f"{len(df)} records fetched via CSV archive")
                return df
            else:
                log("WARN", "[CSV] CSV parsed successfully but DataFrame is empty")

    except requests.exceptions.HTTPError as e:
        status = getattr(e.response, "status_code", None)
        if status == 404:
            log("WARN",
                f"[CSV] 404 — archive file not yet published for {trade_date.strftime('%d-%b-%Y')} "
                f"(NSE may not have uploaded it yet, or today is a holiday). "
                f"URL: {csv_url}")
        else:
            log("WARN", f"[CSV] All {RETRY_ATTEMPTS} attempts failed: HTTP {status}: {e}")
    except Exception as e:
        log("WARN", f"[CSV] All {RETRY_ATTEMPTS} attempts failed: {type(e).__name__}: {e}")

    log("WARN", "Both API and CSV sources returned no usable data")
    return None

def write_excel(df, trade_date):
    sheet_name = trade_date.strftime("%d-%b-%Y")
    wb = load_workbook(EXCEL_FILE) if EXCEL_FILE.exists() else Workbook()

    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1:
        del wb["Sheet"]

    # All Data sheet
    if "All Data" not in wb.sheetnames:
        ws_all = wb.create_sheet("All Data", 0)
        for ci, col in enumerate(df.columns, 1):
            ws_all.cell(1, ci, col)
        next_row = 2
    else:
        ws_all = wb["All Data"]
        next_row = ws_all.max_row + 1

    for ri, row in enumerate(df.itertuples(index=False), next_row):
        for ci, val in enumerate(row, 1):
            ws_all.cell(ri, ci, val)

    # Daily sheet
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws_day = wb.create_sheet(sheet_name)
    for ci, col in enumerate(df.columns, 1):
        ws_day.cell(1, ci, col)
    for ri, row in enumerate(df.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            ws_day.cell(ri, ci, val)

    # Styling
    for ws in [ws_all, ws_day]:
        hdr_fill = PatternFill("solid", fgColor="1F3864")
        hdr_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(1, c)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "A2"
        for c in range(1, ws.max_column + 1):
            col_letter = get_column_letter(c)
            max_w = max(
                len(str(ws.cell(1, c).value or "")),
                max((len(str(ws.cell(r, c).value or "")) for r in range(2, min(ws.max_row+1, 100))), default=0)
            )
            ws.column_dimensions[col_letter].width = min(max_w + 2, 35)

    wb.move_sheet("All Data", offset=-wb.sheetnames.index("All Data"))
    wb.save(EXCEL_FILE)
    log("OK", f"Excel saved → {EXCEL_FILE}")

# ── TELEGRAM ──────────────────────────────────────────────────────────────────

def tg_send(text, chat_id=None):
    target = chat_id or CHAT_ID
    try:
        r = requests.post(
            f"{TELEGRAM_API}/sendMessage",
            json={"chat_id": target, "text": text, "parse_mode": "HTML"},
            timeout=15
        )
        log("INFO", f"Message sent to {target}: HTTP {r.status_code}")
    except Exception as e:
        log("WARN", f"Message to {target} failed: {type(e).__name__}: {e}")

def tg_send_file(filepath, caption, chat_id=None):
    target = chat_id or CHAT_ID
    try:
        with open(filepath, "rb") as f:
            r = requests.post(
                f"{TELEGRAM_API}/sendDocument",
                data={"chat_id": target, "caption": caption, "parse_mode": "HTML"},
                files={"document": (filepath.name, f,
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                timeout=60
            )
        log("INFO", f"File sent to {target}: HTTP {r.status_code}")
    except Exception as e:
        log("ERROR", f"Send file to {target} failed: {type(e).__name__}: {e}")

# ── MAIN JOB ──────────────────────────────────────────────────────────────────

def run_job(triggered_by_chat_id=None):
    """
    Fetch NSE bulk deals and send the Excel file to Telegram.

    triggered_by_chat_id: if set, send progress/result messages to that chat
                          in addition to the default CHAT_ID.
    """
    today = today_ist()
    now   = now_ist().strftime("%d-%b-%Y %H:%M IST")

    # Skip weekends — but only for the scheduled run, not manual /fetch
    if triggered_by_chat_id is None and today.weekday() >= 5:
        log("SKIP", f"{today.strftime('%A')} — NSE closed, skipping scheduled run")
        return

    log("INFO", f"\n{'='*50}")
    log("INFO", f"JOB STARTED: {now}" + (" (manual /fetch)" if triggered_by_chat_id else " (scheduled)"))
    log("INFO", f"{'='*50}")

    notify_chats = list({CHAT_ID, str(triggered_by_chat_id)} if triggered_by_chat_id else {CHAT_ID})

    for cid in notify_chats:
        tg_send(
            f"⏳ <b>NSE Bulk Deals</b>\n"
            f"Fetching data for <b>{today.strftime('%d-%b-%Y')}</b>...\n"
            f"Please wait a moment 🔄",
            chat_id=cid
        )

    df = fetch_bulk_deals(today)

    if df is None or df.empty:
        for cid in notify_chats:
            tg_send(
                f"⚠️ <b>NSE Bulk Deals — {today.strftime('%d-%b-%Y')}</b>\n"
                f"No data available.\n"
                f"Both the JSON API and CSV archive returned empty results.\n"
                f"Check server logs for detailed error information.",
                chat_id=cid
            )
        return

    write_excel(df, today)

    caption = (
        f"✅ <b>NSE Bulk Deals — {today.strftime('%d-%b-%Y')}</b>\n\n"
        f"📊 Records today: <b>{len(df)}</b>\n"
        f"📋 Sheets: Today + All Data (cumulative)\n"
        f"🕗 Sent at: {now_ist().strftime('%I:%M %p IST')}\n\n"
        f"<i>Open Excel → All Data tab for full history</i>"
    )
    for cid in notify_chats:
        tg_send_file(EXCEL_FILE, caption, chat_id=cid)

    log("INFO", f"Job complete: {now_ist().strftime('%H:%M IST')}\n")

# ── /fetch COMMAND HANDLER ────────────────────────────────────────────────────

# Tracks the last Telegram update_id we processed so we don't replay old ones
_last_update_id = None

def poll_commands():
    """
    Long-poll the Telegram getUpdates endpoint and handle /fetch commands.
    Runs in a background daemon thread.
    """
    global _last_update_id
    log("INFO", "Command listener started — polling for /fetch commands")

    while True:
        try:
            params = {"timeout": 30, "allowed_updates": ["message"]}
            if _last_update_id is not None:
                params["offset"] = _last_update_id + 1

            resp = requests.get(
                f"{TELEGRAM_API}/getUpdates",
                params=params,
                timeout=40
            )
            if not resp.ok:
                log("WARN", f"getUpdates HTTP {resp.status_code} — retrying in 5 s")
                time.sleep(5)
                continue

            updates = resp.json().get("result", [])
            for update in updates:
                _last_update_id = update["update_id"]
                message = update.get("message", {})
                text    = message.get("text", "").strip()
                chat_id = str(message.get("chat", {}).get("id", ""))

                if text.startswith("/fetch"):
                    log("INFO", f"/fetch command received from chat_id={chat_id}")
                    tg_send(
                        f"🔍 <b>Manual fetch triggered</b>\n"
                        f"Starting NSE data download for "
                        f"<b>{today_ist().strftime('%d-%b-%Y')}</b>...\n"
                        f"Results will appear shortly ⏳",
                        chat_id=chat_id
                    )
                    # Run in a separate thread so the poll loop stays responsive
                    threading.Thread(
                        target=run_job,
                        kwargs={"triggered_by_chat_id": chat_id},
                        daemon=True
                    ).start()

        except requests.exceptions.Timeout:
            # Normal for long-poll — just loop again immediately
            pass
        except Exception as e:
            log("WARN", f"Command poll error: {type(e).__name__}: {e} — retrying in 5 s")
            time.sleep(5)

# ── SCHEDULER ─────────────────────────────────────────────────────────────────

# Track if job already ran today
_last_ran_date = None

def check_and_run():
    global _last_ran_date
    now   = now_ist()
    today = now.date()

    # Fire between 20:30 and 20:32 IST (2-min window)
    if now.hour == 20 and 30 <= now.minute <= 32:
        if _last_ran_date != today:
            _last_ran_date = today
            run_job()
    else:
        log("TICK", f"IST {now.strftime('%H:%M')} — waiting for 20:30...")

def main():
    log("INFO", "=" * 50)
    log("INFO", "NSE Bulk Deals — Telegram Bot")
    log("INFO", "Timezone : Asia/Kolkata (IST)")
    log("INFO", "Schedule : Every weekday at 8:30 PM IST")
    log("INFO", "Commands : /fetch — trigger immediate data download")
    log("INFO", "=" * 50)

    tg_send(
        "🤖 <b>NSE Bulk Deals Bot is LIVE!</b>\n\n"
        "✅ Running on Railway cloud server\n"
        "📅 Sends Excel every <b>weekday at 8:30 PM IST</b>\n"
        "📊 Includes today's deals + full history\n"
        "🔍 Send <b>/fetch</b> anytime to trigger an immediate download\n\n"
        "No action needed — sit back and relax! 🎉"
    )

    # Start the /fetch command listener in a background thread
    cmd_thread = threading.Thread(target=poll_commands, daemon=True)
    cmd_thread.start()

    # Schedule at 20:30 IST — Railway runs UTC, so we check IST time manually
    schedule.every(1).minutes.do(check_and_run)

    log("INFO", f"Bot running. Current IST: {now_ist().strftime('%d-%b-%Y %H:%M')}")

    while True:
        schedule.run_pending()
        time.sleep(30)

if __name__ == "__main__":
    main()
