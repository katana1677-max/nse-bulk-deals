"""
NSE Bulk Deals — Telegram Bot for Railway.app
Sends NSE Bulk Deals Excel file to Telegram every weekday at 8:30 PM IST.
"""

import os, sys, time, datetime, requests, schedule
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

# ── HELPERS ───────────────────────────────────────────────────────────────────

def now_ist():
    return datetime.datetime.now(IST)

def today_ist():
    return now_ist().date()

# ── NSE FETCH ─────────────────────────────────────────────────────────────────

def get_nse_session():
    s = requests.Session()
    s.headers.update(NSE_HEADERS)
    try:
        s.get("https://www.nseindia.com", timeout=15)
        time.sleep(2)
    except Exception as e:
        print(f"[WARN] Session init: {e}")
    return s

def fetch_bulk_deals(trade_date):
    print(f"[INFO] Fetching NSE Bulk Deals for {trade_date.strftime('%d-%b-%Y')} ...")
    session = get_nse_session()

    # Try 1: JSON API
    try:
        url = "https://www.nseindia.com/api/snapshot-capital-market-largedeal?index=bulk_deals"
        r = session.get(url, timeout=20)
        r.raise_for_status()
        data = r.json()
        df = pd.DataFrame(data if isinstance(data, list) else data.get("data", []))
        if not df.empty:
            df.columns = [c.strip() for c in df.columns]
            df.insert(0, "Date", trade_date.strftime("%d-%b-%Y"))
            print(f"[OK]   {len(df)} records via API")
            return df
    except Exception as e:
        print(f"[WARN] API failed: {e}")

    # Try 2: CSV archive
    try:
        date_str = trade_date.strftime("%d%m%Y")
        csv_url = f"https://archives.nseindia.com/archives/equities/bhavcopy/bulk{date_str}.csv"
        r = session.get(csv_url, timeout=20)
        r.raise_for_status()
        df = pd.read_csv(StringIO(r.text))
        df.columns = [c.strip() for c in df.columns]
        df.insert(0, "Date", trade_date.strftime("%d-%b-%Y"))
        print(f"[OK]   {len(df)} records via CSV")
        return df
    except Exception as e:
        print(f"[WARN] CSV failed: {e}")

    return None

# ── EXCEL ─────────────────────────────────────────────────────────────────────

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
    print(f"[OK]   Excel saved → {EXCEL_FILE}")

# ── TELEGRAM ──────────────────────────────────────────────────────────────────

def tg_send(text):
    try:
        r = requests.post(
            f"{TELEGRAM_API}/sendMessage",
            json={"chat_id": CHAT_ID, "text": text, "parse_mode": "HTML"},
            timeout=15
        )
        print(f"[TG]   Message sent: {r.status_code}")
    except Exception as e:
        print(f"[WARN] Message failed: {e}")

def tg_send_file(filepath, caption):
    try:
        with open(filepath, "rb") as f:
            r = requests.post(
                f"{TELEGRAM_API}/sendDocument",
                data={"chat_id": CHAT_ID, "caption": caption, "parse_mode": "HTML"},
                files={"document": (filepath.name, f,
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                timeout=60
            )
        print(f"[TG]   File sent: {r.status_code}")
    except Exception as e:
        print(f"[ERROR] Send file failed: {e}")

# ── MAIN JOB ──────────────────────────────────────────────────────────────────

def run_job():
    today = today_ist()
    now   = now_ist().strftime("%d-%b-%Y %H:%M IST")

    # Skip weekends
    if today.weekday() >= 5:
        print(f"[SKIP] {today.strftime('%A')} — NSE closed.")
        return

    print(f"\n{'='*50}")
    print(f"  JOB STARTED: {now}")
    print(f"{'='*50}")

    tg_send(
        f"⏳ <b>NSE Bulk Deals</b>\n"
        f"Fetching data for <b>{today.strftime('%d-%b-%Y')}</b>...\n"
        f"Please wait a moment 🔄"
    )

    df = fetch_bulk_deals(today)

    if df is None or df.empty:
        tg_send(
            f"⚠️ <b>NSE Bulk Deals — {today.strftime('%d-%b-%Y')}</b>\n"
            f"No data available today.\n"
            f"Market may be a holiday or data not yet published."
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
    tg_send_file(EXCEL_FILE, caption)
    print(f"[DONE] Job complete: {now_ist().strftime('%H:%M IST')}\n")

# ── SCHEDULER ─────────────────────────────────────────────────────────────────

def main():
    print("=" * 50)
    print("  NSE Bulk Deals — Telegram Bot")
    print("  Timezone : Asia/Kolkata (IST)")
    print("  Schedule : Every weekday at 8:30 PM IST")
    print("=" * 50)

    tg_send(
        "🤖 <b>NSE Bulk Deals Bot is LIVE!</b>\n\n"
        "✅ Running on Railway cloud server\n"
        "📅 Sends Excel every <b>weekday at 8:30 PM IST</b>\n"
        "📊 Includes today's deals + full history\n\n"
        "No action needed — sit back and relax! 🎉"
    )

    # Schedule at 20:30 IST — Railway runs UTC, so we check IST time manually
    schedule.every(1).minutes.do(check_and_run)

    print(f"[INFO] Bot running. Current IST: {now_ist().strftime('%d-%b-%Y %H:%M')}")

    while True:
        schedule.run_pending()
        time.sleep(30)

# Track if job already ran today
_last_ran_date = None

def check_and_run():
    global _last_ran_date
    now = now_ist()
    today = now.date()

    # Fire between 20:30 and 20:32 IST (2-min window)
    if now.hour == 20 and 30 <= now.minute <= 32:
        if _last_ran_date != today:
            _last_ran_date = today
            run_job()
    else:
        print(f"[TICK] IST: {now.strftime('%H:%M')} — waiting for 20:30...")

if __name__ == "__main__":
    main()
