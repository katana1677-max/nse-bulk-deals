# NSE Bulk Deals — Telegram Bot on Railway

Sends NSE Bulk Deals Excel file to Telegram every weekday at **8:30 PM IST**.
Hosted free on Railway.app — no PC needed, runs 24/7 in the cloud.

---

## Deploy Steps (5 minutes)

### 1. Go to Railway
Open https://railway.app on your phone/PC and click **"Start a New Project"**

### 2. Sign up
Sign up with your **GitHub account** (free)

### 3. Upload files
- Click **"Deploy from GitHub repo"**
- If you don't have GitHub: click **"Empty project"** → **"Add a service"** → **"GitHub repo"**
- OR use the simple drag & drop method below ↓

### Easiest Method — GitHub Upload
1. Go to https://github.com/new → create repo named `nse-bulk-deals`
2. Upload all 5 files from this folder
3. In Railway → New Project → Deploy from GitHub → select `nse-bulk-deals`
4. Done! Railway auto-deploys.

---

## Files in this folder
| File | Purpose |
|------|---------|
| `main.py` | The bot script |
| `requirements.txt` | Python packages |
| `Procfile` | Tells Railway how to run |
| `runtime.txt` | Python version |
| `railway.json` | Railway config |

---

## Environment Variables (already set inside code)
Your bot token and chat ID are pre-configured in main.py.
No extra setup needed.

---

## What happens after deploy
1. Railway installs packages automatically
2. Bot starts and sends you a Telegram message:
   **"🤖 NSE Bulk Deals Bot is LIVE!"**
3. Every weekday at 8:30 PM IST → Excel file sent to your Telegram
4. Each day's data is added to the same Excel (All Data sheet)

---

## Free Tier Limits
Railway gives **$5 free credits/month**.
This bot uses ~$0.50–1.00/month → effectively free for 5+ months.
After that, add a card (charged only pennies) or redeploy fresh project.
