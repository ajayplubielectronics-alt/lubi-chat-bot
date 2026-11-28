# Lubi Electronics — Dify Log Analyzer & Google Sheet Auto-Sync

Free, self-hosted **FastAPI + HTML Dashboard** ready to deploy on **Render.com (Free Tier)**.

## Features
- **Live Dify Console API Sync**: Fetches all conversations across all pages and reads full user queries + bot answers.
- **5-Minute Auto-Sync (`APScheduler`)**: Automatically syncs new Dify logs every 5 minutes in the background.
- **Google Sheets Auto-Update (`gspread`)**: Automatically updates 4 tabs (`All Together`, `1. Products Related`, `2. Information Chats`, `3. Other Jaruri & Issues`) with color highlights.
- **1-Click Highlighted Excel (`.xlsx`) Export**: Downloads a formatted Excel file anytime.

## Deploy Free on Render.com
1. Create a free repository on GitHub (e.g. `lubi-dify-analyzer`) and upload all files from this ZIP.
2. Go to [Render.com](https://render.com) -> **New +** -> **Web Service** -> Connect your GitHub repo.
3. Settings:
   - **Runtime**: `Python 3`
   - **Build Command**: `pip install -r requirements.txt`
   - **Start Command**: `uvicorn main:app --host 0.0.0.0 --port $PORT`
   - **Instance Type**: `Free`
4. Click **Create Web Service**. Once live, open your `https://....onrender.com` URL, click **Dify Login & Sheet Settings**, enter your Dify Admin Email/Password + Google Sheet URL + Service Account JSON, and click **Sync Now**!
5. *(Optional)* Add your Render URL `/api/health` to [UptimeRobot](https://uptimerobot.com) (free 5-minute monitor) so the free Render server never sleeps.
