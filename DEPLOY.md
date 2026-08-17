# Trading Journal Web App — Deploy Guide

A dark-mode Streamlit dashboard that reads your live **Trading Journal V4.2** Google Sheet
(R2M tab) and shows: Net/Gross P&L, Total Volume (lots), Total Charges, Win Rate, a
per-week calendar, and open positions. Works on phone + desktop (responsive browser).

## Files
- `trading_app.py`  — the app
- `requirements.txt` — Python deps
- `update_prices.py` — daily cron that fills CURRENT PRICE (already scheduled)

## Run locally (laptop)
```bash
cd "D:/MyStuff/Hermes/Trading Journal Project"
uv pip install -r requirements.txt
streamlit run trading_app.py
# opens http://localhost:8501
```
Auth uses your existing Hermes Google token (`google_token.json` in Hermes home). No extra setup.

## Deploy free on Streamlit Cloud (phone + desktop, any browser)
1. Push this folder to a **private** GitHub repo.
2. Go to https://share.streamlit.io → "New app" → connect the repo.
   - Main file: `trading_app.py`
3. Add **Secrets** (app settings → Secrets) with your two credential files.
   Copy the JSON of each file and paste under keys `google_token` and `google_client_secret`:
   ```toml
   [google_token]
   type = "authorized_user"
   client_id = "..."
   client_secret = "..."
   refresh_token = "..."

   [google_client_secret]
   installed = { client_id = "...", project_id = "...", auth_uri = "...", token_uri = "...", client_secret = "...", redirect_uris = ["urn:ietf:wg:oauth:2.0:oob","http://localhost"] }
   ```
   (Get these from `C:/Users/A620M H/AppData/Local/hermes/google_token.json` and `google_client_secret.json`.)
4. Deploy. The app reads secrets, materializes them, and reads your sheet live.
5. Share the URL — opens in any phone/desktop browser.

## How data flows
- `trading_app.py` downloads the .xlsx via Drive API, recomputes P/L/fees from raw rows
  (mirrors V4.2's fee model), and renders the dashboard. Read-only.
- The daily cron (`update_prices.py`, 6:15pm) keeps CURRENT PRICE fresh so Unrealized P/L
  is accurate. The web app picks it up automatically (5-min cache).

## Notes
- The Google Sheet must stay at file ID `1hIp6FNNBXqoG811mc_M-YtYEPptK9s-y` (R2M tab).
- MOOMOO promo 0% commission until 2027-01-30; after that, edit `_broker_fee` in the app
  (and the sheet settings) to 0.03%.
- Credentials: never commit real token/secret to a PUBLIC repo. Use a private repo or secrets.
