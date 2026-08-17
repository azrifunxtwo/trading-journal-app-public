#!/usr/bin/env python3
"""
Streamlit trading journal web app for Azri's Bursa Malaysia journal (V4.2 sheet).

Reads the live Google Sheet (R2M tab) via the Sheets API, recomputes all metrics
from raw trade rows (robust against formula/date quirks), and renders a dark-mode
dashboard: stat cards (Net/Gross P&L, Volume, Charges, Win Rate), a monthly
calendar grouped by week, and an open-positions table.

No data is written back — this is a read-only viewer. The daily cron still owns
price updates in the sheet.

Run locally:  streamlit run trading_app.py
Deploy free:  push to GitHub + Streamlit Cloud (see DEPLOY.md / chat guide).
"""

import os
import sys
import datetime as dt
from pathlib import Path

import pandas as pd
import streamlit as st

# ---- reuse Hermes google-workspace auth helpers -------------------------------
_SCRIPTS = Path("C:/Users/A620M H/AppData/Local/hermes/skills/productivity/google-workspace/scripts")
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))

try:
    from google_api import build_service
    import openpyxl
except Exception as e:  # pragma: no cover
    st.error(f"Could not import google auth helper: {e}")
    st.stop()

# On Streamlit Cloud, credentials come from st.secrets (not the local Hermes home).
# If secrets are present, materialize them to the paths build_service expects.
def _materialize_secrets():
    try:
        import json, tempfile
        tok = st.secrets.get("google_token")
        sec = st.secrets.get("google_client_secret")
        if tok and sec:
            d = tempfile.gettempdir()
            tp = Path(d) / "google_token.json"
            sp = Path(d) / "google_client_secret.json"
            tp.write_text(json.dumps(dict(tok)), encoding="utf-8")
            sp.write_text(json.dumps(dict(sec)), encoding="utf-8")
            # point the helper at these
            import os
            os.environ["GOOGLE_WORKSPACE_CLI_CREDENTIALS_FILE"] = str(tp)
            os.environ["HERMES_GOOGLE_TOKEN"] = str(tp)
            os.environ["HERMES_GOOGLE_CLIENT_SECRET"] = str(sp)
            # monkeypatch the helper's paths
            import google_api as _ga
            _ga.TOKEN_PATH = tp
            _ga.CLIENT_SECRET_PATH = sp
    except Exception:
        pass  # local run: ignore, falls back to Hermes home

_materialize_secrets()

SHEET_ID = "1hIp6FNNBXqoG811mc_M-YtYEPptK9s-y"
TAB = "R2M"
TRADER_FIRST, TRADER_LAST = 10, 309   # trade rows in the sheet

# Column indices (1-based, matching the V4.2 sheet)
COL = {
    "no": 1, "stock": 2, "broker": 3, "buy_date": 4, "buy_price": 5, "qty": 6,
    "sell_date": 14, "sell_price": 15, "sell_qty": 16,
    "current": 29, "days_hold": 28,
}

# ---- fee model (mirrors V4.2 settings) ----------------------------------------
def _broker_fee(sub, broker):
    if broker == "M+":
        return max(0.001 * sub, 8.0)
    return 0.0  # MOOMOO promo 0%

def _clearing(sub):
    return 0.0003 * sub

def _stamp(sub):
    return (sub + 999) // 1000 * 1.0  # RM1 per RM1,000, rounded up

def _platform(broker):
    return 3.0 if broker == "MOOMOO" else 0.0  # per order

def total_cost(buy_price, qty, broker):
    sub = buy_price * qty * 100
    return sub + _broker_fee(sub, broker) + _clearing(sub) + _stamp(sub) + _platform(broker)

def total_sell(sell_price, sell_qty, broker):
    ssub = sell_price * sell_qty * 100
    return ssub - _broker_fee(ssub, broker) - _clearing(ssub) - _stamp(ssub) - _platform(broker)

# simple in-memory cache (works in bare mode too)
_cache = {"ts": 0.0, "df": None}

def load_rows():
    """Download the .xlsx via Drive API, parse raw rows, recompute metrics."""
    import time
    now = time.time()
    if _cache["df"] is not None and now - _cache["ts"] < 300:
        return _cache["df"]
    drive = build_service("drive", "v3")
    import io
    fh = io.BytesIO()
    dl = __import__("googleapiclient.http", fromlist=["MediaIoBaseDownload"]).MediaIoBaseDownload(
        fh, drive.files().get_media(fileId=SHEET_ID))
    done = False
    while not done:
        try:
            _, done = dl.next_chunk()
        except StopIteration:
            break
    wb = openpyxl.load_workbook(io.BytesIO(fh.getvalue()), data_only=True)
    ws = wb[TAB]
    recs = []
    for r in range(TRADER_FIRST, TRADER_LAST + 1):
        stock = ws.cell(row=r, column=COL["stock"]).value
        if not stock:
            continue
        def num(c):
            v = ws.cell(row=r, column=c).value
            try:
                return float(v)
            except (TypeError, ValueError):
                return 0.0
        def dparse(c):
            v = ws.cell(row=r, column=c).value
            if not v:
                return None
            if isinstance(v, (dt.date, dt.datetime)):
                return dt.date(v.year, v.month, v.day) if isinstance(v, dt.datetime) else v
            s = str(v)
            for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
                try:
                    return dt.datetime.strptime(s, fmt).date()
                except ValueError:
                    continue
            return None
        broker = str(ws.cell(row=r, column=COL["broker"]).value or "").strip()
        bp = num(COL["buy_price"]); qty = num(COL["qty"])
        sp = num(COL["sell_price"]); sq = num(COL["sell_qty"])
        cur = ws.cell(row=r, column=COL["current"]).value
        cur = num(COL["current"]) if cur not in (None, "") else None
        tcost = total_cost(bp, qty, broker)
        sell_date = dparse(COL["sell_date"])
        closed = sell_date is not None
        rec = {
            "stock": str(stock).strip(), "broker": broker,
            "buy_date": dparse(COL["buy_date"]), "buy_price": bp, "qty": qty,
            "tcost": tcost, "sell_date": sell_date, "sell_price": sp, "sell_qty": sq,
            "current": cur, "days_hold": num(COL["days_hold"]),
            "buy_sub": bp * qty * 100, "sell_sub": sp * sq * 100,
        }
        if closed:
            tsell = total_sell(sp, sq, broker)
            rec["tsell"] = tsell
            rec["realized"] = tsell - tcost
            rec["buy_charges"] = tcost - rec["buy_sub"]
            rec["sell_charges"] = rec["sell_sub"] - tsell
        else:
            rec["tsell"] = 0.0
            rec["realized"] = 0.0
            rec["buy_charges"] = 0.0
            rec["sell_charges"] = 0.0
        if (not closed) and cur:
            rec["unrealized"] = cur * qty * 100 - tcost
        else:
            rec["unrealized"] = 0.0
        rec["lots"] = qty / 10.0
        rec["closed"] = closed
        recs.append(rec)
    df = pd.DataFrame(recs)
    _cache["df"] = df
    _cache["ts"] = now
    return df


def compute_metrics(df):
    closed = df[df["closed"]]
    openp = df[~df["closed"]]
    realized = closed["realized"].sum()
    unrealized = openp["unrealized"].sum()
    # Gross P&L = sum of (sell_subtotal - buy_subtotal), i.e. before fees
    gross = (closed["sell_sub"] - closed["buy_sub"]).sum()
    # Total charges = all brokerage + tax across closed trades
    total_charges = (closed["buy_charges"].fillna(0) + closed["sell_charges"].fillna(0)).sum()
    wins = closed[closed["realized"] > 0]
    losses = closed[closed["realized"] < 0]
    win_rate = (len(wins) / len(closed) * 100) if len(closed) else 0.0
    total_lots = df["lots"].sum()
    return {
        "net_pl": realized + unrealized,
        "realized": realized,
        "unrealized": unrealized,
        "gross_pl": gross,
        "total_lots": total_lots,
        "closed_trades": len(closed),
        "open_positions": len(openp),
        "total_charges": total_charges,
        "win_rate": win_rate,
        "wins": len(wins),
        "losses": len(losses),
    }


# ---------------- UI -----------------------------------------------------------
def main():
    st.set_page_config(page_title="Trading Journal — R2M", layout="wide",
                       initial_sidebar_state="collapsed")
    # Dark theme via CSS
    st.markdown("""
    <style>
    body, .stApp { background:#0b0f17; color:#e6edf3; }
    .stApp { font-family: 'Inter', system-ui, sans-serif; }
    .card { background:#111826; border:1px solid #1f2a3a; border-radius:14px; padding:14px 18px; }
    .card .label { color:#8b98a9; font-size:12px; letter-spacing:.04em; }
    .card .big { font-size:26px; font-weight:700; }
    .pos { color:#22c55e; }
    .neg { color:#ef4444; }
    .neu { color:#3b82f6; }
    .wk { background:#0e1626; border:1px solid #1f2a3a; border-radius:10px; padding:8px; }
    .wk-head { font-size:12px; color:#8b98a9; }
    .day { border-radius:8px; padding:6px 4px; text-align:center; font-size:12px; margin:2px 0; }
    .day-gain { background:#0f2a18; color:#22c55e; }
    .day-loss { background:#2a1212; color:#ef4444; }
    .nav { font-size:13px; color:#8b98a9; }
    </style>
    """, unsafe_allow_html=True)

    st.markdown("# 📈 Trading Journal — R2M Account")
    try:
        df = load_rows()
    except Exception as e:
        st.error(f"Failed to load sheet: {e}")
        return

    if df.empty:
        st.warning("No trade rows found.")
        return

    m = compute_metrics(df)
    st.caption(f"Live from Google Sheet · {len(df)} trades · updated {dt.datetime.now():%d %b %Y %H:%M}")

    # ---- stat cards ----
    c1, c2, c3, c4 = st.columns(4)
    def card(col, label, value, cls, sub=""):
        col.markdown(f'<div class="card"><div class="label">{label}</div>'
                     f'<div class="big {cls}">{value}</div>'
                     f'<div class="label">{sub}</div></div>', unsafe_allow_html=True)
    card(c1, "NET P&L", f"{'+' if m['net_pl']>=0 else '−'}RM {abs(m['net_pl']):,.2f}",
         "pos" if m['net_pl']>=0 else "neg", f"GROSS {'+' if m['gross_pl']>=0 else '−'}RM {abs(m['gross_pl']):,.0f}")
    card(c2, "TOTAL VOLUME", f"{m['total_lots']:,.0f} lots", "neu",
         f"TRADES {m['closed_trades']} closed")
    card(c3, "TOTAL CHARGES", f"RM {m['total_charges']:,.2f}", "neg",
         "BROKERAGE & TAX")
    card(c4, "WIN RATE", f"{m['win_rate']:.1f}%", "neu",
         f"RATIO {m['wins']}W · {m['losses']}L")

    st.markdown("---")
    # ---- calendar by month (default current month of data) ----
    st.markdown("### 📅 Journal Calendar")
    closed = df[df["closed"]].copy()
    # coerce to datetime (object column from mixed parse)
    closed["sell_date"] = pd.to_datetime(closed["sell_date"], errors="coerce")
    if not closed.empty and closed["sell_date"].notna().any():
        closed["month"] = closed["sell_date"].dt.strftime("%Y-%m")
        months = sorted(closed["month"].dropna().unique())
        sel = st.selectbox("Month", months, index=len(months) - 1)
        sub = closed[closed["month"] == sel].copy()
        sub["week"] = sub["sell_date"].dt.isocalendar().week
        weeks = {}
        for _, r in sub.iterrows():
            weeks.setdefault(int(r["week"]), []).append(r)
        for wk in sorted(weeks):
            rows = weeks[wk]
            net = sum(x["realized"] for x in rows)
            cls = "pos" if net >= 0 else "neg"
            st.markdown(f'<div class="wk"><div class="wk-head">WEEK {wk} · {len(rows)} trds · '
                       f'<span class="{cls}">NET {net:+,.2f}</span></div>', unsafe_allow_html=True)
            cols = st.columns(5)
            for i, r in enumerate(rows):
                d = r["sell_date"]
                c = cols[i % 5]
                dcls = "day-gain" if r["realized"] >= 0 else "day-loss"
                c.markdown(f'<div class="day {dcls}"><b>{d.day}</b><br>'
                           f'{r["realized"]:+,}</div>', unsafe_allow_html=True)
            st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("---")
    # ---- open positions ----
    st.markdown("### 🔓 Open Positions")
    openp = df[~df["closed"]][["stock", "broker", "buy_date", "buy_price", "qty", "current", "unrealized", "days_hold"]]
    if not openp.empty:
        openp = openp.copy()
        openp["shares"] = (openp["qty"] * 100).astype(int)
        openp["buy_date"] = pd.to_datetime(openp["buy_date"], errors="coerce").dt.strftime("%Y-%m-%d")
        openp = openp.rename(columns={
            "stock": "Stock", "broker": "Broker", "buy_date": "Buy Date",
            "buy_price": "Buy", "shares": "Shares", "current": "Current",
            "unrealized": "Unrealized (RM)", "days_hold": "Days Hold"})
        st.dataframe(openp, width="stretch", hide_index=True)
    else:
        st.caption("No open positions.")

    # ---- closed trades table ----
    with st.expander("Closed trades"):
        cl = closed[["stock", "broker", "buy_date", "sell_date", "buy_price", "sell_price", "realized"]].copy()
        cl["buy_date"] = pd.to_datetime(cl["buy_date"], errors="coerce").dt.strftime("%Y-%m-%d")
        cl["sell_date"] = pd.to_datetime(cl["sell_date"], errors="coerce").dt.strftime("%Y-%m-%d")
        st.dataframe(cl, width="stretch", hide_index=True)


if __name__ == "__main__":
    main()
