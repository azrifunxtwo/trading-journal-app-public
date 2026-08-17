#!/usr/bin/env python3
"""
Streamlit trading journal web app for Azri's Bursa Malaysia journal (V4.2 sheet).

INTERACTIVE journal: reads + WRITES the live Google Sheet (R2M tab) via the Drive
API. Recomputes all metrics from raw trade rows (robust against formula/date quirks)
and renders a dark-mode dashboard: stat cards, weekly calendar, open positions, an
Add Trade / Close Trade form, and an Analytics page (equity curve, profit factor,
avg hold, win rate by broker/stock/month, best/worst).

Read-only viewing is safe; writes append/update rows in the sheet using the same
column layout as V4.2, so Hermes/Telegram (add_trade.py) and this app stay in sync.

Run locally:  streamlit run trading_app.py
Deploy free:  push to GitHub + Streamlit Cloud.
"""

import datetime as dt
from pathlib import Path

import pandas as pd
import streamlit as st

# ---- self-contained Google auth (works on Streamlit Cloud + local) ----------
import json
import io
import openpyxl
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build as gs_build
from googleapiclient.http import MediaIoBaseDownload

def _build_credentials():
    """Build OAuth credentials from st.secrets (Cloud) or local token file (laptop)."""
    tok = None
    try:
        tok = dict(st.secrets["google_token"])
    except Exception:
        local = Path("C:/Users/A620M H/AppData/Local/hermes/google_token.json")
        if local.exists():
            tok = json.loads(local.read_text(encoding="utf-8"))
    if not tok:
        st.error("Google credentials not found. Set [google_token] in Streamlit Secrets "
                 "or keep the local Hermes token file.")
        st.stop()
    return Credentials(
        token=tok.get("token"),
        refresh_token=tok.get("refresh_token"),
        token_uri=tok.get("token_uri", "https://oauth2.googleapis.com/token"),
        client_id=tok.get("client_id"),
        client_secret=tok.get("client_secret"),
        scopes=tok.get("scopes") or ["https://www.googleapis.com/auth/drive",
                                      "https://www.googleapis.com/auth/spreadsheets"],
    )

def build_services():
    creds = _build_credentials()
    drive = gs_build("drive", "v3", credentials=creds)
    return drive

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
_cache = {"ts": 0.0, "wb": None, "df": None}

def _download_wb():
    drive = build_services()
    fh = io.BytesIO()
    dl = MediaIoBaseDownload(fh, drive.files().get_media(fileId=SHEET_ID))
    done = False
    while not done:
        try:
            _, done = dl.next_chunk()
        except StopIteration:
            break
    return openpyxl.load_workbook(io.BytesIO(fh.getvalue()))

def load_rows():
    """Download the .xlsx via Drive API, parse raw rows, recompute metrics."""
    now = dt.datetime.now().timestamp()
    if _cache["df"] is not None and now - _cache["ts"] < 120:
        return _cache["df"]
    wb = _download_wb()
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
            "row": r,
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

def _reupload(wb):
    drive = build_services()
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    from googleapiclient.http import MediaIoBaseUpload
    media = MediaIoBaseUpload(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    drive.files().update(fileId=SHEET_ID, media=media).execute()
    _cache["df"] = None  # force reload

def add_trade(stock, broker, buy_date, buy_price, qty, buy_reason=""):
    """Append a new BUY row. Leaves sell side blank => open position."""
    wb = _download_wb()
    ws = wb[TAB]
    # find first empty stock row
    r = None
    for rr in range(TRADER_FIRST, TRADER_LAST + 1):
        if not ws.cell(row=rr, column=COL["stock"]).value:
            r = rr
            break
    if r is None:
        st.error("No empty rows — sheet full.")
        return False
    ws.cell(row=r, column=COL["stock"], value=stock.upper())
    ws.cell(row=r, column=COL["broker"], value=broker)
    ws.cell(row=r, column=COL["buy_date"], value=buy_date.isoformat())
    ws.cell(row=r, column=COL["buy_price"], value=buy_price)
    ws.cell(row=r, column=COL["qty"], value=qty)
    # prefill sell = buy (so P/L/ROI not blank per V4.2 convention) but leave SELL DATE empty => OPEN
    ws.cell(row=r, column=COL["sell_price"], value=buy_price)
    ws.cell(row=r, column=COL["sell_qty"], value=qty)
    if buy_reason:
        ws.cell(row=r, column=26, value=buy_reason)  # Z = BUY REASON
    _reupload(wb)
    return True

def close_trade(row, sell_date, sell_price, sell_qty, sell_reason=""):
    """Fill sell side of an existing open row."""
    wb = _download_wb()
    ws = wb[TAB]
    ws.cell(row=row, column=COL["sell_date"], value=sell_date.isoformat())
    ws.cell(row=row, column=COL["sell_price"], value=sell_price)
    ws.cell(row=row, column=COL["sell_qty"], value=sell_qty)
    if sell_reason:
        ws.cell(row=row, column=27, value=sell_reason)  # AA = SELL REASON
    _reupload(wb)
    return True

def compute_metrics(df):
    closed = df[df["closed"]]
    openp = df[~df["closed"]]
    realized = closed["realized"].sum()
    unrealized = openp["unrealized"].sum()
    gross = (closed["sell_sub"] - closed["buy_sub"]).sum()
    total_charges = (closed["buy_charges"].fillna(0) + closed["sell_charges"].fillna(0)).sum()
    wins = closed[closed["realized"] > 0]
    losses = closed[closed["realized"] < 0]
    win_rate = (len(wins) / len(closed) * 100) if len(closed) else 0.0
    total_lots = df["lots"].sum()
    # profit factor
    gross_win = wins["realized"].sum()
    gross_loss = -losses["realized"].sum()
    pf = (gross_win / gross_loss) if gross_loss > 0 else (float("inf") if gross_win > 0 else 0.0)
    avg_hold = closed["days_hold"].mean() if len(closed) else 0.0
    # recompute avg hold from real dates (DAYS HOLD column may be a live formula w/ no cache)
    try:
        bd = pd.to_datetime(closed["buy_date"], errors="coerce")
        sd = pd.to_datetime(closed["sell_date"], errors="coerce")
        hold_days = (sd - bd).dt.days
        if hold_days.notna().any():
            avg_hold = hold_days.dropna().mean()
    except Exception:
        pass
    best = closed["realized"].max() if len(closed) else 0.0
    worst = closed["realized"].min() if len(closed) else 0.0
    return {
        "net_pl": realized + unrealized, "realized": realized, "unrealized": unrealized,
        "gross_pl": gross, "total_lots": total_lots, "closed_trades": len(closed),
        "open_positions": len(openp), "total_charges": total_charges, "win_rate": win_rate,
        "wins": len(wins), "losses": len(losses), "profit_factor": pf, "avg_hold": avg_hold,
        "best": best, "worst": worst,
    }

def equity_curve(df):
    """Cumulative realized P/L over time (by sell date)."""
    cl = df[df["closed"]].copy()
    cl["sell_date"] = pd.to_datetime(cl["sell_date"], errors="coerce")
    cl = cl.dropna(subset=["sell_date"]).sort_values("sell_date")
    cl["cum"] = cl["realized"].cumsum()
    return cl[["sell_date", "cum", "realized", "stock"]]

# ---------------- UI -----------------------------------------------------------
def _css():
    st.markdown("""
    <style>
    body, .stApp { background:#0b0f17; color:#e6edf3; }
    .stApp { font-family: 'Inter', system-ui, sans-serif; }
    .card { background:#111826; border:1px solid #1f2a3a; border-radius:14px; padding:14px 18px; }
    .card .label { color:#8b98a9; font-size:12px; letter-spacing:.04em; }
    .card .big { font-size:26px; font-weight:700; }
    .pos { color:#22c55e; } .neg { color:#ef4444; } .neu { color:#3b82f6; }
    .wk { background:#0e1626; border:1px solid #1f2a3a; border-radius:10px; padding:8px; }
    .wk-head { font-size:12px; color:#8b98a9; }
    .day { border-radius:8px; padding:6px 4px; text-align:center; font-size:12px; margin:2px 0; }
    .day-gain { background:#0f2a18; color:#22c55e; }
    .day-loss { background:#2a1212; color:#ef4444; }
    </style>
    """, unsafe_allow_html=True)

def show_dashboard(df, m):
    c1, c2, c3, c4 = st.columns(4)
    def card(col, label, value, cls, sub=""):
        col.markdown(f'<div class="card"><div class="label">{label}</div>'
                     f'<div class="big {cls}">{value}</div>'
                     f'<div class="label">{sub}</div></div>', unsafe_allow_html=True)
    card(c1, "NET P&L", f"{'+' if m['net_pl']>=0 else '−'}RM {abs(m['net_pl']):,.2f}",
         "pos" if m['net_pl']>=0 else "neg", f"GROSS {'+' if m['gross_pl']>=0 else '−'}RM {abs(m['gross_pl']):,.0f}")
    card(c2, "TOTAL VOLUME", f"{m['total_lots']:,.0f} lots", "neu", f"TRADES {m['closed_trades']} closed")
    card(c3, "TOTAL CHARGES", f"RM {m['total_charges']:,.2f}", "neg", "BROKERAGE & TAX")
    card(c4, "WIN RATE", f"{m['win_rate']:.1f}%", "neu", f"RATIO {m['wins']}W · {m['losses']}L")

    c5, c6, c7, c8 = st.columns(4)
    pf = "∞" if m['profit_factor'] == float("inf") else f"{m['profit_factor']:.2f}"
    card(c5, "PROFIT FACTOR", pf, "neu", "gross win / gross loss")
    card(c6, "AVG HOLD", f"{m['avg_hold']:.1f} d", "neu", "closed trades")
    card(c7, "BEST TRADE", f"+RM {m['best']:,.0f}", "pos", "realized")
    card(c8, "WORST TRADE", f"−RM {abs(m['worst']):,.0f}", "neg", "realized")

    st.markdown("---")
    st.markdown("### 📅 Journal Calendar")
    closed = df[df["closed"]].copy()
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

    with st.expander("Closed trades"):
        cl = closed[["stock", "broker", "buy_date", "sell_date", "buy_price", "sell_price", "realized"]].copy()
        cl["buy_date"] = pd.to_datetime(cl["buy_date"], errors="coerce").dt.strftime("%Y-%m-%d")
        cl["sell_date"] = pd.to_datetime(cl["sell_date"], errors="coerce").dt.strftime("%Y-%m-%d")
        st.dataframe(cl, width="stretch", hide_index=True)

def show_add_trade(df):
    st.markdown("### ➕ Add Trade (Buy)")
    with st.form("add_trade"):
        c1, c2, c3 = st.columns(3)
        stock = c1.text_input("Stock code", placeholder="e.g. OGX").upper().strip()
        broker = c2.selectbox("Broker", ["M+", "MOOMOO"])
        buy_date = c3.date_input("Buy date", dt.date.today())
        c4, c5, c6 = st.columns(3)
        buy_price = c4.number_input("Buy price (RM)", min_value=0.001, step=0.001, format="%.3f")
        qty = c5.number_input("QTY (×100 shares)", min_value=1, step=1, help="Write number directly; ×100 = shares (e.g. 10 = 1,000 shares)")
        buy_reason = c6.text_input("Buy reason (optional)")
        if st.form_submit_button("Add Trade"):
            if not stock:
                st.error("Stock code required.")
            else:
                if add_trade(stock, broker, buy_date, buy_price, qty, buy_reason):
                    st.success(f"Added {stock} ({broker}) — open position. Refresh to see it.")
                    st.rerun()
    st.markdown("---")
    st.markdown("### ✏️ Close Trade (Sell)")
    openp = df[~df["closed"]]
    if openp.empty:
        st.caption("No open positions to close.")
        return
    opts = {f"{r.stock} ({r.broker}) · bought {r.buy_price}": r for _, r in openp.iterrows()}
    pick = st.selectbox("Select open position", list(opts.keys()))
    sel = opts[pick]
    with st.form("close_trade"):
        c1, c2, c3 = st.columns(3)
        sell_date = c1.date_input("Sell date", dt.date.today())
        sell_price = c2.number_input("Sell price (RM)", min_value=0.001, step=0.001, format="%.3f", value=sel.buy_price)
        sell_qty = c3.number_input("Sell QTY", min_value=1, step=1, value=int(sel.qty))
        sell_reason = st.text_input("Sell reason (optional)")
        if st.form_submit_button("Close Trade"):
            if close_trade(int(sel.row), sell_date, sell_price, sell_qty, sell_reason):
                st.success(f"Closed {sel.stock}. Refresh to see updated stats.")
                st.rerun()

def show_analytics(df, m):
    st.markdown("### 📊 Analytics & Reflection")
    ec = equity_curve(df)
    if not ec.empty:
        st.markdown("**Equity curve (cumulative realized P&L)**")
        st.line_chart(ec.set_index("sell_date")["cum"])
    # by broker
    st.markdown("**By broker**")
    br = df[df["closed"]].groupby("broker")["realized"].agg(["sum", "count"])
    br["win%"] = (df[df["closed"]].assign(w=df[df["closed"]]["realized"]>0).groupby("broker")["w"].mean()*100).round(1)
    st.dataframe(br, width="stretch")
    # by stock
    st.markdown("**By stock (top 10 by |P/L|)**")
    stk = df[df["closed"]].groupby("stock")["realized"].agg(["sum", "count"]).sort_values("sum")
    st.dataframe(stk.tail(10), width="stretch")
    # monthly
    st.markdown("**Monthly P&L**")
    cl = df[df["closed"]].copy()
    cl["sell_date"] = pd.to_datetime(cl["sell_date"], errors="coerce")
    cl["month"] = cl["sell_date"].dt.strftime("%Y-%m")
    mon = cl.groupby("month")["realized"].sum()
    st.bar_chart(mon)

def main():
    st.set_page_config(page_title="Trading Journal — R2M", layout="wide", initial_sidebar_state="collapsed")
    _css()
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

    page = st.segmented_control("View", ["Dashboard", "Add Trade", "Analytics"], default="Dashboard")
    st.markdown("---")
    if page == "Dashboard":
        show_dashboard(df, m)
    elif page == "Add Trade":
        show_add_trade(df)
    else:
        show_analytics(df, m)

if __name__ == "__main__":
    main()
