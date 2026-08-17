#!/usr/bin/env python3
"""
CLI to add / close trades in Azri's V4.2 trading journal (R2M tab), same backend
as the Streamlit app. Lets Hermes/Telegram write to the sheet so the web app and
the agent stay in sync.

Usage:
  python add_trade.py buy  --stock OGX --broker MOOMOO --date 2026-08-17 --price 0.48 --qty 10 --reason "test"
  python add_trade.py sell --row 45 --date 2026-08-20 --price 0.52 --qty 10 --reason "cut"

QTY convention: write number directly; ×100 = shares (10 = 1,000 shares).
For sell, --row is the sheet row (from the app's Open Positions table, or the
dashboard's row index). If omitted, sells the most recent open position of --stock.
"""
import argparse
import datetime as dt
import io
import json
import sys
from pathlib import Path

import openpyxl
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build as gs_build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

SHEET_ID = "1hIp6FNNBXqoG811mc_M-YtYEPptK9s-y"
TAB = "R2M"
TRADER_FIRST, TRADER_LAST = 10, 309
COL = {"stock": 2, "broker": 3, "buy_date": 4, "buy_price": 5, "qty": 6,
       "sell_date": 14, "sell_price": 15, "sell_qty": 16}

def _creds():
    tok = None
    try:
        import streamlit as st
        tok = dict(st.secrets["google_token"])
    except Exception:
        p = Path("C:/Users/A620M H/AppData/Local/hermes/google_token.json")
        tok = json.loads(p.read_text(encoding="utf-8"))
    return Credentials(token=tok.get("token"), refresh_token=tok.get("refresh_token"),
        token_uri=tok.get("token_uri"), client_id=tok.get("client_id"),
        client_secret=tok.get("client_secret"),
        scopes=tok.get("scopes") or ["https://www.googleapis.com/auth/drive",
                                      "https://www.googleapis.com/auth/spreadsheets"])

def _drive():
    return gs_build("drive", "v3", credentials=_creds())

def _dl():
    fh = io.BytesIO()
    dl = MediaIoBaseDownload(fh, _drive().files().get_media(fileId=SHEET_ID))
    done = False
    while not done:
        try: _, done = dl.next_chunk()
        except StopIteration: break
    return openpyxl.load_workbook(io.BytesIO(fh.getvalue()))

def _up(wb):
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    _drive().files().update(fileId=SHEET_ID,
        media=MediaIoBaseUpload(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")).execute()

def buy(stock, broker, date, price, qty, reason=""):
    wb = _dl(); ws = wb[TAB]
    r = next((rr for rr in range(TRADER_FIRST, TRADER_LAST+1)
              if not ws.cell(row=rr, column=COL["stock"]).value), None)
    if r is None:
        print("ERROR: sheet full"); sys.exit(1)
    ws.cell(row=r, column=COL["stock"], value=stock.upper())
    ws.cell(row=r, column=COL["broker"], value=broker)
    ws.cell(row=r, column=COL["buy_date"], value=date)
    ws.cell(row=r, column=COL["buy_price"], value=price)
    ws.cell(row=r, column=COL["qty"], value=qty)
    ws.cell(row=r, column=COL["sell_price"], value=price)   # prefill (V4.2 convention)
    ws.cell(row=r, column=COL["sell_qty"], value=qty)
    if reason: ws.cell(row=r, column=26, value=reason)
    _up(wb)
    print(f"ADDED {stock} (row {r}) {broker} @ {price} qty {qty} — OPEN")

def sell(row, date, price, qty, reason="", stock=None):
    wb = _dl(); ws = wb[TAB]
    if not row and stock:
        for rr in range(TRADER_LAST, TRADER_FIRST-1, -1):
            if (str(ws.cell(row=rr, column=COL["stock"]).value or "").upper() == stock.upper()
                    and not ws.cell(row=rr, column=COL["sell_date"]).value):
                row = rr; break
    if not row:
        print("ERROR: no open position found"); sys.exit(1)
    ws.cell(row=row, column=COL["sell_date"], value=date)
    ws.cell(row=row, column=COL["sell_price"], value=price)
    ws.cell(row=row, column=COL["sell_qty"], value=qty)
    if reason: ws.cell(row=row, column=27, value=reason)
    _up(wb)
    print(f"CLOSED row {row} @ {price} qty {qty}")

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("buy")
    b.add_argument("--stock", required=True); b.add_argument("--broker", default="M+")
    b.add_argument("--date", default=dt.date.today().isoformat())
    b.add_argument("--price", type=float, required=True)
    b.add_argument("--qty", type=float, required=True); b.add_argument("--reason", default="")
    s = sub.add_parser("sell")
    s.add_argument("--row", type=int); s.add_argument("--stock")
    s.add_argument("--date", default=dt.date.today().isoformat())
    s.add_argument("--price", type=float, required=True)
    s.add_argument("--qty", type=float); s.add_argument("--reason", default="")
    a = ap.parse_args()
    if a.cmd == "buy":
        buy(a.stock, a.broker, a.date, a.price, a.qty, a.reason)
    else:
        sell(a.row, a.date, a.price, a.qty or 0, a.reason, a.stock)
