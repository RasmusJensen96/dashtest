#!/usr/bin/env python3
"""
quant_dash.py — Portfolio Tracker (Dash Edition)
=================================================
Browser-based portfolio analytics dashboard. No tkinter required.

Usage:
    pip install dash dash-bootstrap-components plotly pandas numpy yfinance openpyxl
    python quant_dash.py
    → Opens automatically at http://127.0.0.1:8050

FIFO Fusion Fix (definitive):
    Include a trade row only if:
      1. bk_record_id IS NOT NULL  → real settled trade
      2. event='Fusion' AND event_type='Solgt' → merger close (LCUW→MWRE)
      3. event LIKE 'Rebook%'  → price-corrected merger shares
    Everything else (duplicated lots, Cancel, internal offsets) is excluded.
"""

# ── Standard library ────────────────────────────────────────────────────────
import os, sys, sqlite3, base64, tempfile, threading, warnings, traceback, webbrowser
from datetime import datetime
from pathlib import Path

# ── Third-party ─────────────────────────────────────────────────────────────
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
import dash
from dash import dcc, html, dash_table, Input, Output, State, callback_context
import dash_bootstrap_components as dbc
import yfinance as yf

warnings.filterwarnings("ignore")

# ═══════════════════════════════════════════════════════════════════════════════
# CONSTANTS
# ═══════════════════════════════════════════════════════════════════════════════
DB_PATH  = Path("portfolio_tracker.db")
SEED_FILE = "transactions_10235701_2021_01_28_2026_05_14_1.xlsx"
PORT     = 8050

C = dict(
    bg="#0d1117", panel="#161b22", card="#21262d", border="#30363d",
    text="#e6edf3", muted="#8b949e", green="#3fb950", red="#f85149",
    blue="#58a6ff", purple="#bc8cff", orange="#f0883e", accent="#238636",
)

PLOTLY_LAYOUT = dict(
    paper_bgcolor=C["panel"], plot_bgcolor=C["card"],
    font=dict(color=C["text"], family="Helvetica Neue, Helvetica, Arial, sans-serif", size=12),
    xaxis=dict(gridcolor=C["border"], linecolor=C["border"], showgrid=True, zeroline=False),
    yaxis=dict(gridcolor=C["border"], linecolor=C["border"], showgrid=True, zeroline=False),
    legend=dict(bgcolor=C["card"], bordercolor=C["border"], borderwidth=1,
                font=dict(size=11)),
    margin=dict(l=60, r=20, t=50, b=50),
    hovermode="x unified",
)

COL_MAP_TRANS = {
    "Kunde-id":"client_id","Handelsdato":"trade_date","Valørdato":"value_date",
    "Konto ID":"account_id","Handels-ID":"trade_id"," Positions-ID":"position_id",
    "Corporate action-ID":"corporate_action_id","Bk\xa0Record\xa0Id":"bk_record_id",
    "Bogførings Id":"booking_id","Transaktionstype":"transaction_type",
    "Begivenhed":"event","Beløb":"amount","Valuta":"currency",
    "Bogført beløb":"booked_amount","_Valuta":"booked_currency",
    "Omregningssats":"fx_rate","Omregningsomkostninger":"fx_cost",
    "Samlede omkostninger":"total_costs","Realiseret gevinst/tab":"realized_pnl",
    "IBAN":"iban","IBAN-indehaverens navn":"iban_name","Kommentar":"comment",
    "Årsag til korrektion":"correction_reason","Instrument":"instrument",
    "Instrumentsymbol":"symbol","Instrumentets ISIN":"isin",
    "Instrumentvaluta":"instrument_currency","Type":"asset_type",
    "Børsbeskrivelse":"exchange","Fra derivat":"from_derivative",
    "Underliggende produkt":"underlying",
}
COL_MAP_TRADES = {
    "Konto ID":"account_id","Handels-ID":"trade_id","Bk\xa0Record\xa0Id":"bk_record_id",
    "Bogførings Id":"booking_id","Corporate action-ID":"corporate_action_id",
    "Begivenhed":"event","Ordre-ID":"order_id","Justeret handelsdato":"trade_date",
    "Afviklingsdato for handel":"settlement_date","Begivenhedstype":"event_type",
    "Trade Type":"trade_type","Åben/luk":"open_close","Antal":"quantity",
    "Pris":"price","Handelsværdi":"trade_value","Spreadomkostning":"spread_cost",
    "Fra derivat":"from_derivative","Underliggende produkt":"underlying",
    "Instrument":"instrument","Instrumentsymbol":"symbol",
    "Instrumentets ISIN":"isin","Instrumentvaluta":"instrument_currency",
    "Type":"asset_type","Børsbeskrivelse":"exchange",
}
COL_MAP_BOOK = {
    "Konto ID":"account_id","Handels-ID":"trade_id","Bk\xa0Record\xa0Id":"bk_record_id",
    "Bogførings Id":"booking_id","Corporate action-ID":"corporate_action_id",
    "Begivenhed":"event","Amount Type":"amount_type","Beløbstype Id":"amount_type_id",
    "Bogført beløb":"booked_amount","Omregningsomkostninger":"fx_cost",
    "Omregningssats":"fx_rate","Bogføringsdato":"booking_date","Udløbsdato":"expiry_date",
    "Posteringsdato":"posting_date","Mængde til rådighed":"quantity_available",
    "Udbytte pr. aktie":"dividend_per_share","Skatteprocent":"tax_rate",
    "Instrument":"instrument","Instrumentsymbol":"symbol",
    "Instrumentets ISIN":"isin","Instrumentvaluta":"instrument_currency",
}

# Ticker map — case-insensitive (all lowercase keys + original)
_TICKERS_RAW = {
    "DK0060747822":"SPVIGAKL.CO","SPVIGAKL:xcse":"SPVIGAKL.CO",
    "DK0060542181":"ISS.CO",     "ISS:xcse":"ISS.CO",
    "DK0060636678":"TRYG.CO",    "TRYG:xcse":"TRYG.CO",
    "DK0062498333":"NOVO-B.CO",  "DK0060534915":"NOVO-B.CO",
    "NOVO-B:xcse":"NOVO-B.CO",   "NOVOb:xcse":"NOVO-B.CO",
    "NOVOB:xcse":"NOVO-B.CO",    "NOVOB:XCSE":"NOVO-B.CO",
    "$NOVOB:XCSE":"NOVO-B.CO",
    "US02079K3059":"GOOGL",      "GOOGL:xnas":"GOOGL",
    "IE000BI8OT95":"MWRE.DE",    "MWRE:xetr":"MWRE.DE",
    "LU1781541179":"LCUW.DE",    "LCUW:xetr":"LCUW.DE",
    "US69608A1088":"PLTR",       "PLTR:xnas":"PLTR",
    "CA2483561072":"DNN",        "CA24823T1049":"DNN","DNN:xase":"DNN",
    "US02156U2006":"ATER",       "US04736X7476":"ATER","ATER:xnas":"ATER",
    "MHY1146L2082":"CTRM",       "MHY0467G1030":"CTRM","CTRM:xnas":"CTRM",
}
TICKER_MAP = {**_TICKERS_RAW, **{k.lower(): v for k, v in _TICKERS_RAW.items()}}


def fmt(v, d=0, suffix=" DKK"):
    try:    return f"{float(v):,.{d}f}{suffix}"
    except: return "—"


# ═══════════════════════════════════════════════════════════════════════════════
# DATABASE
# ═══════════════════════════════════════════════════════════════════════════════
class Database:
    def __init__(self, path=DB_PATH):
        self.path = path
        self.conn = sqlite3.connect(str(path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.commit()
        self._create_tables()

    def _create_tables(self):
        self.conn.executescript("""
        CREATE TABLE IF NOT EXISTS transactions (
            bk_record_id INTEGER PRIMARY KEY, client_id TEXT,
            trade_date TEXT, value_date TEXT, account_id TEXT,
            trade_id REAL, position_id REAL, corporate_action_id REAL,
            booking_id REAL, transaction_type TEXT, event TEXT,
            amount REAL, currency TEXT, booked_amount REAL,
            booked_currency TEXT, fx_rate REAL, fx_cost REAL,
            total_costs REAL, realized_pnl REAL, iban TEXT,
            iban_name TEXT, comment TEXT, correction_reason TEXT,
            instrument TEXT, symbol TEXT, isin TEXT,
            instrument_currency TEXT, asset_type TEXT, exchange TEXT,
            from_derivative TEXT, underlying TEXT,
            imported_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS trades (
            bk_record_id REAL, account_id TEXT, trade_id REAL,
            booking_id REAL, corporate_action_id REAL, event TEXT,
            order_id REAL, trade_date TEXT, settlement_date TEXT,
            event_type TEXT, trade_type TEXT, open_close TEXT,
            quantity REAL, price REAL, trade_value REAL,
            spread_cost REAL, from_derivative TEXT, underlying TEXT,
            instrument TEXT, symbol TEXT, isin TEXT,
            instrument_currency TEXT, asset_type TEXT, exchange TEXT,
            imported_at TEXT DEFAULT (datetime('now')),
            UNIQUE(bk_record_id, trade_id, quantity, price)
        );
        CREATE TABLE IF NOT EXISTS bookings (
            booking_id INTEGER PRIMARY KEY, account_id TEXT,
            trade_id REAL, bk_record_id REAL, corporate_action_id REAL,
            event TEXT, amount_type TEXT, amount_type_id REAL,
            booked_amount REAL, fx_cost REAL, fx_rate REAL,
            booking_date TEXT, expiry_date TEXT, posting_date TEXT,
            quantity_available REAL, dividend_per_share TEXT,
            tax_rate REAL, instrument TEXT, symbol TEXT, isin TEXT,
            instrument_currency TEXT,
            imported_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS price_cache (
            symbol TEXT, price_date TEXT, close_price REAL,
            PRIMARY KEY (symbol, price_date)
        );
        CREATE INDEX IF NOT EXISTS idx_t_date  ON transactions(trade_date);
        CREATE INDEX IF NOT EXISTS idx_t_isin  ON transactions(isin);
        CREATE INDEX IF NOT EXISTS idx_tr_date ON trades(trade_date);
        CREATE INDEX IF NOT EXISTS idx_tr_isin ON trades(isin);
        CREATE INDEX IF NOT EXISTS idx_b_date  ON bookings(booking_date);
        CREATE INDEX IF NOT EXISTS idx_b_isin  ON bookings(isin);
        """)
        self.conn.commit()

    def execute(self, sql, params=()):
        return self.conn.execute(sql, params)

    def query(self, sql, params=()):
        cur = self.conn.execute(sql, params)
        cols = [d[0] for d in cur.description]
        return pd.DataFrame(cur.fetchall(), columns=cols)

    def close(self):
        self.conn.close()


# ═══════════════════════════════════════════════════════════════════════════════
# DATA IMPORTER
# ═══════════════════════════════════════════════════════════════════════════════
class DataImporter:
    def __init__(self, db: Database):
        self.db = db

    def import_xlsx(self, path: str) -> dict:
        xl = pd.ExcelFile(path)
        stats = {}
        for sheet, mapper, table, pk in [
            ("Transaktioner", COL_MAP_TRANS,  "transactions", "bk_record_id"),
            ("Handler",       COL_MAP_TRADES, "trades",        None),
            ("Bogføringer",   COL_MAP_BOOK,   "bookings",      "booking_id"),
        ]:
            if sheet not in xl.sheet_names:
                stats[sheet] = 0; continue
            df = xl.parse(sheet)
            df = self._rename(df, mapper)
            df = self._clean(df)
            stats[sheet] = self._upsert(df, table, pk)
        return stats

    def _rename(self, df, mapper):
        return df.rename(columns={c: mapper.get(c, mapper.get(
            c.replace("\\xa0","\xa0"), c)) for c in df.columns})

    def _clean(self, df):
        BAD = {"nan", "NaT", "None", "NaN", "<NA>"}
        for col in df.columns:
            if df[col].dtype == "object":
                df[col] = df[col].astype(str).str.strip().replace(BAD, None)
            if "date" in col.lower():
                df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d")
        return df

    def _upsert(self, df, table, pk):
        valid = [r[1] for r in self.db.execute(f"PRAGMA table_info({table})").fetchall()]
        cols  = [c for c in df.columns if c in valid]
        df    = df[cols]
        inserted = 0
        for _, row in df.iterrows():
            vals = [None if (isinstance(v, float) and np.isnan(v)) or
                           v in (None, "None", "nan", "NaT") else v
                    for v in row.values]
            if pk:
                idx = list(df.columns).index(pk)
                pv  = row.get(pk)
                if pv is None or (isinstance(pv, float) and np.isnan(pv)):
                    continue
                try:   pv = int(float(pv))
                except: continue
                if self.db.execute(f"SELECT 1 FROM {table} WHERE {pk}=?",
                                   (pv,)).fetchone():
                    continue
                vals[idx] = pv
            ph = ",".join(["?"] * len(cols))
            try:
                self.db.execute(
                    f"INSERT OR IGNORE INTO {table} ({','.join(cols)}) VALUES ({ph})", vals)
                inserted += 1
            except Exception:
                pass
        self.db.conn.commit()
        return inserted


# ═══════════════════════════════════════════════════════════════════════════════
# MARKET DATA
# ═══════════════════════════════════════════════════════════════════════════════
class MarketData:
    def __init__(self, db: Database):
        self.db     = db
        self._failed = set()

    def _candidates(self, symbol, isin):
        seen, out = set(), []
        for k in [isin, symbol,
                  isin.lower()  if isin   else None,
                  symbol.lower() if symbol else None,
                  symbol.lstrip("$") if symbol else None]:
            v = TICKER_MAP.get(k) if k else None
            if v and v not in seen:
                seen.add(v); out.append(v)
        return out or ([symbol] if symbol else [])

    def get_price(self, symbol, isin=None) -> float | None:
        key = isin or symbol
        if key in self._failed:
            return None
        for yf_sym in self._candidates(symbol, isin):
            cached = self.db.execute(
                "SELECT close_price FROM price_cache "
                "WHERE symbol=? AND price_date=date('now')", (yf_sym,)).fetchone()
            if cached:
                return float(cached[0])
        for yf_sym in self._candidates(symbol, isin):
            try:
                p = float(getattr(yf.Ticker(yf_sym).fast_info, "last_price", 0) or 0)
                if p > 0:
                    self.db.execute(
                        "INSERT OR REPLACE INTO price_cache (symbol,price_date,close_price)"
                        " VALUES(?,date('now'),?)", (yf_sym, p))
                    self.db.conn.commit()
                    return p
            except Exception:
                continue
        self._failed.add(key)
        return None

    def get_div_yield(self, symbol, isin=None) -> float:
        for yf_sym in self._candidates(symbol, isin):
            try:
                y = float(yf.Ticker(yf_sym).info.get("dividendYield", 0) or 0)
                if y > 0:
                    return y
            except Exception:
                continue
        return 0.0


# ═══════════════════════════════════════════════════════════════════════════════
# ANALYTICS  — DEFINITIVE FIFO ENGINE
# ═══════════════════════════════════════════════════════════════════════════════
class Analytics:
    def __init__(self, db: Database, market: MarketData):
        self.db, self.mkt = db, market

    # ── The ONE correct inclusion rule ──────────────────────────────────────
    @staticmethod
    def _include(row) -> bool:
        """
        A trade row is included in FIFO calculations if and only if:
          1. It has a valid bk_record_id  (real settled trade with a settlement record)
          2. It is a Fusion Solgt entry   (closes the old fund on merger day)
          3. It is a Rebook entry         (price-corrected shares after merger)

        This single rule correctly handles the LCUW→MWRE ETF fund merger:
        • All ~20 broker-generated internal duplication / Cancel entries
          have NaN bk_record_ids and don't match Fusion-Solgt or Rebook
          → they are ALL excluded automatically.
        • LCUW organic buys (have bk_record_ids) + Fusion Solgt -1155
          → net 0 (position correctly closed).
        • MWRE Rebook 116 + Rebook 51 + Solgt -167 (has bk_record_id)
          → net 0 (position correctly closed after actual sale).
        """
        if pd.notna(pd.to_numeric(row.get("bk_record_id"), errors="coerce")):
            return True
        ev, et = str(row.get("event","")), str(row.get("event_type",""))
        return (ev == "Fusion" and et == "Solgt") or ev.startswith("Rebook")

    def _clean_trades(self) -> pd.DataFrame:
        df = self.db.query("SELECT * FROM trades ORDER BY trade_date")
        if df.empty:
            return df
        df["quantity"]    = pd.to_numeric(df["quantity"],    errors="coerce").fillna(0)
        df["price"]       = pd.to_numeric(df["price"],       errors="coerce").fillna(0)
        df["trade_value"] = pd.to_numeric(df["trade_value"], errors="coerce").fillna(0)
        df["trade_date"]  = pd.to_datetime(df["trade_date"], errors="coerce")
        return df[df.apply(self._include, axis=1)].copy().sort_values("trade_date").reset_index(drop=True)

    # ── FIFO realized P&L ────────────────────────────────────────────────────
    def fifo_pnl(self) -> dict:
        df = self._clean_trades()
        if df.empty:
            return {}
        results = {}
        for isin, grp in df.groupby("isin", dropna=False):
            inst, queue, realized = grp["instrument"].iloc[0], [], 0.0
            for _, r in grp.sort_values("trade_date").iterrows():
                qty, val = float(r["quantity"]), float(r["trade_value"])
                if qty > 0:
                    queue.append({"qty": qty, "cpp": abs(val)/qty})
                elif qty < 0:
                    sq, procs, cm = abs(qty), abs(val), 0.0
                    while sq > 1e-4 and queue:
                        t = queue[0]; m = min(sq, t["qty"])
                        cm += m * t["cpp"]; sq -= m; t["qty"] -= m
                        if t["qty"] < 1e-4: queue.pop(0)
                    realized += procs - cm
            results[str(isin)] = {"instrument": inst, "realized_pnl": realized,
                                   "open_qty": sum(q["qty"] for q in queue)}
        return results

    # ── FIFO realized P&L daily series (for chart) ───────────────────────────
    def fifo_pnl_daily(self) -> pd.Series:
        df = self._clean_trades()
        if df.empty:
            return pd.Series(dtype=float)
        idx = pd.date_range(df["trade_date"].min(), datetime.today(), freq="D")
        daily = pd.Series(0.0, index=idx)
        for isin, grp in df.groupby("isin", dropna=False):
            queue = []
            for _, r in grp.sort_values("trade_date").iterrows():
                qty, val, dt = float(r["quantity"]), float(r["trade_value"]), r["trade_date"]
                if qty > 0:
                    queue.append({"qty": qty, "cpp": abs(val)/qty})
                elif qty < 0:
                    sq, procs, cm = abs(qty), abs(val), 0.0
                    while sq > 1e-4 and queue:
                        t = queue[0]; m = min(sq, t["qty"])
                        cm += m * t["cpp"]; sq -= m; t["qty"] -= m
                        if t["qty"] < 1e-4: queue.pop(0)
                    if pd.notna(dt) and dt in daily.index:
                        daily[dt] += procs - cm
        return daily.cumsum()

    # ── Current open positions ────────────────────────────────────────────────
    def current_positions(self) -> pd.DataFrame:
        df = self._clean_trades()
        if df.empty:
            return pd.DataFrame()
        rows = []
        for (inst, sym, isin), grp in df.groupby(
            ["instrument","symbol","isin"], dropna=False
        ):
            buys  = grp[grp["quantity"] > 0]
            sells = grp[grp["quantity"] < 0]
            net_q = buys["quantity"].sum() - abs(sells["quantity"].sum())
            if net_q < 0.01:
                continue
            avg_c = abs(buys["trade_value"]).sum() / buys["quantity"].sum()
            rows.append({"instrument":inst,"symbol":sym,"isin":isin,
                         "quantity":net_q,"avg_cost":avg_c,
                         "cost_basis":avg_c*net_q})
        if not rows:
            return pd.DataFrame()
        pos = pd.DataFrame(rows)
        pos["current_price"]     = pos.apply(
            lambda r: self.mkt.get_price(r["symbol"],r["isin"]) or r["avg_cost"], axis=1)
        pos["market_value"]      = pos["quantity"] * pos["current_price"]
        pos["unrealized_pnl"]    = pos["market_value"] - pos["cost_basis"]
        pos["unrealized_pct"]    = (pos["unrealized_pnl"]/pos["cost_basis"]*100).round(2)
        pos["div_yield"]         = pos.apply(
            lambda r: self.mkt.get_div_yield(r["symbol"],r["isin"]), axis=1)
        pos["annual_div_income"] = pos["market_value"] * pos["div_yield"]
        return pos.sort_values("market_value",ascending=False).reset_index(drop=True)

    # ── Portfolio summary ─────────────────────────────────────────────────────
    def summary(self, pos: pd.DataFrame) -> dict:
        tr = self.db.query("SELECT * FROM transactions")
        if tr.empty:
            return {}
        tr["amount"] = pd.to_numeric(tr["amount"], errors="coerce").fillna(0)
        deposits     = tr[tr["event"]=="Indbetaling"]["amount"].sum()
        withdrawals  = abs(tr[tr["event"]=="Udbetaling"]["amount"].sum())
        fifo         = self.fifo_pnl()
        realized     = sum(v["realized_pnl"] for v in fifo.values())
        bk = self.db.query("SELECT booked_amount FROM bookings WHERE amount_type LIKE '%kontantudbytte%'")
        div_income   = pd.to_numeric(bk["booked_amount"], errors="coerce").fillna(0).sum() if not bk.empty else 0.0
        unrealized   = pos["unrealized_pnl"].sum() if not pos.empty else 0.0
        market_val   = pos["market_value"].sum()   if not pos.empty else 0.0
        return dict(deposits=deposits, withdrawals=withdrawals,
                    net_invested=deposits-withdrawals,
                    realized=realized, div_income=div_income,
                    unrealized=unrealized, market_value=market_val,
                    total_return=unrealized+realized+div_income)

    # ── Dividend history ──────────────────────────────────────────────────────
    def dividend_history(self) -> pd.DataFrame:
        return self.db.query("""
            SELECT booking_date, instrument, symbol,
                   SUM(CASE WHEN amount_type LIKE '%kontantudbytte%'
                            THEN booked_amount ELSE 0 END) AS gross,
                   SUM(CASE WHEN amount_type LIKE '%kildeskat%'
                            THEN booked_amount ELSE 0 END) AS tax,
                   SUM(booked_amount) AS net
            FROM bookings
            WHERE amount_type LIKE '%kontantudbytte%'
               OR amount_type LIKE '%kildeskat%'
            GROUP BY booking_date, instrument
            ORDER BY booking_date
        """)

    # ── Forward dividend forecast ────────────────────────────────────────────
    def div_forecast(self, pos: pd.DataFrame, years=5) -> pd.DataFrame:
        if pos.empty:
            return pd.DataFrame()
        rows, today = [], pd.Timestamp.today()
        for _, p in pos.iterrows():
            if p["div_yield"] <= 0:
                continue
            for m in range(1, years*12+1):
                rows.append({"date": today+pd.DateOffset(months=m),
                              "instrument": p["instrument"],
                              "monthly": p["annual_div_income"]/12})
        if not rows:
            return pd.DataFrame()
        df = pd.DataFrame(rows)
        return df.groupby("date")["monthly"].sum().reset_index().rename(
            columns={"monthly":"expected"})

    # ── DCA forecast ─────────────────────────────────────────────────────────
    def dca_forecast(self, symbol="SPVIGAKL.CO", monthly=1000.0,
                     months=120, growth_pct=7.0, reinvest=True) -> pd.DataFrame:
        today = pd.Timestamp.today()
        price = self.mkt.get_price(symbol) or 190.0
        dy    = self.mkt.get_div_yield(symbol) or 0.01
        mg    = (1+growth_pct/100)**(1/12)-1
        rows, shares, cost = [], 0.0, 0.0
        for m in range(months+1):
            div_mo = shares * price * dy / 12
            new_sh = monthly/price + (div_mo/price if reinvest else 0)
            shares += new_sh; cost += monthly; price *= (1+mg)
            mv = shares * price
            rows.append({"month":m,"date":today+pd.DateOffset(months=m),
                         "price":price,"shares":shares,"cost_basis":cost,
                         "market_value":mv,"unrealized_pnl":mv-cost,
                         "monthly_div":shares*price*dy/12,
                         "annual_div":shares*price*dy})
        return pd.DataFrame(rows)


# ═══════════════════════════════════════════════════════════════════════════════
# SHARED INSTANCES
# ═══════════════════════════════════════════════════════════════════════════════
db        = Database()
importer  = DataImporter(db)
market    = MarketData(db)
analytics = Analytics(db, market)

# Auto-seed on first launch
if db.execute("SELECT COUNT(*) FROM transactions").fetchone()[0] == 0:
    if Path(SEED_FILE).exists():
        try:
            s = importer.import_xlsx(SEED_FILE)
            print(f"[Seed] {s}")
        except Exception as e:
            print(f"[Seed error] {e}")


# ═══════════════════════════════════════════════════════════════════════════════
# DASH APP
# ═══════════════════════════════════════════════════════════════════════════════
app = dash.Dash(
    __name__,
    external_stylesheets=[dbc.themes.SLATE, dbc.icons.BOOTSTRAP],
    suppress_callback_exceptions=True,
    title="Portfolio Tracker",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
_CSS = f"""
body, .dash-spreadsheet  {{ background-color:{C['bg']} !important; color:{C['text']} !important; }}
.nav-tabs .nav-link       {{ color:{C['muted']}; background:{C['panel']}; border-color:{C['border']}; }}
.nav-tabs .nav-link.active{{ color:{C['blue']}; background:{C['card']}; border-bottom-color:{C['card']}; }}
.card                     {{ background:{C['card']}; border:1px solid {C['border']}; }}
.card-body                {{ padding:14px; }}
.kpi-title                {{ font-size:11px; color:{C['muted']}; margin-bottom:4px; }}
.kpi-value                {{ font-size:22px; font-weight:700; }}
.kpi-sub                  {{ font-size:10px; color:{C['muted']}; margin-top:2px; }}
.pos                      {{ color:{C['green']} !important; }}
.neg                       {{ color:{C['red']}   !important; }}
.badge-status             {{ font-size:11px; padding:4px 10px; border-radius:12px; }}
table.dash-spreadsheet-inner th {{
    background:{C['panel']} !important; color:{C['text']} !important;
    border-bottom:1px solid {C['border']} !important; font-size:12px;
}}
table.dash-spreadsheet-inner td {{
    background:{C['card']} !important; color:{C['text']} !important;
    border-bottom:1px solid {C['border']} !important; font-size:12px;
}}
.Select-control, .Select-menu-outer {{ background:{C['card']}; color:{C['text']}; }}
"""
app.index_string = app.index_string.replace(
    "</head>", f"<style>{_CSS}</style></head>")

# ── KPI Card helper ───────────────────────────────────────────────────────────
def kpi_card(card_id, title, sub=""):
    return dbc.Card(dbc.CardBody([
        html.P(title, className="kpi-title"),
        html.P("—", id=card_id, className="kpi-value"),
        html.P(sub,  className="kpi-sub"),
    ]), className="h-100")

# ── Layout ────────────────────────────────────────────────────────────────────
app.layout = dbc.Container(fluid=True, style={"background":C["bg"],"minHeight":"100vh","padding":0}, children=[

    # ── Header ────────────────────────────────────────────────────────────────
    dbc.Navbar(color=C["panel"], dark=True, className="px-3 py-2 mb-0", children=[
        dbc.NavbarBrand("📈 Portfolio Tracker", className="fw-bold fs-5"),
        dbc.Row([
            dbc.Col(html.Span("●", id="status-dot",
                              style={"color":C["green"],"fontSize":"18px"})),
            dbc.Col(html.Span("Ready", id="status-text",
                              style={"color":C["muted"],"fontSize":"12px",
                                     "marginLeft":"4px","marginRight":"16px"})),
            dbc.Col(dcc.Upload(
                id="upload-xlsx",
                children=dbc.Button("⬆ Import XLSX", color="primary", size="sm"),
                accept=".xlsx,.xls", multiple=False,
            )),
            dbc.Col(dbc.Button("🔄 Refresh", id="refresh-btn",
                               color="success", size="sm")),
        ], align="center"),
    ]),

    # ── Stores & interval ────────────────────────────────────────────────────
    dcc.Store(id="store"),
    dcc.Store(id="upload-trigger", data=0),
    dcc.Interval(id="interval", interval=300_000, n_intervals=0),

    # ── Toast for upload feedback ─────────────────────────────────────────────
    dbc.Toast(id="upload-toast", header="Import", is_open=False, duration=4000,
              style={"position":"fixed","top":70,"right":20,"zIndex":9999,
                     "background":C["card"],"color":C["text"]}),

    # ── Tabs ──────────────────────────────────────────────────────────────────
    dbc.Container(fluid=True, style={"padding":"12px 16px"}, children=[
        dbc.Tabs(id="tabs", active_tab="tab-overview", children=[
            dbc.Tab(label="Overview",      tab_id="tab-overview"),
            dbc.Tab(label="Positions",     tab_id="tab-positions"),
            dbc.Tab(label="P&L History",   tab_id="tab-pnl"),
            dbc.Tab(label="Dividends",     tab_id="tab-dividends"),
            dbc.Tab(label="DCA Forecast",  tab_id="tab-dca"),
            dbc.Tab(label="Transactions",  tab_id="tab-transactions"),
        ]),
        html.Div(id="tab-content", style={"paddingTop":"16px"}),
    ]),

    # ── Status bar ────────────────────────────────────────────────────────────
    html.Div(style={"background":C["panel"],"padding":"4px 16px",
                    "borderTop":f"1px solid {C['border']}",
                    "position":"fixed","bottom":0,"width":"100%","zIndex":100}, children=[
        html.Span(f"DB: {DB_PATH.resolve()}", style={"fontSize":"10px","color":C["muted"]}),
        html.Span(id="ticker-warn", style={"fontSize":"10px","color":C["orange"],
                                           "marginLeft":"20px"}),
    ]),
])


# ═══════════════════════════════════════════════════════════════════════════════
# CALLBACKS
# ═══════════════════════════════════════════════════════════════════════════════

# ── 1. XLSX Upload ─────────────────────────────────────────────────────────────
@app.callback(
    Output("upload-trigger","data"),
    Output("upload-toast","children"),
    Output("upload-toast","header"),
    Output("upload-toast","is_open"),
    Input("upload-xlsx","contents"),
    State("upload-xlsx","filename"),
    State("upload-trigger","data"),
    prevent_initial_call=True,
)
def handle_upload(contents, filename, trigger):
    if contents is None:
        return trigger, "", "Import", False
    try:
        _, b64 = contents.split(",", 1)
        raw    = base64.b64decode(b64)
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
            f.write(raw); tmp = f.name
        stats  = importer.import_xlsx(tmp)
        os.unlink(tmp)
        msg    = " | ".join(f"{k}: +{v}" for k,v in stats.items())
        return trigger+1, f"✅ {filename}: {msg}", "Import Complete", True
    except Exception as e:
        return trigger, f"❌ {e}", "Import Failed", True


# ── 2. Main data refresh ───────────────────────────────────────────────────────
@app.callback(
    Output("store","data"),
    Output("status-dot","style"),
    Output("status-text","children"),
    Output("ticker-warn","children"),
    Input("interval","n_intervals"),
    Input("refresh-btn","n_clicks"),
    Input("upload-trigger","data"),
)
def refresh_store(n_int, n_btn, upload_trig):
    loading_style = {"color":C["orange"],"fontSize":"18px"}
    try:
        pos       = analytics.current_positions()
        summ      = analytics.summary(pos)
        pnl_cum   = analytics.fifo_pnl_daily()
        div_hist  = analytics.dividend_history()
        div_fcast = analytics.div_forecast(pos)

        # Dividend cumulative
        bk = db.query("SELECT booking_date, booked_amount FROM bookings "
                      "WHERE amount_type LIKE '%kontantudbytte%'")
        div_cum = pd.Series(dtype=float)
        if not bk.empty:
            bk["booking_date"]  = pd.to_datetime(bk["booking_date"], errors="coerce")
            bk["booked_amount"] = pd.to_numeric(bk["booked_amount"], errors="coerce").fillna(0)
            if not pnl_cum.empty:
                idx = pnl_cum.index
                div_cum = (bk.groupby("booking_date")["booked_amount"]
                           .sum().reindex(idx, fill_value=0).cumsum())

        data = {
            "pos":      pos.to_json(date_format="iso")      if not pos.empty else "{}",
            "summ":     summ,
            "pnl_dates":    pnl_cum.index.strftime("%Y-%m-%d").tolist() if not pnl_cum.empty else [],
            "pnl_vals":     pnl_cum.values.tolist() if not pnl_cum.empty else [],
            "div_cum_vals": div_cum.values.tolist() if not div_cum.empty else [],
            "dh":       div_hist.to_json(date_format="iso") if not div_hist.empty else "{}",
            "df":       div_fcast.to_json(date_format="iso") if not div_fcast.empty else "{}",
            "failed":   list(market._failed),
        }
        ok_style = {"color":C["green"],"fontSize":"18px"}
        warn_txt = (f"⚠ No live price: {', '.join(list(market._failed)[:6])}"
                    if market._failed else "")
        return data, ok_style, "Ready", warn_txt
    except Exception as e:
        traceback.print_exc()
        err_style = {"color":C["red"],"fontSize":"18px"}
        return dash.no_update, err_style, f"Error: {e}", ""


# ── 3. Tab content router ──────────────────────────────────────────────────────
@app.callback(Output("tab-content","children"),
              Input("tabs","active_tab"), Input("store","data"))
def render_tab(tab, data):
    if not data:
        return html.P("Loading…", style={"color":C["muted"],"padding":"40px"})
    if tab == "tab-overview":    return tab_overview(data)
    if tab == "tab-positions":   return tab_positions(data)
    if tab == "tab-pnl":         return tab_pnl(data)
    if tab == "tab-dividends":   return tab_dividends(data)
    if tab == "tab-dca":         return tab_dca_layout()
    if tab == "tab-transactions":return tab_transactions()
    return html.Div()


# ─────────────────────────────────────────────────────────────────────────────
# TAB BUILDERS
# ─────────────────────────────────────────────────────────────────────────────
def tab_overview(data):
    s   = data.get("summ", {})
    pos = _load_pos(data)

    def kpi(title, val, color=None, sub=""):
        vc = color or C["text"]
        return dbc.Card(dbc.CardBody([
            html.P(title, className="kpi-title"),
            html.P(val,   className="kpi-value", style={"color":vc}),
            html.P(sub,   className="kpi-sub"),
        ]))

    kpis = dbc.Row([
        dbc.Col(kpi("Net Invested",   fmt(s.get("net_invested",0)),   sub="Deposits − withdrawals"), md=2),
        dbc.Col(kpi("Market Value",   fmt(s.get("market_value",0)),   sub="Current portfolio"), md=2),
        dbc.Col(kpi("Unrealized P&L", fmt(s.get("unrealized",0)),
                    color=C["green"] if s.get("unrealized",0)>=0 else C["red"],
                    sub="Gain vs FIFO cost"), md=2),
        dbc.Col(kpi("Realized P&L",   fmt(s.get("realized",0)),
                    color=C["green"] if s.get("realized",0)>=0 else C["red"],
                    sub="FIFO closed positions"), md=2),
        dbc.Col(kpi("Dividend Income",fmt(s.get("div_income",0)),     color=C["blue"], sub="Net received"), md=2),
        dbc.Col(kpi("Total Return",   fmt(s.get("total_return",0)),
                    color=C["green"] if s.get("total_return",0)>=0 else C["red"],
                    sub="Rlz + Unrlz + Divs"), md=2),
    ], className="g-3 mb-3")

    # Charts
    pie_fig = go.Figure()
    bar_fig = go.Figure()
    if not pos.empty:
        pal = [C["blue"],C["green"],C["purple"],C["orange"],C["accent"],
               "#e91e63","#00bcd4","#ff5722","#8bc34a","#ffc107"]
        vals   = pos["market_value"].clip(lower=0)
        labels = pos["instrument"].str[:22]
        pie_fig.add_trace(go.Pie(
            labels=labels, values=vals,
            marker_colors=(pal*4)[:len(vals)],
            hole=0.35, textfont_size=11,
            hovertemplate="<b>%{label}</b><br>%{value:,.0f} DKK (%{percent})<extra></extra>"))
        pie_fig.update_layout(**PLOTLY_LAYOUT, title="Portfolio Allocation",
                              showlegend=True, legend=dict(x=1.05))

        colors = [C["green"] if v>=0 else C["red"] for v in pos["unrealized_pnl"]]
        bar_fig.add_trace(go.Bar(
            x=pos["unrealized_pnl"], y=pos["instrument"].str[:22],
            orientation="h", marker_color=colors,
            hovertemplate="<b>%{y}</b><br>%{x:,.0f} DKK<extra></extra>"))
        bar_fig.add_vline(x=0, line_color=C["muted"], line_width=1)
        bar_fig.update_layout(**PLOTLY_LAYOUT, title="Unrealized P&L by Position",
                              xaxis_tickformat=",.0f", yaxis_autorange="reversed")

    charts = dbc.Row([
        dbc.Col(dcc.Graph(figure=pie_fig, config={"displayModeBar":False}), md=5),
        dbc.Col(dcc.Graph(figure=bar_fig, config={"displayModeBar":False}), md=7),
    ], className="g-3")

    return html.Div([kpis, charts], style={"paddingBottom":"60px"})


def tab_positions(data):
    pos = _load_pos(data)
    if pos.empty:
        return html.P("No open positions found.", style={"color":C["muted"],"padding":"20px"})

    rows = []
    for _, r in pos.iterrows():
        upnl = float(r["unrealized_pnl"])
        upct = float(r["unrealized_pct"])
        rows.append({
            "Instrument":  r["instrument"],
            "Symbol":      r["symbol"],
            "Qty":         f"{r['quantity']:.2f}",
            "Avg Cost":    fmt(r["avg_cost"],2),
            "Live Price":  fmt(r["current_price"],2),
            "Cost Basis":  fmt(r["cost_basis"],2),
            "Mkt Value":   fmt(r["market_value"],2),
            "Unrlz P&L":   fmt(upnl,2),
            "Unrlz %":     f"{upct:+.2f}%",
            "Div Yield":   f"{r['div_yield']*100:.2f}%",
            "Ann. Div":    fmt(r["annual_div_income"],2),
            "_pnl":        upnl,
        })

    tbl = dash_table.DataTable(
        data=rows,
        columns=[{"name":c,"id":c} for c in rows[0].keys() if not c.startswith("_")],
        style_table={"overflowX":"auto"},
        style_header={"background":C["panel"],"color":C["text"],"fontWeight":"bold",
                      "border":f"1px solid {C['border']}","fontSize":"12px"},
        style_cell={"background":C["card"],"color":C["text"],
                    "border":f"1px solid {C['border']}","fontSize":"12px",
                    "padding":"8px 12px","textAlign":"right"},
        style_cell_conditional=[
            {"if":{"column_id":"Instrument"},"textAlign":"left","minWidth":"200px"},
            {"if":{"column_id":"Symbol"},    "textAlign":"left"},
        ],
        style_data_conditional=[
            {"if":{"filter_query":"{_pnl} >= 0","column_id":"Unrlz P&L"},
             "color":C["green"]},
            {"if":{"filter_query":"{_pnl} < 0", "column_id":"Unrlz P&L"},
             "color":C["red"]},
            {"if":{"filter_query":"{_pnl} >= 0","column_id":"Unrlz %"},
             "color":C["green"]},
            {"if":{"filter_query":"{_pnl} < 0","column_id":"Unrlz %"},
             "color":C["red"]},
        ],
        sort_action="native", page_size=20,
    )
    return html.Div(tbl, style={"paddingBottom":"60px"})


def tab_pnl(data):
    dates    = data.get("pnl_dates", [])
    pnl_vals = data.get("pnl_vals", [])
    div_vals = data.get("div_cum_vals", [])

    fig = go.Figure()
    if dates:
        tot = [p+d for p,d in zip(pnl_vals, div_vals or [0]*len(pnl_vals))]
        fig.add_trace(go.Scatter(x=dates, y=tot, name="Total Income",
                                 line=dict(color=C["blue"],width=2),
                                 fill="tozeroy", fillcolor="rgba(88,166,255,0.10)"))
        fig.add_trace(go.Scatter(x=dates, y=pnl_vals, name="FIFO Realized P&L",
                                 line=dict(color=C["green"],width=1.5,dash="dash")))
        if div_vals:
            fig.add_trace(go.Scatter(x=dates, y=div_vals, name="Cumulative Dividends",
                                     line=dict(color=C["purple"],width=1.5,dash="dot")))
        fig.add_hline(y=0, line_color=C["muted"], line_width=1, line_dash="dash")
    fig.update_layout(**PLOTLY_LAYOUT,
                      title="Historical P&L — FIFO Realized & Dividend Income",
                      yaxis_tickformat=",.0f",
                      xaxis_tickformat="%b %Y", height=480)
    return html.Div([dcc.Graph(figure=fig)], style={"paddingBottom":"60px"})


def tab_dividends(data):
    pal = [C["blue"],C["green"],C["purple"],C["orange"],C["accent"],"#e91e63"]
    dh_json = data.get("dh","{}"); df_json = data.get("df","{}")

    hist_fig = go.Figure()
    try:
        dh = pd.read_json(dh_json)
        if not dh.empty:
            dh["booking_date"] = pd.to_datetime(dh["booking_date"], errors="coerce")
            dh["net"]          = pd.to_numeric(dh["net"], errors="coerce").fillna(0)
            for i, inst in enumerate(dh["instrument"].unique()):
                m = dh["instrument"]==inst
                hist_fig.add_trace(go.Bar(
                    x=dh[m]["booking_date"], y=dh[m]["net"],
                    name=str(inst)[:24], marker_color=pal[i%len(pal)]))
            hist_fig.update_layout(**PLOTLY_LAYOUT,
                                   title="Dividend Income History (Net After Tax)",
                                   yaxis_tickformat=",.0f", barmode="stack", height=300)
    except Exception:
        pass

    fcast_fig = go.Figure()
    try:
        df = pd.read_json(df_json)
        if not df.empty:
            df["date"]     = pd.to_datetime(df["date"], errors="coerce")
            df["expected"] = pd.to_numeric(df["expected"], errors="coerce")
            roll = df["expected"].rolling(12, min_periods=1).mean()
            fcast_fig.add_trace(go.Bar(x=df["date"], y=df["expected"],
                                       name="Monthly Dividend",
                                       marker_color=C["blue"], opacity=0.7))
            fcast_fig.add_trace(go.Scatter(x=df["date"], y=roll,
                                           name="12-mo Rolling Avg",
                                           line=dict(color=C["orange"],width=2)))
            fcast_fig.update_layout(**PLOTLY_LAYOUT,
                                    title="Expected Monthly Dividend (5Y Forecast, Current Holdings)",
                                    yaxis_tickformat=",.0f", height=300)
    except Exception:
        pass

    return html.Div([
        dcc.Graph(figure=hist_fig),
        html.Hr(style={"borderColor":C["border"]}),
        dcc.Graph(figure=fcast_fig),
    ], style={"paddingBottom":"60px"})


def tab_dca_layout():
    ctrl = dbc.Card(dbc.CardBody(dbc.Row([
        dbc.Col([html.Label("Symbol (yfinance)", style={"fontSize":"11px","color":C["muted"]}),
                 dbc.Input(id="dca-sym", value="SPVIGAKL.CO", size="sm",
                           style={"background":C["card"],"color":C["text"],"border":f"1px solid {C['border']}"})], md=2),
        dbc.Col([html.Label("Monthly (DKK)", style={"fontSize":"11px","color":C["muted"]}),
                 dbc.Input(id="dca-amt", value="1000", type="number", size="sm",
                           style={"background":C["card"],"color":C["text"],"border":f"1px solid {C['border']}"})], md=2),
        dbc.Col([html.Label("Years", style={"fontSize":"11px","color":C["muted"]}),
                 dbc.Input(id="dca-yrs", value="10", type="number", size="sm",
                           style={"background":C["card"],"color":C["text"],"border":f"1px solid {C['border']}"})], md=1),
        dbc.Col([html.Label("Annual Growth %", style={"fontSize":"11px","color":C["muted"]}),
                 dbc.Input(id="dca-growth", value="7.0", type="number", size="sm",
                           style={"background":C["card"],"color":C["text"],"border":f"1px solid {C['border']}"})], md=2),
        dbc.Col([html.Label("Options", style={"fontSize":"11px","color":C["muted"]}),
                 dbc.Checklist(id="dca-opts", options=[{"label":" Reinvest Dividends","value":"ri"}],
                               value=["ri"], inline=True,
                               style={"color":C["text"],"fontSize":"12px"})], md=2),
        dbc.Col([html.Label("\u00a0", style={"fontSize":"11px"}),
                 dbc.Button("▶ Run Forecast", id="dca-btn", color="success",
                            size="sm", className="w-100")], md=2),
    ], className="g-2 align-items-end")), className="mb-3")

    return html.Div([
        ctrl,
        html.Div(id="dca-kpis", className="mb-3"),
        dcc.Loading(html.Div(id="dca-charts"), color=C["blue"]),
    ], style={"paddingBottom":"60px"})


@app.callback(
    Output("dca-kpis","children"),
    Output("dca-charts","children"),
    Input("dca-btn","n_clicks"),
    State("dca-sym","value"), State("dca-amt","value"),
    State("dca-yrs","value"), State("dca-growth","value"),
    State("dca-opts","value"),
    prevent_initial_call=True,
)
def run_dca(n, sym, amt, yrs, growth, opts):
    try:
        sym    = (sym or "SPVIGAKL.CO").strip()
        amt    = float(amt or 1000)
        yrs    = int(yrs or 10)
        growth = float(growth or 7.0)
        ri     = "ri" in (opts or [])
        df     = analytics.dca_forecast(sym, amt, yrs*12, growth, ri)
        fi     = df.iloc[-1]

        def k(title, val, color=C["text"]):
            return dbc.Col(dbc.Card(dbc.CardBody([
                html.P(title, className="kpi-title"),
                html.P(val, className="kpi-value", style={"color":color}),
            ])))

        kpis = dbc.Row([
            k("Final Value",         fmt(fi["market_value"]),       C["blue"]),
            k("Total Contributed",   fmt(fi["cost_basis"]),         C["text"]),
            k("Unrealized Gain",     fmt(fi["unrealized_pnl"]),     C["green"]),
            k("Total Shares",        f"{fi['shares']:.2f} units"),
            k("Monthly Dividend",    fmt(fi["monthly_div"],2),      C["purple"]),
            k("Annual Dividend",     fmt(fi["annual_div"],2),       C["orange"]),
        ], className="g-3")

        val_fig = go.Figure()
        val_fig.add_trace(go.Scatter(x=df["date"], y=df["cost_basis"],
                                     name="Total Invested",
                                     fill="tozeroy", fillcolor="rgba(139,148,158,0.15)",
                                     line=dict(color=C["muted"],dash="dash",width=1.5)))
        val_fig.add_trace(go.Scatter(x=df["date"], y=df["market_value"],
                                     name="Market Value",
                                     fill="tonexty", fillcolor="rgba(88,166,255,0.12)",
                                     line=dict(color=C["blue"],width=2.5)))
        val_fig.update_layout(**PLOTLY_LAYOUT,
                              title=f"DCA: {sym} — {amt:,.0f} DKK/mo × {yrs}y",
                              yaxis_tickformat=",.0f", height=360)

        div_fig = go.Figure()
        div_fig.add_trace(go.Scatter(x=df["date"], y=df["monthly_div"],
                                     name="Monthly Dividend",
                                     fill="tozeroy", fillcolor="rgba(188,140,255,0.15)",
                                     line=dict(color=C["purple"],width=2.5)))
        div_fig.update_layout(**PLOTLY_LAYOUT,
                              title="Projected Monthly Dividend Income Over Time",
                              yaxis_tickformat=",.2f",
                              yaxis_title="DKK / month", height=360)

        charts = dbc.Row([
            dbc.Col(dcc.Graph(figure=val_fig), md=6),
            dbc.Col(dcc.Graph(figure=div_fig), md=6),
        ], className="g-3")
        return kpis, charts
    except Exception as e:
        return html.P(f"Error: {e}", style={"color":C["red"]}), ""


def tab_transactions():
    return html.Div([
        dbc.Row([
            dbc.Col(dbc.Select(id="txn-type", options=[
                {"label":"All types","value":"All"},
                {"label":"Handel (Trades)","value":"Handel"},
                {"label":"Kontantoverførsel","value":"Kontantoverførsel"},
                {"label":"Corporate action","value":"Corporate action"},
                {"label":"Kontantbeløb","value":"Kontantbeløb"},
                {"label":"Korrigering af handel","value":"Korrigering af handel"},
            ], value="All",
            style={"background":C["card"],"color":C["text"],
                   "border":f"1px solid {C['border']}","fontSize":"12px"}), md=3),
            dbc.Col(dbc.Input(id="txn-search", placeholder="Search…", size="sm",
                              style={"background":C["card"],"color":C["text"],
                                     "border":f"1px solid {C['border']}"}), md=4),
        ], className="g-2 mb-3"),
        html.Div(id="txn-table"),
    ], style={"paddingBottom":"60px"})


@app.callback(
    Output("txn-table","children"),
    Input("txn-type","value"),
    Input("txn-search","value"),
    Input("store","data"),
)
def update_txn(ftype, search, data):
    q  = ("SELECT trade_date,account_id,transaction_type,event,"
          "       amount,currency,instrument,symbol,comment "
          "FROM transactions")
    pr = []
    if ftype and ftype != "All":
        q += " WHERE transaction_type=?"; pr.append(ftype)
    q += " ORDER BY trade_date DESC LIMIT 500"
    df = db.query(q, pr)
    if df.empty:
        return html.P("No transactions.", style={"color":C["muted"]})
    if search:
        s = search.lower()
        df = df[df.apply(lambda r: any(s in str(v).lower() for v in r), axis=1)]
    tbl = dash_table.DataTable(
        data=df.to_dict("records"),
        columns=[{"name":c.replace("_"," ").title(),"id":c} for c in df.columns],
        style_table={"overflowX":"auto"},
        style_header={"background":C["panel"],"color":C["text"],"fontWeight":"bold",
                      "border":f"1px solid {C['border']}","fontSize":"11px"},
        style_cell={"background":C["card"],"color":C["text"],
                    "border":f"1px solid {C['border']}","fontSize":"11px",
                    "padding":"6px 10px"},
        style_cell_conditional=[
            {"if":{"column_id":"instrument"},"minWidth":"180px"},
            {"if":{"column_id":"event"},"minWidth":"200px"},
            {"if":{"column_id":"amount"},"textAlign":"right"},
        ],
        sort_action="native", filter_action="native",
        page_size=25, page_action="native",
    )
    return tbl


# ── Helpers ───────────────────────────────────────────────────────────────────
def _load_pos(data):
    try:
        j = data.get("pos","{}") or "{}"
        df = pd.read_json(j)
        return df if not df.empty else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


# ═══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    print(f"[Portfolio Tracker] Starting at http://127.0.0.1:{PORT}")
    # Open browser after short delay to let server start
    threading.Timer(1.5, lambda: webbrowser.open(f"http://127.0.0.1:{PORT}")).start()
    app.run(debug=False, port=PORT, host="127.0.0.1")
