from io import BytesIO
import streamlit as st
import pandas as pd
import yfinance as yf
from datetime import datetime, date, timedelta, timezone
import os
import html as html_lib
import re

def detect_mobile():
    """Phone detection from the browser's User-Agent. Add ?view=mobile or ?view=desktop
    to the web address to force a layout."""
    try:
        forced = st.query_params.get("view")
        if forced == "mobile":
            return True
        if forced == "desktop":
            return False
        ua = st.context.headers.get("User-Agent", "") or ""
        return bool(re.search(r"Mobile|Android|iPhone|iPod", ua, re.I))
    except Exception:
        return False

IS_MOBILE = detect_mobile()

st.set_page_config(page_title="Equity Portfolio Dashboard", layout="wide",
                   initial_sidebar_state="collapsed" if IS_MOBILE else "expanded")

EXCEL_FILE = "Equity_Portfolio_Dashboard.xlsx"
SL_COLS = ['TYPE', 'Stock', 'Buy_Date', 'Buy_Price', 'SL_Price']
DATABASE_URL = os.environ.get("DATABASE_URL", "")   # set on Render -> trailing stop-losses live in Postgres
PASSWORD = os.environ.get("PORTFOLIO_PASSWORD", "admin")  # override via env var in production

# --- AUTHENTICATION ---
def check_password():
    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = False

    if not st.session_state["authenticated"]:
        st.title("🔒 Portfolio Access")
        pwd = st.text_input("Enter Password", type="password")
        if st.button("Login"):
            if pwd == PASSWORD:
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("Incorrect password.")
        return False
    return True

if not check_password():
    st.stop()

st.markdown(
    "<style>"
    ".kpi-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin:4px 0 8px 0;}"
    ".kpi-grid.sm{grid-template-columns:repeat(auto-fit,minmax(105px,1fr));}"
    ".kpi-grid.narrow{grid-template-columns:repeat(auto-fit,minmax(125px,175px));justify-content:center;}"
    ".kpi-grid.narrow .kpi{text-align:center;}"
    "[class*='st-key-hp_']{display:none !important;}"
    "div[data-testid='stElementContainer']:has(iframe[height='0']){display:none;}"
    "a.stk-link{color:#2f80ed !important;text-decoration:underline;cursor:pointer;font-weight:600;}"
    "@media(max-width:640px){.kpi-grid.narrow{grid-template-columns:repeat(3,1fr);gap:5px;}.kpi-grid.narrow .kpi{padding:6px 4px;}.kpi-grid.narrow .kpi-l{font-size:10px;}.kpi-grid.narrow .kpi-v{font-size:.9rem;}}"
    ".kpi{border:1px solid rgba(128,128,128,.30);border-radius:10px;padding:8px 10px;}"
    ".kpi-l{font-size:12px;opacity:.7;}"
    ".kpi-v{font-size:1.2rem;font-weight:700;line-height:1.3;}"
    ".kpi-s{font-size:12px;font-weight:600;}"
    ".mc{border:1px solid rgba(128,128,128,.35);border-radius:10px;padding:8px 10px;margin:6px 0;}"
    ".mc.tot{border-width:2px;}"
    ".mc-h{display:flex;justify-content:space-between;align-items:baseline;font-weight:700;font-size:15px;}"
    ".mc-h small{font-weight:600;opacity:.75;font-size:11px;margin-left:6px;}"
    ".mc-g{display:grid;grid-template-columns:1fr 1fr;gap:2px 12px;font-size:12.5px;margin-top:4px;}"
    ".mc-g span{opacity:.65;}"
    ".mc-g b{font-weight:600;}"
    ".cmp-wrap{-webkit-overflow-scrolling:touch;}"
    "@media (max-width:640px){"
    ".block-container,[data-testid='stMainBlockContainer']{padding:4.5rem 0.6rem 3rem 0.6rem !important;}"
    "h2{font-size:1.35rem !important;}h3{font-size:1.2rem !important;}h4{font-size:1.05rem !important;}"
    "[data-testid='stVerticalBlock']{gap:0.5rem !important;}"
    "}"
    "</style>",
    unsafe_allow_html=True
)

# --- DATA LOADING AND SAVING ---
def _load_data_xlsx():
    if os.path.exists(EXCEL_FILE):
        tb = pd.read_excel(EXCEL_FILE, sheet_name="Trade_Book")
        tb = tb.loc[:, ~tb.columns.str.contains('^Unnamed')].dropna(subset=['Stock'])

        try:
            co = pd.read_excel(EXCEL_FILE, sheet_name="CMP_Override")
            co = co.dropna(subset=['Stock'])
        except Exception:
            co = pd.DataFrame(columns=['Stock', 'Manual CMP', 'Note'])
    else:
        tb = pd.DataFrame(columns=['TYPE', 'Stock', 'Date of Trxn', 'Price', 'Unit', 'Amount'])
        co = pd.DataFrame(columns=['Stock', 'Manual CMP', 'Note'])
    if 'Account' not in tb.columns:
        tb['Account'] = None
    return tb, co

def _db_write_trades(cur, tb, co):
    """Replace-all write of the Trade Book and CMP overrides (single user, inside one transaction)."""
    cur.execute("DELETE FROM trades")
    rows = []
    for _, r in tb.iterrows():
        d = pd.to_datetime(r['Date of Trxn']).strftime('%Y-%m-%d')
        acct = r.get('Account') if 'Account' in tb.columns else None
        acct = None if (acct is None or pd.isna(acct) or str(acct).strip() == '') else str(acct).strip()
        rows.append((str(r['TYPE']).strip().upper(), str(r['Stock']).strip(), d, float(r['Price']), float(r['Unit']), acct))
    if rows:
        cur.executemany("INSERT INTO trades (type, stock, trade_date, price, unit, account) VALUES (%s,%s,%s,%s,%s,%s)", rows)
    cur.execute("DELETE FROM cmp_override")
    crow = []
    for _, r in co.iterrows():
        if pd.isna(r.get('Stock')) or pd.isna(r.get('Manual CMP')):
            continue
        note = r.get('Note')
        crow.append((str(r['Stock']).strip(), float(r['Manual CMP']), None if pd.isna(note) else str(note)))
    if crow:
        cur.executemany("INSERT INTO cmp_override (stock, manual_cmp, note) VALUES (%s,%s,%s)", crow)

@st.cache_data(ttl=600)
def load_data():
    if DATABASE_URL:
        try:
            db_init()
            with db_connect() as conn, conn.cursor() as cur:
                cur.execute("SELECT type, stock, trade_date, price::float, unit::float, account FROM trades ORDER BY id")
                tb = pd.DataFrame(cur.fetchall(), columns=['TYPE', 'Stock', 'Date of Trxn', 'Price', 'Unit', 'Account'])
                cur.execute("SELECT stock, manual_cmp::float, note FROM cmp_override ORDER BY id")
                co = pd.DataFrame(cur.fetchall(), columns=['Stock', 'Manual CMP', 'Note'])
        except Exception as exc:
            st.error(f"Could not read the trade database: {exc}")
            st.stop()
        tb['Date of Trxn'] = pd.to_datetime(tb['Date of Trxn'])
        if len(tb) and (tb['Unit'] % 1 == 0).all():
            tb['Unit'] = tb['Unit'].astype('int64')
        tb['Amount'] = tb['Price'] * tb['Unit']
        return tb, co
    return _load_data_xlsx()

# ---- trailing stop-loss ("Shaktiman", tranche 4+): Postgres when DATABASE_URL is set, else the xlsx ----
def db_connect():
    import psycopg2
    return psycopg2.connect(DATABASE_URL, connect_timeout=10)

@st.cache_resource
def db_init():
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("""CREATE TABLE IF NOT EXISTS manual_sl (
            type text NOT NULL, stock text NOT NULL, buy_date text NOT NULL, buy_price numeric(14,2) NOT NULL,
            sl_price numeric(14,2) NOT NULL, updated_at timestamptz NOT NULL DEFAULT now(),
            PRIMARY KEY (type, stock, buy_date, buy_price))""")
        cur.execute("""CREATE TABLE IF NOT EXISTS manual_sl_history (
            id serial PRIMARY KEY, type text NOT NULL, stock text NOT NULL, buy_date text NOT NULL,
            buy_price numeric(14,2) NOT NULL, sl_price numeric(14,2) NOT NULL,
            changed_at timestamptz NOT NULL DEFAULT now())""")
        cur.execute("""CREATE TABLE IF NOT EXISTS trades (
            id serial PRIMARY KEY, type text NOT NULL, stock text NOT NULL, trade_date text NOT NULL,
            price numeric(14,4) NOT NULL, unit numeric(14,4) NOT NULL)""")
        cur.execute("ALTER TABLE trades ADD COLUMN IF NOT EXISTS account text")
        cur.execute("""CREATE TABLE IF NOT EXISTS cmp_override (
            id serial PRIMARY KEY, stock text NOT NULL, manual_cmp numeric(14,4) NOT NULL, note text)""")
        cur.execute("CREATE TABLE IF NOT EXISTS app_meta (key text PRIMARY KEY, value text)")
        cur.execute("""CREATE TABLE IF NOT EXISTS tranche_plan (
            type text NOT NULL, stock text NOT NULL, target_pct numeric(5,2) NOT NULL, n_tranches int NOT NULL,
            updated_at timestamptz NOT NULL DEFAULT now(), PRIMARY KEY (type, stock))""")
        cur.execute("""CREATE TABLE IF NOT EXISTS weekly_unrealized (
            friday date NOT NULL, type text NOT NULL, stock text NOT NULL, units numeric(14,4) NOT NULL,
            cost numeric(14,2) NOT NULL, close_price numeric(14,4) NOT NULL, unrealized numeric(14,2) NOT NULL,
            saved_at timestamptz NOT NULL DEFAULT now(), PRIMARY KEY (friday, type, stock))""")
        cur.execute("SELECT 1 FROM app_meta WHERE key='trades_seeded'")
        if cur.fetchone() is None:   # first run: copy the Trade Book from the repo's xlsx once
            tb, co = _load_data_xlsx()
            _db_write_trades(cur, tb, co)
            cur.execute("INSERT INTO app_meta (key, value) VALUES ('trades_seeded', now()::text)")
        cur.execute("SELECT 1 FROM app_meta WHERE key='kabra_sale_added'")
        if cur.fetchone() is None:   # one-time: KABRAEXTRU sale of 23-Oct-2026 that was missing from the app
            cur.execute("SELECT 1 FROM trades WHERE stock='KABRAEXTRU' AND trade_date='2026-10-23' AND unit<0")
            if cur.fetchone() is None:
                cur.execute("INSERT INTO trades (type, stock, trade_date, price, unit) VALUES ('SATELLITE','KABRAEXTRU','2026-10-23',678.10,-37)")
            cur.execute("INSERT INTO app_meta (key, value) VALUES ('kabra_sale_added', now()::text)")
        cur.execute("""CREATE TABLE IF NOT EXISTS cash_entries (
            id serial PRIMARY KEY, account text NOT NULL, kind text NOT NULL, entry_date date, label text,
            amount numeric(14,2) NOT NULL)""")
        cur.execute("""CREATE TABLE IF NOT EXISTS account_cash (
            account text PRIMARY KEY, cash_balance numeric(14,2) NOT NULL, updated_at timestamptz NOT NULL DEFAULT now())""")
        cur.execute("SELECT 1 FROM app_meta WHERE key='cashflow_seeded'")
        if cur.fetchone() is None:   # first run: load the two accounts' history supplied by the user, once
            for acct, kind, d, amt in CASH_SEED_DATED:
                cur.execute("INSERT INTO cash_entries (account, kind, entry_date, amount) VALUES (%s,%s,%s,%s)",
                            (acct, kind, d, amt))
            for acct, label, amt in CASH_SEED_CHARGES:
                cur.execute("INSERT INTO cash_entries (account, kind, label, amount) VALUES (%s,'CHARGE',%s,%s)",
                            (acct, label, amt))
            for acct, amt in CASH_SEED_BALANCE.items():
                cur.execute("INSERT INTO account_cash (account, cash_balance) VALUES (%s,%s)", (acct, amt))
            cur.execute("INSERT INTO app_meta (key, value) VALUES ('cashflow_seeded', now()::text)")
    return True

ACCOUNTS = ["YWA415", "JAE735"]
# one-time starting data (from the user's sheet): (account, kind, date, amount)
_YWA_DEP = [("2025-06-24", 70000), ("2025-07-28", 10000), ("2025-09-03", 20000), ("2025-09-22", 10000),
            ("2025-10-06", 10000), ("2025-10-21", 20000), ("2025-11-03", 5000), ("2025-12-15", 10000),
            ("2025-12-26", 15000), ("2026-01-20", 50000), ("2026-04-20", 45000), ("2026-05-08", 40000),
            ("2026-05-22", 30000), ("2026-06-05", 20000), ("2026-06-29", 20000), ("2026-08-21", 50000)]
_YWA_BACK = [("2025-10-03", 85), ("2026-01-02", 4371), ("2026-04-18", 12627)]
_JAE_DEP = [("2025-09-26", 1000), ("2025-10-10", 25000), ("2025-10-21", 35000), ("2025-11-21", 50000),
            ("2025-11-28", 2000), ("2025-12-18", 7000), ("2026-02-09", 30000), ("2026-04-17", 70000),
            ("2026-05-15", 30000), ("2026-08-17", 50000)]
_JAE_BACK = [("2025-10-03", 911), ("2026-01-02", 6979)]
CASH_SEED_DATED = ([("YWA415", "DEPOSIT", d, v) for d, v in _YWA_DEP] + [("YWA415", "TRANSFER_BACK", d, v) for d, v in _YWA_BACK] +
                   [("JAE735", "DEPOSIT", d, v) for d, v in _JAE_DEP] + [("JAE735", "TRANSFER_BACK", d, v) for d, v in _JAE_BACK])
CASH_SEED_CHARGES = [("YWA415", "2025-26", 1490), ("YWA415", "2026-27", 1112),
                     ("JAE735", "2025-26", 719), ("JAE735", "2026-27", 943)]
CASH_SEED_BALANCE = {"YWA415": 18651, "JAE735": 10684}

@st.cache_data(ttl=600)
def load_cash():
    """(entries, balances) for the Cash Flow page. Needs the database."""
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, account, kind, entry_date, label, amount::float FROM cash_entries ORDER BY entry_date NULLS LAST, id")
        ent = pd.DataFrame(cur.fetchall(), columns=['id', 'account', 'kind', 'date', 'label', 'amount'])
        cur.execute("SELECT account, cash_balance::float FROM account_cash")
        bal = dict(cur.fetchall())
    ent['date'] = pd.to_datetime(ent['date'])
    return ent, bal

def cash_add_entry(account, kind, d, amount, label=None):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("INSERT INTO cash_entries (account, kind, entry_date, label, amount) VALUES (%s,%s,%s,%s,%s)", (account, kind, d, label, amount))
    load_cash.clear()

def cash_delete_entry(entry_id):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("DELETE FROM cash_entries WHERE id=%s", (int(entry_id),))
    load_cash.clear()

def cash_set_charge(account, label, amount, kind='CHARGE'):
    """One figure per account, charge head and financial year: update it if it exists, else add it.
    kind 'CHARGE' = Statutory & Broker Charges, 'DP_CHARGE' = DP Charges."""
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("UPDATE cash_entries SET amount=%s WHERE account=%s AND kind=%s AND label=%s", (amount, account, kind, label))
        if cur.rowcount == 0:
            cur.execute("INSERT INTO cash_entries (account, kind, label, amount) VALUES (%s,%s,%s,%s)", (account, kind, label, amount))
    load_cash.clear()

def cash_get_override():
    """(exposed, equity_value) typed in by the user, or None to use the app's own holdings."""
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("SELECT key, value FROM app_meta WHERE key IN ('cf_exposed', 'cf_equity')")
        d = dict(cur.fetchall())
    return (float(d['cf_exposed']), float(d['cf_equity'])) if 'cf_exposed' in d and 'cf_equity' in d else None

def cash_set_override(exposed, equity):
    """Pass None to go back to the app's holdings."""
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("DELETE FROM app_meta WHERE key IN ('cf_exposed', 'cf_equity')")
        if exposed is not None:
            cur.execute("INSERT INTO app_meta (key, value) VALUES ('cf_exposed', %s), ('cf_equity', %s)", (str(exposed), str(equity)))

def cash_set_balance(account, amount):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("""INSERT INTO account_cash (account, cash_balance) VALUES (%s,%s)
                       ON CONFLICT (account) DO UPDATE SET cash_balance=EXCLUDED.cash_balance, updated_at=now()""", (account, amount))
    load_cash.clear()

@st.cache_data(ttl=600)
def load_manual_sl():
    if DATABASE_URL:
        try:
            db_init()
            with db_connect() as conn, conn.cursor() as cur:
                cur.execute("SELECT type, stock, buy_date, buy_price::float, sl_price::float FROM manual_sl")
                return pd.DataFrame(cur.fetchall(), columns=SL_COLS)
        except Exception as exc:
            st.error(f"Could not read the stop-loss database: {exc}")
            return pd.DataFrame(columns=SL_COLS)
    try:
        sl = pd.read_excel(EXCEL_FILE, sheet_name="Manual_SL")
        return sl.dropna(subset=['Stock'])
    except Exception:
        return pd.DataFrame(columns=SL_COLS)

def save_manual_sl(sel_type, sel_stock, entries):
    """entries = {(buy_date, buy_price): sl_price}; a price of 0 clears that tranche's stop-loss.
    Postgres: upsert + append a history row whenever the value actually changes."""
    if DATABASE_URL:
        db_init()
        with db_connect() as conn, conn.cursor() as cur:
            for (d, p), v in entries.items():
                cur.execute("SELECT sl_price::float FROM manual_sl WHERE type=%s AND stock=%s AND buy_date=%s AND buy_price=%s",
                            (sel_type, sel_stock, d, p))
                row = cur.fetchone()
                old = row[0] if row else 0.0
                if abs(old - v) < 0.005:
                    continue
                if v > 0:
                    cur.execute("""INSERT INTO manual_sl (type, stock, buy_date, buy_price, sl_price) VALUES (%s,%s,%s,%s,%s)
                                   ON CONFLICT (type, stock, buy_date, buy_price)
                                   DO UPDATE SET sl_price = EXCLUDED.sl_price, updated_at = now()""",
                                (sel_type, sel_stock, d, p, v))
                else:
                    cur.execute("DELETE FROM manual_sl WHERE type=%s AND stock=%s AND buy_date=%s AND buy_price=%s",
                                (sel_type, sel_stock, d, p))
                cur.execute("INSERT INTO manual_sl_history (type, stock, buy_date, buy_price, sl_price) VALUES (%s,%s,%s,%s,%s)",
                            (sel_type, sel_stock, d, p, v))
        load_manual_sl.clear()
        return
    # fallback: keep it in the xlsx (resets whenever the app is redeployed)
    cur_sl = load_manual_sl()
    if cur_sl.empty:
        keep = cur_sl
    else:
        hit = cur_sl.apply(lambda x: x['TYPE'] == sel_type and x['Stock'] == sel_stock and
                           (str(x['Buy_Date'])[:10], round(float(x['Buy_Price']), 2)) in entries, axis=1)
        keep = cur_sl[~hit]
    add = pd.DataFrame([{'TYPE': sel_type, 'Stock': sel_stock, 'Buy_Date': d, 'Buy_Price': p, 'SL_Price': v}
                        for (d, p), v in entries.items() if v > 0], columns=SL_COLS)
    save_data(trades_df, overrides_df, pd.concat([keep, add], ignore_index=True))

@st.cache_data(ttl=600)
def load_sl_history(sel_type, sel_stock):
    if not DATABASE_URL:
        return pd.DataFrame()
    try:
        db_init()
        with db_connect() as conn, conn.cursor() as cur:
            cur.execute("""SELECT changed_at, buy_date, buy_price::float, sl_price::float FROM manual_sl_history
                           WHERE type=%s AND stock=%s ORDER BY changed_at DESC, id DESC LIMIT 100""", (sel_type, sel_stock))
            return pd.DataFrame(cur.fetchall(), columns=['changed_at', 'buy_date', 'buy_price', 'sl_price'])
    except Exception:
        return pd.DataFrame()

def save_data(tb_df, co_df, sl_df=None):
    if DATABASE_URL:   # trades + CMP overrides live in Postgres (survive redeploys)
        db_init()
        with db_connect() as conn, conn.cursor() as cur:
            _db_write_trades(cur, tb_df, co_df)
        st.cache_data.clear()
        return
    with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl') as writer:
        tb_df.to_excel(writer, sheet_name="Trade_Book", index=False)
        co_df.to_excel(writer, sheet_name="CMP_Override", index=False)
        (sl_df if sl_df is not None else load_manual_sl()).to_excel(writer, sheet_name="Manual_SL", index=False)
    st.cache_data.clear()

def rekey_manual_sl(old, new):
    """A buy trade was edited: carry its manual stop-loss to the new (type, stock, date, price) key.
    old/new = (type, stock, 'YYYY-MM-DD', price)."""
    if old == new:
        return
    if DATABASE_URL:
        db_init()
        with db_connect() as conn, conn.cursor() as cur:
            cur.execute("""UPDATE manual_sl SET type=%s, stock=%s, buy_date=%s, buy_price=%s, updated_at=now()
                           WHERE type=%s AND stock=%s AND buy_date=%s AND buy_price=%s""", (*new, *old))
        load_manual_sl.clear()
        return
    cur_sl = load_manual_sl()
    if cur_sl.empty:
        return
    hit = cur_sl.apply(lambda x: (x['TYPE'], x['Stock'], str(x['Buy_Date'])[:10], round(float(x['Buy_Price']), 2)) == old, axis=1)
    if hit.any():
        cur_sl = cur_sl.copy()
        cur_sl.loc[hit, ['TYPE', 'Stock', 'Buy_Date', 'Buy_Price']] = [new[0], new[1], new[2], new[3]]
        save_data(trades_df, overrides_df, cur_sl)

def move_stock_type(tb_df, co_df, stock, src, dst):
    """Re-mark a stock from src to dst (CORE <-> SATELLITE): no transaction is added, the stock's trades
    just carry the new Type. Its manual stop-losses, SL history and weekly snapshots follow. Returns the number of trades changed."""
    mask = (tb_df['TYPE'].astype(str).str.strip().str.upper() == src) & (tb_df['Stock'].astype(str).str.strip() == stock)
    n = int(mask.sum())
    if n == 0:
        return 0
    upd = tb_df.copy()
    upd.loc[mask, 'TYPE'] = dst
    if DATABASE_URL:
        save_data(upd, co_df)
        with db_connect() as conn, conn.cursor() as cur:
            cur.execute("UPDATE manual_sl SET type=%s, updated_at=now() WHERE type=%s AND stock=%s", (dst, src, stock))
            cur.execute("UPDATE manual_sl_history SET type=%s WHERE type=%s AND stock=%s", (dst, src, stock))
            cur.execute("UPDATE weekly_unrealized SET type=%s WHERE type=%s AND stock=%s", (dst, src, stock))
        load_manual_sl.clear()
    else:
        sl = load_manual_sl().copy()
        if not sl.empty:
            sl.loc[(sl['TYPE'].astype(str).str.upper() == src) & (sl['Stock'] == stock), 'TYPE'] = dst
        save_data(upd, co_df, sl)
    return n

trades_df, overrides_df = load_data()
manual_sl_df = load_manual_sl()

# --- LIVE PRICE FETCHING ENGINE ---
# stocks whose Yahoo Finance symbol is not simply <NAME>.NS (NSE itself is only on Yahoo as NSE.BO)
YF_SYMBOL_ALIAS = {"NSE": "NSE.BO"}

def to_yf_symbol(ticker: str) -> str:
    """Normalize a stock name to a yfinance-compatible NSE symbol.
    Strips an 'NSE:' prefix if present (used elsewhere for GOOGLEFINANCE-style
    references) and appends '.NS' if not already present."""
    t = ticker.strip().upper()
    if t.startswith("NSE:"):
        t = t[len("NSE:"):]
    if t in YF_SYMBOL_ALIAS:
        return YF_SYMBOL_ALIAS[t]
    if not t.endswith(".NS"):
        t = f"{t}.NS"
    return t

@st.cache_data(ttl=1800, show_spinner=False)
def ema_cross_up(stocks):
    """{stock: True} when the weekly 9 EMA has just crossed above the weekly 21 EMA from below (latest weekly close)."""
    out = {}
    for stk in stocks:
        try:
            h = yf.Ticker(to_yf_symbol(stk)).history(period="4y")['Close'].dropna()
            idx = pd.to_datetime(h.index)
            if getattr(idx, 'tz', None) is not None:
                idx = idx.tz_localize(None)
            h.index = idx
            h = h.resample('W-FRI').last().dropna()      # weekly closes (the running week counts as the latest bar)
            if len(h) < 30:
                continue
            e9, e21 = h.ewm(span=9, adjust=False).mean(), h.ewm(span=21, adjust=False).mean()
            if e9.iloc[-2] <= e21.iloc[-2] and e9.iloc[-1] > e21.iloc[-1]:
                out[stk] = True
        except Exception:
            pass
    return out

@st.cache_data(ttl=1800, show_spinner=False)
def daily_closes(stock):
    """10 years of daily closes, shared by the range-bound and support/resistance checks. Raises when Yahoo gives nothing,
    so a failed (rate-limited) fetch is never cached and is retried on the next refresh."""
    import time
    for attempt in range(3):
        try:
            h = yf.Ticker(to_yf_symbol(stock)).history(period="10y")['Close'].dropna()
            if len(h):
                idx = pd.to_datetime(h.index)
                if getattr(idx, 'tz', None) is not None:
                    idx = idx.tz_localize(None)
                h.index = idx
                return h
        except Exception:
            pass
        time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"no price history for {stock}")

def _closed_candles(stock, freq):
    """Closes at the timeframe's candle ends, leaving out the candle that is still running."""
    h = daily_closes(stock).resample(freq).last().dropna()
    if len(h) and h.index[-1].date() >= ist_now().date():
        h = h.iloc[:-1]
    return h

def _safe_many(fn, stocks, ptype):
    """Run fn(stock, ptype) for each stock a few at a time; a stock that fails comes back as None."""
    from concurrent.futures import ThreadPoolExecutor
    def one(x):
        try:
            return fn(x, ptype)
        except Exception:
            return None
    with ThreadPoolExecutor(max_workers=3) as ex:
        return dict(zip(stocks, ex.map(one, stocks)))

# ---- Range-bound detector: closing prices only (wicks ignored), completed candles only ----
# Core uses monthly closes, Satellite uses weekly closes. Change these numbers to tune the flag.
RANGE_CFG = {
    "CORE":      {"freq": "ME",    "unit": "mo", "label": "monthly", "min_n": 6, "max_width": 0.28, "lookback": 36, "touch": 0.15},
    "SATELLITE": {"freq": "W-FRI", "unit": "wk", "label": "weekly",  "min_n": 8, "max_width": 0.14, "lookback": 52, "touch": 0.15},
}

def _range_analyse(closes, cfg, now=None):
    """closes: completed-candle closes (oldest first). Tries the longest recent run of closes first, then shorter ones,
    and returns the first that is inside a band no wider than max_width AND has: enough closes, tops and bottoms each
    touched twice, no drift, and a flat tangled 9/21 EMA. If none passes, says why the longest candidate failed."""
    c = [float(x) for x in closes if x == x]
    if len(c) < cfg["min_n"]:
        return {"flag": False, "reason": "not enough history"}
    s = pd.Series(c)
    e9, e21 = s.ewm(span=9, adjust=False).mean(), s.ewm(span=21, adjust=False).mean()
    first_fail = None
    for n in range(min(cfg["lookback"], len(c)), cfg["min_n"] - 1, -1):
        w = c[-n:]
        lo, hi = min(w), max(w)
        if lo <= 0 or (hi - lo) / lo > cfg["max_width"]:
            continue
        width, height = (hi - lo) / lo, hi - lo
        zone = height * cfg["touch"]
        def clusters(test):
            k, prev = 0, False
            for x in w:
                t = test(x)
                if t and not prev:
                    k += 1
                prev = t
            return k
        tops, bots = clusters(lambda x: x >= hi - zone), clusters(lambda x: x <= lo + zone)
        half = n // 2
        drift = abs(sum(w[half:]) / len(w[half:]) - sum(w[:half]) / len(w[:half])) / height if height else 0
        ema_gap = abs(e9.iloc[-1] - e21.iloc[-1]) / e21.iloc[-1]
        ema_slope = abs(e21.iloc[-1] - e21.iloc[-n]) / e21.iloc[-n]
        out = {"flag": True, "n": n, "top": hi, "bottom": lo, "width": width, "tops": tops, "bots": bots, "reason": ""}
        if tops < 2 or bots < 2:
            out.update(flag=False, reason=f"only {tops} top / {bots} bottom touches (need 2 each)")
        elif drift > 0.5:
            out.update(flag=False, reason="closes are drifting up or down inside the band")
        elif ema_gap > 0.35 * width or ema_slope > 0.5 * width:
            out.update(flag=False, reason="9/21 EMA are not flat and tangled")
        if out["flag"]:
            return out
        first_fail = first_fail or out
    if first_fail:
        return first_fail
    w = c[-cfg["min_n"]:]
    lo, hi = min(w), max(w)
    return {"flag": False, "reason": f"last {cfg['min_n']} closes span {(hi - lo) / lo:.0%}, wider than the {cfg['max_width']:.0%} limit",
            "top": hi, "bottom": lo}

@st.cache_data(ttl=1800, show_spinner=False)
def range_status(stock, ptype):
    """Range-bound status of one stock on its own timeframe (monthly for CORE, weekly for SATELLITE). Raises if no prices."""
    cfg = RANGE_CFG.get(ptype, RANGE_CFG["CORE"])
    return _range_analyse(_closed_candles(stock, cfg["freq"]).tolist(), cfg)

def range_status_many(stocks, ptype):
    return _safe_many(range_status, stocks, ptype)

# ---- Support & resistance: swing points on closing prices (Core = monthly, Satellite = weekly) ----
SR_CFG = {
    "CORE":      {"freq": "ME",    "label": "monthly", "k": 2, "tol": 0.03, "bars": 60,  "year": 12},
    "SATELLITE": {"freq": "W-FRI", "label": "weekly",  "k": 3, "tol": 0.02, "bars": 104, "year": 52},
}

def _sr_compute(dates, closes, cfg):
    """Levels = swing highs and swing lows of the closes (a close at least as high/low as the k closes either side),
    merged when within tol of each other; strength = number of swings merged. 21 EMA and the 1-year highest/lowest
    close are added as reference levels (tagged). Returns a list of {price, touches, last, tag}."""
    c = [float(x) for x in closes]
    n = len(c)
    if n < max(cfg["year"], 12):
        return []
    k = cfg["k"]
    e21 = float(pd.Series(c).ewm(span=21, adjust=False).mean().iloc[-1])
    start = max(0, n - cfg["bars"])
    pts = []
    for i in range(max(k, start), n - k):
        w = c[i - k:i + k + 1]
        if c[i] >= max(w) or c[i] <= min(w):
            pts.append((c[i], dates[i]))
    pts.sort()
    levels, cur = [], []
    for pr, dt in pts:
        if cur and abs(pr - sum(x[0] for x in cur) / len(cur)) / (sum(x[0] for x in cur) / len(cur)) > cfg["tol"]:
            levels.append(cur); cur = []
        cur.append((pr, dt))
    if cur:
        levels.append(cur)
    out = [{"price": sum(x[0] for x in g) / len(g), "touches": len(g), "last": max(x[1] for x in g), "tag": ""} for g in levels]
    yr = c[-cfg["year"]:]
    for pr, tag in ((e21, "21 EMA"), (max(yr), "1Y high close"), (min(yr), "1Y low close")):
        near = [l for l in out if abs(l["price"] - pr) / pr <= cfg["tol"]]
        if near:
            m = min(near, key=lambda l: abs(l["price"] - pr))
            m["tag"] = (m["tag"] + " · " if m["tag"] else "") + tag
        else:
            out.append({"price": pr, "touches": 0, "last": None, "tag": tag})
    return sorted(out, key=lambda l: l["price"])

@st.cache_data(ttl=1800, show_spinner=False)
def sr_levels(stock, ptype):
    cfg = SR_CFG.get(ptype, SR_CFG["CORE"])
    h = _closed_candles(stock, cfg["freq"])
    return _sr_compute([d.date() for d in h.index], h.tolist(), cfg)

def sr_levels_many(stocks, ptype):
    return _safe_many(sr_levels, stocks, ptype)

def sr_split(levels, cmp_price, n=2):
    """(supports nearest-first, resistances nearest-first) around the CMP."""
    sup = sorted([l for l in levels if l["price"] < cmp_price], key=lambda l: -l["price"])[:n]
    res = sorted([l for l in levels if l["price"] > cmp_price], key=lambda l: l["price"])[:n]
    return sup, res

def sr_cell(l, cmp_price, color):
    t = f"{l['touches']}×" if l['touches'] else ""
    parts = [x for x in (t, l['tag']) if x]
    pct = (l['price'] - cmp_price) / cmp_price
    return (f"{money(l['price'])} · {' · '.join(parts)} · {pct:+.1%}" if parts else f"{money(l['price'])} · {pct:+.1%}", color)

def _valid(x):
    return x is not None and not pd.isna(x)

@st.cache_data(ttl=300)
def fetch_live_prices(tickers, overrides_df):
    """Returns (price_map, prev_close_map). prev_close is yesterday's closing price
    (same idea as GOOGLEFINANCE 'closeyest'); None when it cannot be fetched."""
    price_map = {}
    prev_map = {}
    manual_map = {}
    if not overrides_df.empty:
        manual_map = dict(zip(overrides_df['Stock'], overrides_df['Manual CMP']))

    for ticker in tickers:
        price, prev = None, None
        try:
            stock_data = yf.Ticker(to_yf_symbol(ticker))
            try:
                fast_info = stock_data.fast_info
                price = fast_info.last_price
                prev = getattr(fast_info, 'previous_close', None)
            except Exception:
                pass

            if not _valid(price) or not _valid(prev):
                try:
                    closes = stock_data.history(period="5d")['Close'].dropna()
                    if not closes.empty:
                        if not _valid(price):
                            price = closes.iloc[-1]
                        if not _valid(prev) and len(closes) >= 2:
                            prev = closes.iloc[-2]
                except Exception:
                    pass
        except Exception:
            pass

        if ticker in manual_map and pd.notna(manual_map[ticker]):
            price = manual_map[ticker]

        price_map[ticker] = float(price) if _valid(price) else 0.0
        prev_map[ticker] = float(prev) if _valid(prev) else None

    return price_map, prev_map

# --- FIFO CALCULATOR ENGINE ---
def compute_portfolio(df, overrides_df, cash_base=None):
    if df.empty:
        return pd.DataFrame(), pd.DataFrame()

    df['Date of Trxn'] = pd.to_datetime(df['Date of Trxn'])
    df = df.sort_values(by='Date of Trxn', kind='stable').copy()

    unique_tickers = df['Stock'].unique().tolist()
    live_prices, prev_closes = fetch_live_prices(unique_tickers, overrides_df)

    inventory = {}
    realized_pl = {}

    for _, row in df.iterrows():
        stk = str(row['Stock']).strip().upper()
        ptype = str(row['TYPE']).strip().upper()
        key = (ptype, stk)
        qty = float(row['Unit'])
        price = float(row['Price'])

        if key not in realized_pl:
            realized_pl[key] = 0.0
        if key not in inventory:
            inventory[key] = []

        if qty > 0:
            inventory[key].append({'qty': qty, 'price': price})
        elif qty < 0:
            sell_qty = abs(qty)
            while sell_qty > 0 and inventory[key]:
                oldest = inventory[key][0]
                if oldest['qty'] <= sell_qty:
                    realized_pl[key] += oldest['qty'] * (price - oldest['price'])
                    sell_qty -= oldest['qty']
                    inventory[key].pop(0)
                else:
                    realized_pl[key] += sell_qty * (price - oldest['price'])
                    oldest['qty'] -= sell_qty
                    sell_qty = 0

    rows = []
    all_keys = set(inventory.keys()).union(set(realized_pl.keys()))

    for key in all_keys:
        ptype, stk = key
        lots = inventory.get(key, [])
        units = sum(l['qty'] for l in lots)
        total_cost = sum(l['qty'] * l['price'] for l in lots)
        avg_cost = (total_cost / units) if units > 0 else 0.0
        cmp = live_prices.get(stk, 0.0)
        prev_close = prev_closes.get(stk)
        has_day = units > 0 and prev_close is not None and cmp > 0
        yest_close = prev_close if units > 0 and prev_close is not None else float('nan')
        day_change = (cmp - prev_close) * units if has_day else float('nan')
        total_val = units * cmp
        unrealized_pl = total_val - total_cost if units > 0 else 0.0
        r_pl = realized_pl.get(key, 0.0)
        net_gain = unrealized_pl + r_pl

        rows.append({
            'Type': ptype,
            'Stock': stk,
            'Units': int(units),
            'Avg_Cost': avg_cost,
            'Total_Cost': total_cost,
            'CMP': cmp,
            'Yest_Close': yest_close,
            'Day_Change': day_change,
            'Total_Value': total_val,
            'Unrealized_PL': unrealized_pl,
            'Realized_PL': r_pl,
            'Total_Net_Gain': net_gain
        })

    portfolio = pd.DataFrame(rows)
    if not portfolio.empty:
        # IC(%) = what is tied up in this stock (Total_Cost) as a share of the capital base:
        # all shares held at cost + cash in the broker accounts (cash derived from deposits, transfers, trades and charges)
        capital_base = (float(portfolio['Total_Cost'].sum()) + cash_base) if cash_base is not None else 0.0
        if capital_base > 0:
            portfolio['IC(%)'] = portfolio['Total_Cost'] / capital_base
        else:   # no cash-flow data available: fall back to share of current portfolio value
            total_portfolio_val = portfolio['Total_Value'].sum()
            portfolio['IC(%)'] = portfolio['Total_Value'] / total_portfolio_val if total_portfolio_val > 0 else 0.0

    return portfolio, df

def get_net_deployed():
    """Deposits - Transferred Back, both accounts (Cash Flow tab). 0 if the database is not available."""
    if not DATABASE_URL:
        return 0.0
    try:
        ent, _ = load_cash()
        return float(ent.loc[ent['kind'] == 'DEPOSIT', 'amount'].sum() - ent.loc[ent['kind'] == 'TRANSFER_BACK', 'amount'].sum())
    except Exception:
        return 0.0

def derived_cash_total():
    """Cash in the broker accounts worked out from the records: deposits − transferred back − purchases + sale proceeds
    − charges (Statutory & Broker, DP). None when the database is not available."""
    if not DATABASE_URL:
        return None
    try:
        ent, _ = load_cash()
        k = ent['kind']
        dep = float(ent.loc[k == 'DEPOSIT', 'amount'].sum())
        back = float(ent.loc[k == 'TRANSFER_BACK', 'amount'].sum())
        chg = float(ent.loc[k.isin(['CHARGE', 'DP_CHARGE']), 'amount'].sum())
        net_buys = float((trades_df['Unit'].astype(float) * trades_df['Price'].astype(float)).sum())   # buys positive, sales negative
        return dep - back - net_buys - chg
    except Exception:
        return None

def derived_cash_by_account(ent):
    """Cash in each broker account, worked out automatically from the Cash Flow entries and the Trade Book:
    deposits − transferred back − purchases + sale proceeds − Statutory & Broker Charges − DP Charges."""
    out = {}
    tb = trades_df
    for a in ACCOUNTS:
        e = ent[ent['account'] == a]
        k = e['kind']
        dep = float(e.loc[k == 'DEPOSIT', 'amount'].sum())
        back = float(e.loc[k == 'TRANSFER_BACK', 'amount'].sum())
        chg = float(e.loc[k.isin(['CHARGE', 'DP_CHARGE']), 'amount'].sum())
        t = tb[tb['Account'] == a] if 'Account' in tb.columns else tb.iloc[0:0]
        net_buys = float((t['Unit'].astype(float) * t['Price'].astype(float)).sum())
        out[a] = round(dep - back - net_buys - chg, 2)
    return out

# --- per-trade charges: contract-note totals are consolidated, so each stock gets its share ---
# Delivery equity at Zerodha: no brokerage; STT 0.1% on buy and sell; exchange transaction charge, SEBI fee and 18% GST on those;
# stamp duty 0.015% on the buy side only. Every one of these is a % of trade value, so a stock's share of a day's total is
# exactly its share of the day's turnover. DP charge is a flat fee per stock sold per day (₹15.045 on the ledger), split by qty.
CH_STT, CH_TXN, CH_SEBI, CH_STAMP, CH_GST, CH_DP = 0.001, 0.0000297, 0.000001, 0.00015, 0.18, 15.045

def trade_charges(t):
    """DataFrame (same index as t) with 'stat' (statutory) and 'dp' charge for every trade row. ₹0 (bonus/gift) rows carry none."""
    q = t['Unit'].astype(float)
    val = q.abs() * t['Price'].astype(float)
    stat = val * (CH_STT + CH_TXN + CH_SEBI) + val * (CH_TXN + CH_SEBI) * CH_GST + val.where(q > 0, 0.0) * CH_STAMP
    dp = pd.Series(0.0, index=t.index)
    sells = t[(q < 0) & (val > 0)]
    if len(sells):
        acct = sells['Account'].fillna('') if 'Account' in sells.columns else pd.Series('', index=sells.index)
        key = [acct, pd.to_datetime(sells['Date of Trxn']).dt.date, sells['Stock'].astype(str).str.strip().str.upper()]
        qa = sells['Unit'].astype(float).abs()
        dp.loc[sells.index] = CH_DP * qa / qa.groupby(key).transform('sum')
    return pd.DataFrame({'stat': stat, 'dp': dp})

def charges_recon(t, ent):
    """Modelled charges per account and financial year next to what is booked on the Cash Flow tab."""
    rows = []
    tt = t.copy()
    tt['Date of Trxn'] = pd.to_datetime(tt['Date of Trxn'])
    c = trade_charges(tt)
    tt['stat'], tt['dp'] = c['stat'], c['dp']
    tt['fy'] = tt['Date of Trxn'].apply(lambda d: f"{d.year}-{str(d.year + 1)[2:]}" if d.month >= 4 else f"{d.year - 1}-{str(d.year)[2:]}")
    for (a, fy), g in tt.groupby([tt['Account'].fillna('(no account)'), 'fy']):
        e = ent[(ent['account'] == a) & (ent['label'] == fy)]
        rows.append((a, fy, float(g['stat'].sum()), float(e.loc[e['kind'] == 'CHARGE', 'amount'].sum()),
                     float(g['dp'].sum()), float(e.loc[e['kind'] == 'DP_CHARGE', 'amount'].sum())))
    return rows

def untagged_trade_count():
    if 'Account' not in trades_df.columns:
        return 0
    return int(trades_df['Account'].isna().sum() + (trades_df['Account'].astype(str).str.strip() == '').sum())

portfolio_df, processed_trades = compute_portfolio(trades_df, overrides_df, derived_cash_total())

# --- INDIVIDUAL STOCK TRANCHE + STOP-LOSS ENGINE ---
def get_remaining_lots(df, ptype, stock):
    """Re-runs FIFO for one (Type, Stock) and returns only the lots still held,
    in chronological (buy) order, each as {date, price, qty}."""
    sub = df[(df['TYPE'].str.strip().str.upper() == ptype) &
             (df['Stock'].str.strip().str.upper() == stock)].copy()
    sub['Date of Trxn'] = pd.to_datetime(sub['Date of Trxn'])
    sub = sub.sort_values(by='Date of Trxn')

    lots = []  # {date, price, remaining}
    for _, row in sub.iterrows():
        qty = float(row['Unit'])
        price = float(row['Price'])
        if qty >= 0:
            lots.append({'date': row['Date of Trxn'], 'price': price, 'remaining': qty})
        else:
            to_sell = abs(qty)
            for lot in lots:
                if to_sell <= 0:
                    break
                if lot['remaining'] <= 0:
                    continue
                consume = min(lot['remaining'], to_sell)
                lot['remaining'] -= consume
                to_sell -= consume

    return [l for l in lots if l['remaining'] > 0]

LOCK_KEY = ('OVERRIDE', 0.0)   # manual_sl row that holds a stock's whole-position (locked) stop-loss

def build_tranche_table(lots, cmp_price, manual_sl=None):
    """Builds the tranche-by-tranche breakdown with weighted avg, growth %,
    P/L, and the stop-loss rule:
      Tranche 1        -> 10% below its own buy price
      Tranche 2        -> price that keeps TOTAL risk in rupees the same as Tranche 1's risk
      Tranche 3        -> breakeven (stop loss = cumulative weighted avg cost)
      Tranche 4 onward -> "Shaktiman": stop-loss price is entered manually
                          (manual_sl = {(buy_date_str, buy_price_rounded): price})
    """
    rows = []
    cum_qty = 0.0
    cum_investment = 0.0
    prev_buy_price = None
    prev_risk_amount = None

    for i, lot in enumerate(lots):
        tranche_no = i + 1
        qty = lot['remaining']
        price = lot['price']
        investment = qty * price

        cum_qty += qty
        cum_investment += investment
        weighted_avg = cum_investment / cum_qty if cum_qty > 0 else 0.0

        is_manual = False
        date_str = lot['date'].strftime('%Y-%m-%d')
        if tranche_no == 1:
            sl_rule = "10% below buy"
            sl_price = price * 0.90
        elif tranche_no == 2:
            sl_rule = "Residual risk"
            sl_price = weighted_avg - (prev_risk_amount / cum_qty)
        elif tranche_no == 3:
            sl_rule = "Breakeven"
            sl_price = weighted_avg
        else:
            sl_rule = "Shaktiman"
            is_manual = True
            sl_price = (manual_sl or {}).get((date_str, round(price, 2)), float('nan'))

        risk_amount = (weighted_avg - sl_price) * cum_qty

        growth_from_prev = ((price - prev_buy_price) / prev_buy_price) if prev_buy_price else None
        growth_from_cmp = ((cmp_price - price) / price) if price else None
        tranche_pl = qty * (cmp_price - price)

        rows.append({
            'Tranche': tranche_no,
            'Buy Date': date_str,
            'Buy Price': price,
            'Qty': qty,
            'Investment': investment,
            'Cum. Qty': cum_qty,
            'Weighted Avg Cost': weighted_avg,
            'Growth % vs Prev Tranche': growth_from_prev,
            'Growth % vs CMP': growth_from_cmp,
            'Stop-Loss Rule': sl_rule,
            'Stop-Loss Price': sl_price,
            'Risk Amount (₹)': risk_amount,
            'Tranche P/L (₹)': tranche_pl,
            'Manual SL': is_manual,
        })

        prev_buy_price = price
        prev_risk_amount = risk_amount if pd.notna(risk_amount) else prev_risk_amount

    df = pd.DataFrame(rows)
    df['Locked'] = False
    # Whole-position manual stop-loss (stock is fully deployed): replaces the rule-based SL of the latest tranche
    lock = (manual_sl or {}).get(LOCK_KEY)
    if lock and lock > 0 and len(df):
        i = df.index[-1]
        df.loc[i, 'Stop-Loss Rule'] = "Manual (locked)"
        df.loc[i, 'Stop-Loss Price'] = float(lock)
        df.loc[i, 'Risk Amount (₹)'] = (df.loc[i, 'Weighted Avg Cost'] - float(lock)) * df.loc[i, 'Cum. Qty']
        df.loc[i, 'Locked'] = True
    return df

def build_fifo_calc_table(df, ptype, stock):
    """FIFO_Calc-style listing for one (Type, Stock): every transaction, newest first.
    Cum_Buy runs from the top row down; Cum_Sold is total ever sold; Depleted is how much
    of a buy lot has been consumed by FIFO-matched sales."""
    sub = df[(df['TYPE'].str.strip().str.upper() == ptype) &
             (df['Stock'].str.strip().str.upper() == stock)].copy()
    sub['Date of Trxn'] = pd.to_datetime(sub['Date of Trxn'])
    sub = sub.sort_values(by='Date of Trxn', kind='stable').reset_index(drop=True)

    depleted = [0.0] * len(sub)
    lots = []  # {i, remaining}
    for i, row in sub.iterrows():
        qty = float(row['Unit'])
        if qty >= 0:
            lots.append({'i': i, 'remaining': qty})
        else:
            to_sell = abs(qty)
            for lot in lots:
                if to_sell <= 0:
                    break
                if lot['remaining'] <= 0:
                    continue
                consume = min(lot['remaining'], to_sell)
                lot['remaining'] -= consume
                depleted[lot['i']] += consume
                to_sell -= consume

    total_sold = abs(sub.loc[sub['Unit'].astype(float) < 0, 'Unit'].astype(float).sum())
    rows = []
    for i, row in sub.iterrows():
        qty = float(row['Unit'])
        price = float(row['Price'])
        dep = 0.0 if qty < 0 else depleted[i]
        rem = 0.0 if qty < 0 else qty - dep
        rows.append({
            'Type': ptype, 'Stock': stock,
            'Buy_Date': row['Date of Trxn'],
            'Buy_Price': price, 'Buy_Qty': qty,
            'Cum_Sold': total_sold, 'Depleted': dep,
            'Rem_Qty': rem, 'Rem_Value': rem * price,
        })
    out = pd.DataFrame(rows).iloc[::-1].reset_index(drop=True)  # newest first
    out.insert(5, 'Cum_Buy', out['Buy_Qty'].cumsum())
    return out

def fmt_num(v, decimals=2):
    s = f"{v:,.{decimals}f}"
    return s.rstrip('0').rstrip('.') if decimals > 0 and '.' in s else s

def render_compact_table(headers, rows, left_cols=(), auto_width=False, total_last=False, font_px=12, fit=False, shrink=False, tot_rows=0, bands=None, gap_cols=()):
    """Small-font HTML table that fits in one view. rows = list of lists of
    (text, css_color_or_None). total_last=True styles the last row as a total row.
    Works in light and dark themes."""
    css = ("<style>"
           ".cmp-wrap{overflow-x:auto;}"
           "table.cmp{border-collapse:collapse;line-height:1.25;}"
           "table.cmp th,table.cmp td{padding:3px 7px;white-space:nowrap;text-align:right;"
           "border-bottom:1px solid rgba(128,128,128,0.30);}"
           "table.cmp th{background:rgba(128,128,128,0.18);font-weight:700;text-align:center;}"
           "table.cmp td.l{text-align:left;}"
           "table.cmp tr.tot td{font-weight:800;border-top:2px solid rgba(128,128,128,0.65);"
           "background:rgba(128,128,128,0.10);}"
           "</style>")
    width = "width:auto;" if (auto_width or shrink) else "width:100%;"
    if fit:   # squeeze into the page width: tighter cells, headers may wrap (breaking after "_")
        css = css.replace("</style>",
            "table.cmp.fit th,table.cmp.fit td{padding:3px 4px;}"
            "table.cmp.fit th{white-space:normal;line-height:1.15;}"
            "</style>")
        if shrink:   # columns only as wide as their content, table does not stretch to the page
            css = css.replace("</style>", "table.cmp.fit th,table.cmp.fit td{padding:2px 3px;}</style>")
    # bands = [(first_col, last_col, "r,g,b"), ...]: a soft colour band over those columns (header stronger), good in light and dark
    def _band(ci):
        for a, b, rgb in (bands or []):
            if a <= ci <= b:
                return rgb
        return None
    def _th(ci, h):
        t = (html_lib.escape(h).replace('_', '_<wbr>') if fit else html_lib.escape(h)).replace('\n', '<br>')
        rgb = _band(ci)
        if ci in gap_cols:
            return "<th style='background:transparent;border:none;min-width:26px;padding:0;'></th>"
        return f"<th style='background:rgba({rgb},0.38);'>{t}</th>" if rgb else f"<th>{t}</th>"
    head = "".join(_th(ci, h) for ci, h in enumerate(headers))
    body = ""
    for ri, r in enumerate(rows):
        tds = ""
        for ci, cell in enumerate(r):
            text, color, *rest = cell
            bg = rest[0] if rest else None
            cls = " class='l'" if ci in left_cols else ""
            if ci in gap_cols:
                tds += "<td style='background:transparent;border:none;min-width:26px;padding:0;'></td>"
                continue
            if bg:
                style = f" style='background:{bg}; color:{color or '#000'}; font-weight:700;'"
            else:
                style = f" style='color:{color}; font-weight:600;'" if color else ""
            if isinstance(text, tuple) and text and text[0] == "LINK":   # ("LINK", pill_key, stock[, toggle_key, is_on])
                inner = (f"<a href='#' class='stk-link' data-pill='{html_lib.escape(str(text[1]), quote=True)}' "
                         f"data-stock='{html_lib.escape(str(text[2]), quote=True)}'>{html_lib.escape(str(text[2]))}</a>")
                if len(text) >= 5:   # small clickable "+% / −%" chip right next to the name
                    _on = bool(text[4])
                    inner += (f" <a href='#' class='stk-link' data-pill='{html_lib.escape(str(text[3]), quote=True)}' "
                              f"data-stock='{html_lib.escape(str(text[2]), quote=True)}' "
                              f"title='{'Hide' if _on else 'Show'} % change vs previous Friday' "
                              f"style='text-decoration:none;font-size:10px;font-weight:700;padding:0 4px;border-radius:8px;"
                              f"border:1px solid rgba(128,128,128,0.6);{'background:rgba(46,125,50,0.25);' if _on else ''}'>"
                              f"{'−%' if _on else '+%'}</a>")
            elif isinstance(text, tuple) and text and text[0] == "WRAP":     # ("WRAP", text): narrow fixed-width cell, text wraps
                inner = html_lib.escape(str(text[1]))
                style = (style[:-1] if style else " style='") + ";white-space:normal;width:118px;min-width:118px;max-width:118px;" \
                        "font-size:11px;line-height:1.15;'"
            else:
                inner = html_lib.escape(str(text))
            _rgb = _band(ci)
            if _rgb and not bg:
                style = (style[:-1] + f"background:rgba({_rgb},0.16);'") if style else f" style='background:rgba({_rgb},0.16);'"
            tds += f"<td{cls}{style}>{inner}</td>"
        tr_cls = " class='tot'" if ((total_last and ri == len(rows) - 1) or (tot_rows and ri >= len(rows) - tot_rows)) else ""
        body += f"<tr{tr_cls}>{tds}</tr>"
    st.markdown(
        f"{css}<div class='cmp-wrap'><table class='cmp{" fit" if fit else ""}' style='{width}font-size:{font_px}px;'>"
        f"<thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>",
        unsafe_allow_html=True
    )

def fmt_date(d):
    return f"{d.day}-{d.strftime('%b-%Y')}"

# Ideal tranching pyramid: % of the ₹10 lakh capital to put in each tranche (total 7.00%)
PYRAMID_CAPITAL = 1_000_000
IDEAL_PYRAMID = [("T1", 2.00), ("T2", 1.75), ("T3", 1.50), ("T4", 1.00), ("T5", 0.75)]
PYRAMID_COLORS = ["#1565C0", "#0E8A72", "#C97A00", "#6A47C2", "#D9414E", "#8E2C48"]

def _pyramid_df(tdf):
    """Pyramid input: bonus (₹0) lots are not tranches. Their qty is added to the immediately previous
    tranche (amount unchanged); a bonus lot with no earlier tranche goes into the next paid one."""
    rows, carry = [], 0.0
    for _, r in tdf.iterrows():
        if float(r['Buy Price']) > 0:
            r = r.copy(); r['Qty'] = float(r['Qty']) + carry; carry = 0.0
            rows.append(r)
        elif rows:
            rows[-1]['Qty'] = float(rows[-1]['Qty']) + float(r['Qty'])
        else:
            carry += float(r['Qty'])
    return pd.DataFrame(rows, columns=tdf.columns) if rows else tdf.iloc[0:0]

def render_tranche_pyramids(tranche_df, stock, ptype, cap_base=None, ic_pct=None):
    """Small boxed SVG: the ideal pyramid on the left, what has actually been bought on the right
    (amount and qty inside each band, share of this stock's total investment to the right)."""
    esc = html_lib.escape
    U = 314.0                                   # px per data unit
    BAND, GAP = 52.0, 2.0
    W0 = 0.92 * 0.9 * U                         # width of the widest (bottom) band
    n_ideal = len(IDEAL_PYRAMID)
    inv = [float(x) for x in tranche_df['Investment']]
    qtys = [float(x) for x in tranche_df['Qty']]
    n_act = len(inv)
    slots = max(n_ideal, n_act)
    top, foot = 40.0, 30.0
    H = top + slots * BAND + foot
    ybot = top + slots * BAND
    cx_i, cx_a, div_x, pct_x = 166.0, 468.0, 330.0, 588.0
    out = [f"<svg viewBox='0 0 660 {H:.0f}' xmlns='http://www.w3.org/2000/svg' "
           f"style='width:100%;max-width:440px;display:block;font-family:sans-serif;'>"
           f"<rect x='2' y='2' width='656' height='{H-4:.0f}' rx='12' fill='none' stroke='rgba(128,128,128,0.55)' stroke-width='1.5'/>"
           f"<line x1='{div_x}' y1='14' x2='{div_x}' y2='{H-14:.0f}' stroke='rgba(128,128,128,0.35)'/>"]
    # ideal: straight-sided pyramid
    def w_at(k):                                # width at height k (in bands) of the ideal pyramid
        return W0 * (1 - 0.6 * k / n_ideal)
    for i, (t, pct) in enumerate(IDEAL_PYRAMID):
        y1, y0 = ybot - i * BAND, ybot - (i + 1) * BAND + GAP
        wb, wt = w_at(i), w_at(i + 1)
        col = PYRAMID_COLORS[i]
        out.append(f"<polygon fill='{col}' points='{cx_i-wb/2:.1f},{y1:.1f} {cx_i+wb/2:.1f},{y1:.1f} "
                   f"{cx_i+wt/2:.1f},{y0:.1f} {cx_i-wt/2:.1f},{y0:.1f}'/>")
        amt = PYRAMID_CAPITAL * pct / 100
        out.append(f"<text x='{cx_i}' y='{(y0+y1)/2-4:.1f}' text-anchor='middle' fill='#fff' font-size='15' font-weight='700'>{t} · {pct:.2f}%</text>"
                   f"<text x='{cx_i}' y='{(y0+y1)/2+15:.1f}' text-anchor='middle' fill='#fff' font-size='14' font-weight='700'>₹{amt:,.0f}</text>")
    tot_pct = sum(p for _, p in IDEAL_PYRAMID)
    out.append(f"<text x='{cx_i}' y='{H-10:.0f}' text-anchor='middle' fill='currentColor' fill-opacity='0.65' font-size='13'>"
               f"Total {tot_pct:.2f}% of ₹{PYRAMID_CAPITAL/100000:g} lakh · ₹{PYRAMID_CAPITAL*tot_pct/100:,.0f}</text>")
    out.append(f"<text x='{cx_i}' y='25' text-anchor='middle' fill='currentColor' font-size='16' font-weight='700'>Ideal pyramid</text>")
    # actual
    tot = sum(inv) or 1.0
    cap = cap_base if (cap_base and cap_base > 0) else PYRAMID_CAPITAL   # capital base of the dashboard's IC(%) / IC%
    widths = [max(min(a / (PYRAMID_CAPITAL * IDEAL_PYRAMID[0][1] / 100), 1.0), 0.45) * W0 for a in inv]
    for i in range(n_act):
        y1, y0 = ybot - i * BAND, ybot - (i + 1) * BAND + GAP
        wb = widths[i]
        wt = widths[i + 1] if i + 1 < n_act else wb * 0.85
        col = PYRAMID_COLORS[i % len(PYRAMID_COLORS)]
        out.append(f"<polygon fill='{col}' points='{cx_a-wb/2:.1f},{y1:.1f} {cx_a+wb/2:.1f},{y1:.1f} "
                   f"{cx_a+wt/2:.1f},{y0:.1f} {cx_a-wt/2:.1f},{y0:.1f}'/>")
        out.append(f"<text x='{cx_a}' y='{(y0+y1)/2-4:.1f}' text-anchor='middle' fill='#fff' font-size='15' font-weight='700'>T{i+1}</text>"
                   f"<text x='{cx_a}' y='{(y0+y1)/2+15:.1f}' text-anchor='middle' fill='#fff' font-size='13' font-weight='700'>"
                   f"₹{inv[i]:,.0f} ({qtys[i]:,.0f} qty)</text>"
                   f"<text x='{pct_x}' y='{(y0+y1)/2+6:.1f}' fill='{col}' font-size='14' font-weight='700'>{inv[i]/cap*100:.2f}%</text>")
    out.append(f"<text x='{cx_a}' y='25' text-anchor='middle' fill='currentColor' font-size='16' font-weight='700'>"
               f"Actual — {esc(str(stock))} ({esc(str(ptype).title())})</text>")
    out.append(f"<text x='{cx_a}' y='{H-10:.0f}' text-anchor='middle' fill='currentColor' fill-opacity='0.65' font-size='13'>"
               f"₹{tot:,.0f} · {sum(qtys):,.0f} qty · IC {(ic_pct if ic_pct is not None else tot/cap):.1%}</text></svg>")
    st.markdown("".join(out), unsafe_allow_html=True)

def build_closed_lots_table(df, ptype, stock):
    """Every sale matched FIFO against the buy lots it consumed, one row per matched piece.
    'Cycle' counts rounds of buying: it goes up when the stock is bought again after the
    position had been fully squared off."""
    sub = df[(df['TYPE'].str.strip().str.upper() == ptype) &
             (df['Stock'].str.strip().str.upper() == stock)].copy()
    sub['Date of Trxn'] = pd.to_datetime(sub['Date of Trxn'])
    sub = sub.sort_values(by='Date of Trxn', kind='stable')

    lots = []   # {date, price, remaining}
    rows = []
    cycle = 1
    net = 0.0
    flat_after_sell = False
    for _, row in sub.iterrows():
        qty = float(row['Unit'])
        price = float(row['Price'])
        if qty >= 0:
            if flat_after_sell:
                cycle += 1
                flat_after_sell = False
            lots.append({'date': row['Date of Trxn'], 'price': price, 'remaining': qty})
            net += qty
        else:
            to_sell = abs(qty)
            for lot in lots:
                if to_sell <= 0:
                    break
                if lot['remaining'] <= 0:
                    continue
                consume = min(lot['remaining'], to_sell)
                invested = consume * lot['price']
                proceeds = consume * price
                rows.append({
                    'Cycle': cycle,
                    'Buy Date': lot['date'], 'Buy Price': lot['price'],
                    'Sell Date': row['Date of Trxn'], 'Sell Price': price,
                    'Qty': consume, 'Invested': invested, 'Proceeds': proceeds,
                    'Realized P/L': proceeds - invested,
                    'Return %': (proceeds - invested) / invested if invested else None,
                    'Days Held': (row['Date of Trxn'] - lot['date']).days,
                })
                lot['remaining'] -= consume
                to_sell -= consume
            net += qty
            if net <= 1e-9:
                flat_after_sell = True
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(['Sell Date', 'Buy Date'], ascending=False, kind='stable').reset_index(drop=True)
    return out

UP, DOWN = "#1B8A3A", "#C62828"

def money(v, dec=2):
    if v is None or pd.isna(v):
        return "-"
    return f"{'-' if v < 0 else ''}₹{abs(v):,.{dec}f}"

def pl_color(v):
    if v is None or pd.isna(v) or v == 0:
        return None
    return UP if v > 0 else DOWN

def esc(x):
    return html_lib.escape(str(x))

def kpi_grid(items, small=False, narrow=False):
    """items: (label, value, sub_text_or_None, sub_color_or_None). Wraps to 2 per row on phones."""
    cells = ""
    for label, value, sub, sub_color, *rest in items:
        value_color = rest[0] if rest else None
        bg = rest[1] if len(rest) > 1 else None
        kpi_style = f" style='background:{bg};border-color:{bg.replace('.20', '.75')};'" if bg else ""
        sub_html = f"<div class='kpi-s' style='color:{sub_color or 'inherit'};'>{esc(sub)}</div>" if sub else ""
        cells += (f"<div class='kpi'{kpi_style}><div class='kpi-l'>{esc(label)}</div>"
                  f"<div class='kpi-v' style='color:{value_color or 'inherit'};{'font-weight:400;font-size:1rem;line-height:1.4;' if '\n' in str(value) else ''}'>{esc(value).replace(chr(10), '<br>')}</div>{sub_html}</div>")
    st.markdown(f"<div class='kpi-grid{' sm' if small else ''}{' narrow' if narrow else ''}'>{cells}</div>", unsafe_allow_html=True)

def card_html(title=None, right=None, right_color=None, items=(), badge=None, total=False, bg=None):
    """One mobile card: optional header (title left, headline value right) + a 2-column grid of
    label/value pairs. items: (label, value, color_or_None)."""
    head = ""
    if title is not None:
        badge_html = f"<small>{esc(badge)}</small>" if badge else ""
        head = (f"<div class='mc-h'><div>{esc(title)}{badge_html}</div>"
                f"<div style='color:{right_color or 'inherit'};'>{esc(right if right is not None else '')}</div></div>")
    grid = ""
    for label, value, color in items:
        st_attr = f" style='color:{color};'" if color else ""
        grid += f"<div><span>{esc(label)}</span> <b{st_attr}>{esc(value)}</b></div>"
    grid_html = f"<div class='mc-g'>{grid}</div>" if grid else ""
    bg_attr = f" style='background:{bg}; color:#000;'" if bg else ""
    return f"<div class='mc{' tot' if total else ''}'{bg_attr}>{head}{grid_html}</div>"

def render_cards(cards):
    st.markdown("".join(cards), unsafe_allow_html=True)

# --- NAVIGATION ---
# ---- weekly Unrealized_PL snapshots: one per Friday close, held stocks only (Postgres) ----
WEEKLY_AFTER_CLOSE = (15, 45)   # IST: a Friday counts as "closed" after 3:45 pm (NSE closes 3:30 pm)

def ist_now():
    return datetime.now(timezone(timedelta(hours=5, minutes=30)))

def completed_fridays(n):
    """The last n Fridays whose market close is over, oldest first."""
    now = ist_now()
    d = now.date() - timedelta(days=(now.date().weekday() - 4) % 7)
    if d == now.date() and (now.hour, now.minute) < WEEKLY_AFTER_CLOSE:
        d -= timedelta(days=7)
    return [d - timedelta(days=7 * i) for i in range(n)][::-1]

def weekly_hist_closes(stocks, start, end):
    """{stock: Series of daily closes indexed by date} between start and end (inclusive)."""
    out = {}
    for stk in stocks:
        try:
            h = yf.Ticker(to_yf_symbol(stk)).history(start=start.isoformat(), end=(end + timedelta(days=1)).isoformat())['Close'].dropna()
            idx = pd.to_datetime(h.index)
            if getattr(idx, 'tz', None) is not None:
                idx = idx.tz_localize(None)
            h.index = idx.normalize()
            out[stk] = h
        except Exception:
            out[stk] = pd.Series(dtype=float)
    return out

WEEKLY_KEEP = 12   # Fridays kept: the latest one + the 11 before it

def held_now():
    """{(TYPE, STOCK)} of the positions open today."""
    if portfolio_df.empty:
        return set()
    h = portfolio_df[portfolio_df['Units'] > 0]
    return {(str(r['Type']).upper(), str(r['Stock']).strip().upper()) for _, r in h.iterrows()}

def weekly_compute(fridays, trades, overrides, held=None):
    """Unrealized_PL on each Friday's close for the stocks held that day (FIFO as of that date).
    Returns (rows, missing): a Friday with any unpriced holding goes in `missing` and is not returned,
    so a partial week is never saved."""
    rows, missing = [], {}
    if not fridays or trades.empty:
        return rows, missing
    t = trades.copy()
    t['Date of Trxn'] = pd.to_datetime(t['Date of Trxn'])
    stocks = sorted(t['Stock'].astype(str).str.strip().unique())
    hist = weekly_hist_closes(stocks, min(fridays) - timedelta(days=10), max(fridays))
    manual = {}
    if overrides is not None and not overrides.empty:
        manual = dict(zip(overrides['Stock'], overrides['Manual CMP']))
    for f in fridays:
        sub = t[t['Date of Trxn'] <= pd.Timestamp(f)]
        week, bad = [], []
        for (ptype, stk), _g in sub.groupby([sub['TYPE'].str.strip().str.upper(), sub['Stock'].astype(str).str.strip()]):
            if held is not None and (ptype, stk.upper()) not in held:
                continue                      # already sold: not tracked here
            lots = get_remaining_lots(sub, ptype, stk.upper())
            if not lots:
                continue
            units = sum(l['remaining'] for l in lots)
            cost = sum(l['remaining'] * l['price'] for l in lots)
            h = hist.get(stk, pd.Series(dtype=float))
            h = h[h.index <= pd.Timestamp(f)]
            if len(h) and (pd.Timestamp(f) - h.index[-1]).days <= 6:
                close = float(h.iloc[-1])        # the Friday close (or the last trading day before it)
            elif stk in manual and pd.notna(manual[stk]):
                close = float(manual[stk])       # price fetch failed: use your CMP override
            else:
                bad.append(stk)
                continue
            week.append((f, ptype, stk, float(units), float(cost), close, float(units * close - cost)))
        if bad:
            missing[f] = bad
        else:
            rows += week
    return rows, missing

def weekly_load():
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("SELECT friday, type, stock, units::float, cost::float, close_price::float, unrealized::float "
                    "FROM weekly_unrealized ORDER BY friday, type, stock")
        return pd.DataFrame(cur.fetchall(), columns=['friday', 'type', 'stock', 'units', 'cost', 'close', 'unrealized'])

def weekly_save(rows, replace=False):
    if not rows:
        return
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        if replace:
            for f in sorted({r[0] for r in rows}):
                cur.execute("DELETE FROM weekly_unrealized WHERE friday=%s", (f,))
        cur.executemany("INSERT INTO weekly_unrealized (friday, type, stock, units, cost, close_price, unrealized) "
                        "VALUES (%s,%s,%s,%s,%s,%s,%s) ON CONFLICT (friday, type, stock) DO NOTHING", rows)

def weekly_prune(window_start, held):
    """Keep only the last WEEKLY_KEEP Fridays and only the stocks held today."""
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("DELETE FROM weekly_unrealized WHERE friday < %s", (window_start,))
        if held:
            cur.execute("DELETE FROM weekly_unrealized WHERE (type, upper(stock)) NOT IN %s", (tuple(sorted(held)),))
        else:
            cur.execute("DELETE FROM weekly_unrealized")

def weekly_catch_up():
    """Save any Friday close of the last WEEKLY_KEEP weeks that is not stored yet (held stocks only), then drop older weeks and sold stocks."""
    held = held_now()
    window = completed_fridays(WEEKLY_KEEP)
    saved = weekly_load()
    have = {pd.Timestamp(x).date() for x in saved['friday']} if len(saved) else set()
    todo = [f for f in window if f not in have]
    missing = {}
    if todo:
        rows, missing = weekly_compute(todo, processed_trades, overrides_df, held)
        weekly_save(rows)
    weekly_prune(window[0], held)
    return missing

# ---- Core & Satellite Audit (same columns as the Core Audit / Satellite Audit tabs of the sheet) ----
def months_between(start, today):
    """Whole months from start to today (Excel DATEDIF(...,"M"))."""
    m = (today.year - start.year) * 12 + (today.month - start.month)
    return m - (1 if today.day < start.day else 0)

# ---- XIRR for a single stock ----
def xirr_rate(flows):
    """Annualised rate that makes the dated cash flows sum to zero (Excel XIRR, 365-day year).
    flows = [(date, amount)], outflows negative. Returns None when it cannot be computed."""
    fl = [(pd.Timestamp(d), float(a)) for d, a in flows if abs(float(a)) > 1e-9]
    if len(fl) < 2 or not any(a < 0 for _, a in fl) or not any(a > 0 for _, a in fl):
        return None
    t0 = min(d for d, _ in fl)
    yrs = [((d - t0).days) / 365.0 for d, _ in fl]
    amts = [a for _, a in fl]
    def npv(r):
        return sum(a / (1.0 + r) ** y for a, y in zip(amts, yrs))
    lo, hi = -0.999999, 1e6
    try:
        flo, fhi = npv(lo), npv(hi)
    except (OverflowError, ZeroDivisionError):
        return None
    if flo == 0:
        return lo
    if flo * fhi > 0:
        return None
    for _ in range(300):
        mid = (lo + hi) / 2.0
        fm = npv(mid)
        if fm == 0 or (hi - lo) < 1e-12:
            return mid
        if flo * fm < 0:
            hi = mid
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2.0

def _plain_symbol(s):
    return str(s).strip().upper().replace("NSE:", "")

def stock_dividends(stock):
    """[(date, amount)] of dividends recorded in the Cash Flow tab for this stock (both accounts)."""
    if not DATABASE_URL:
        return []
    try:
        ent, _ = load_cash()
    except Exception:
        return []
    dv = ent[(ent['kind'] == 'DIVIDEND') & ent['date'].notna()]
    key = _plain_symbol(stock)
    return [(r['date'], float(r['amount'])) for _, r in dv.iterrows() if _plain_symbol(r['label']) == key]

def stock_xirr_flows(ptype, stock, cmp_price, open_qty):
    """Dated cash flows of one stock: buys out, sales in, plus the shares still held valued at CMP today."""
    t = trades_df[(trades_df['TYPE'].astype(str).str.strip().str.upper() == str(ptype).strip().upper()) &
                  (trades_df['Stock'].astype(str).str.strip().str.upper() == str(stock).strip().upper())].copy()
    t['d'] = pd.to_datetime(t['Date of Trxn'])
    t = t.sort_values('d', kind='stable')
    flows = []
    for _, r in t.iterrows():
        amt = -float(r['Unit']) * float(r['Price'])        # buy: money out (negative); sale: money in (positive)
        flows.append((r['d'], amt, "Buy" if float(r['Unit']) > 0 else "Sale", float(r['Unit']), float(r['Price'])))
    for d, amt in stock_dividends(stock):                      # dividends received: money in
        flows.append((d, amt, "Dividend", None, None))
    flows.sort(key=lambda f: f[0])
    if open_qty and open_qty > 0 and cmp_price and cmp_price > 0:
        flows.append((pd.Timestamp(ist_now().date()), float(open_qty) * float(cmp_price), "Holding value today", float(open_qty), float(cmp_price)))
    return flows

def stock_xirr(ptype, stock, cmp_price, open_qty):
    """(rate or None, days from first buy to last flow, flows)."""
    flows = stock_xirr_flows(ptype, stock, cmp_price, open_qty)
    rate = xirr_rate([(d, a) for d, a, *_ in flows])
    days = (max(d for d, *_ in flows) - min(d for d, *_ in flows)).days if flows else 0
    return rate, days, flows

def fmt_xirr(rate, days):
    if rate is None:
        return "n/a"
    txt = ">1,000%" if rate > 10 else f"{rate:.1%}"
    return txt + ("*" if days < 90 else "")

def audit_rows(ptype):
    """One row per open position of this type: start date = first buy date of the lots still held (FIFO)."""
    out = []
    today = ist_now().date()
    if portfolio_df.empty:
        return out
    sub = portfolio_df[(portfolio_df['Type'] == ptype) & (portfolio_df['Units'] > 0)].sort_values('Stock')
    for _, r in sub.iterrows():
        lots = get_remaining_lots(processed_trades, ptype, str(r['Stock']).strip().upper())
        start = min(l['date'] for l in lots).date() if lots else None
        inv, cur = float(r['Total_Cost']), float(r['Total_Value'])
        out.append({'Stock': r['Stock'], 'Start': start, 'Qty': int(r['Units']), 'Avg': float(r['Avg_Cost']),
                    'CMP': float(r['CMP']), 'Inv': inv, 'Cur': cur,
                    'HP': months_between(start, today) if start else None,
                    'ROI': (cur / inv - 1) if inv else 0.0})
    return out

def audit_cash_total():
    if not DATABASE_URL:
        return 0.0
    try:
        ent, _ = load_cash()
        return float(sum(derived_cash_by_account(ent).values()))
    except Exception:
        return 0.0

def audit_cash_base():
    """Cash used in the Audit IC/CC percentages: the derived cash (same base as the Dashboard IC(%))."""
    c = derived_cash_total()
    return 0.0 if c is None else c

def render_audit(title, ptype, other_type):
    own, oth = audit_rows(ptype), audit_rows(other_type)
    cash = audit_cash_base()
    inv_all = sum(r['Inv'] for r in own) + sum(r['Inv'] for r in oth) + cash
    cur_all = sum(r['Cur'] for r in own) + sum(r['Cur'] for r in oth) + cash
    pct = lambda a, b: "-" if not b else f"{a / b:.1%}"
    st.markdown(f"#### {title} ({len(own)})")
    if not own:
        st.caption("No open positions.")
        return
    if True:   # same compact-table view on phone and computer (like Tranche Stop-Loss Risk)
        _sort_keys = {'STOCKS': 'Stock', 'Start Date': 'Start', 'QTY': 'Qty', 'Avg Buy Price': 'Avg', 'CMP': 'CMP',
                      'Invested Value': 'Inv', 'Current Value': 'Cur', 'HP (month)': 'HP', 'IC (%)': 'Inv',
                      'CC (%)': 'Cur', 'ROI (%)': 'ROI'}
        _c1, _c2 = st.columns([3, 2])
        _sb = _c1.selectbox("Sort by", list(_sort_keys), key=f"au_sort_{ptype}")
        _dir = _c2.segmented_control("Order", ["Low → High", "High → Low"], default="Low → High",
                                     key=f"au_dir_{ptype}") or "Low → High"
        _k, _rev = _sort_keys[_sb], (_dir == "High → Low")
        _have = [r for r in own if r[_k] is not None]
        _none = [r for r in own if r[_k] is None]      # blanks (no start date / HP) always last
        _have.sort(key=(lambda r: str(r[_k]).upper()) if _k == 'Stock' else (lambda r: r[_k]), reverse=_rev)
        own = _have + _none
        if not IS_MOBILE:
            stock_link_pills(ptype, [r['Stock'] for r in own], f"au_open_{ptype}")
        rows = []
        for i, r in enumerate(own, start=1):
            rows.append([(i, None), ((r['Stock'] if IS_MOBILE else ("LINK", f"au_open_{ptype}", r['Stock'])), None), (fmt_date(pd.Timestamp(r['Start'])) if r['Start'] else "-", None),
                         (f"{r['Qty']:,}", None), (money(r['Avg']), None), (money(r['CMP']), None),
                         (money(r['Inv']), None), (money(r['Cur']), None),
                         ("-" if r['HP'] is None else r['HP'], None),
                         (pct(r['Inv'], inv_all), None), (pct(r['Cur'], cur_all), None),
                         (f"{r['ROI']:.1%}", pl_color(r['ROI']))])
        render_compact_table(
            ['Sr. No.', 'STOCKS', 'Start Date', 'QTY', 'Avg Buy Price', 'CMP', 'Invested Value', 'Current Value',
             'HP (month)', 'IC (%)', 'CC (%)', 'ROI (%)'],
            rows, left_cols=(1,), font_px=12, fit=True, shrink=True)

def render_audit_split():
    """One Portfolio split table for the whole page: Core, Satellite, Cash, Total."""
    core, sat = audit_rows("CORE"), audit_rows("SATELLITE")
    cash = audit_cash_base()
    inv_c, cur_c = sum(r['Inv'] for r in core), sum(r['Cur'] for r in core)
    inv_s, cur_s = sum(r['Inv'] for r in sat), sum(r['Cur'] for r in sat)
    inv_all, cur_all = inv_c + inv_s + cash, cur_c + cur_s + cash
    pct = lambda a, b: "-" if not b else f"{a / b:.1%}"
    roi = lambda a, b: ("-", None) if not a else (f"{(b / a - 1):.1%}", pl_color(b / a - 1))
    summ = []
    for label, a, b in (("Core", inv_c, cur_c), ("Satellite", inv_s, cur_s), ("Cash", cash, cash), ("Total", inv_all, cur_all)):
        summ.append([(label, None), (money(a), None), (money(b), None), (pct(a, inv_all), None), (pct(b, cur_all), None), roi(a, b)])
    st.markdown("#### Portfolio split")
    if True:
        render_compact_table(['Portfolio split', 'Invested Value', 'Current Value', 'IC (%)', 'CC (%)', 'ROI (%)'],
                             summ, left_cols=(0,), total_last=True, font_px=12, fit=True, shrink=True)

# ---- Financial-year Profit/Loss and Balance Sheet (Indian FY: 1 Apr - 31 Mar) ----
def fy_label(d):
    y = d.year if d.month >= 4 else d.year - 1
    return f"{y}-{str(y + 1)[2:]}"

def fy_end_date(fy):
    return date(int(fy[:4]) + 1, 3, 31)

def fy_fifo(trades, cutoff=None):
    """FIFO per (type, stock). Returns (sales matched to the lots they consumed, open lots) using trades up to `cutoff`."""
    t = trades.copy()
    t['Date of Trxn'] = pd.to_datetime(t['Date of Trxn'])
    if cutoff is not None:
        t = t[t['Date of Trxn'] <= pd.Timestamp(cutoff)]
    t = t.sort_values('Date of Trxn', kind='stable')
    inv, ev = {}, []
    for _, r in t.iterrows():
        key = (str(r['TYPE']).strip().upper(), str(r['Stock']).strip().upper())
        qty, px, d = float(r['Unit']), float(r['Price']), r['Date of Trxn']
        lots = inv.setdefault(key, [])
        if qty > 0:
            lots.append({'qty': qty, 'price': px, 'date': d})
        elif qty < 0:
            need = -qty
            while need > 1e-9 and lots:
                l = lots[0]
                m = min(l['qty'], need)
                ev.append({'sell_date': d, 'type': key[0], 'stock': key[1], 'qty': m, 'buy_date': l['date'],
                           'buy_price': l['price'], 'sell_price': px})
                l['qty'] -= m
                need -= m
                if l['qty'] <= 1e-9:
                    lots.pop(0)
    sales = pd.DataFrame(ev, columns=['sell_date', 'type', 'stock', 'qty', 'buy_date', 'buy_price', 'sell_price'])
    if not sales.empty:
        sales['proceeds'] = sales['qty'] * sales['sell_price']
        sales['cost'] = sales['qty'] * sales['buy_price']
        sales['pnl'] = sales['proceeds'] - sales['cost']
        sales['term'] = ((sales['sell_date'] - sales['buy_date']).dt.days > 365).map({True: 'LT', False: 'ST'})
        sales['fy'] = sales['sell_date'].apply(fy_label)
    return sales, inv

@st.cache_data(ttl=3600)
def fy_hist_closes(stocks, start_iso, end_iso):
    return weekly_hist_closes(list(stocks), date.fromisoformat(start_iso), date.fromisoformat(end_iso))

def fy_reports(trades, entries):
    """Year-wise P&L and balance sheet. Every FY column is as at its 31 March (the current FY: as at today)."""
    today = ist_now().date()
    t = trades.copy()
    t['Date of Trxn'] = pd.to_datetime(t['Date of Trxn'])
    first = min([t['Date of Trxn'].min().date()] + ([entries['date'].min().date()] if len(entries) and entries['date'].notna().any() else []))
    fys, y = [], int(fy_label(first)[:4])
    while y <= int(fy_label(today)[:4]):
        fys.append(f"{y}-{str(y + 1)[2:]}")
        y += 1
    sales, _ = fy_fifo(t)
    stocks = tuple(sorted(t['Stock'].astype(str).str.strip().str.upper().unique()))
    hist = fy_hist_closes(stocks, (first - timedelta(days=10)).isoformat(), today.isoformat())
    cmp_now = {}
    if not portfolio_df.empty:
        cmp_now = {str(r['Stock']).strip().upper(): float(r['CMP']) for _, r in portfolio_df.iterrows() if float(r['CMP']) > 0}
    manual = {}
    if overrides_df is not None and not overrides_df.empty:
        manual = {str(k).strip().upper(): float(v) for k, v in zip(overrides_df['Stock'], overrides_df['Manual CMP']) if pd.notna(v)}
    ch = entries[entries['kind'].isin(['CHARGE', 'DP_CHARGE'])]
    out, unpriced = {}, set()
    prev_unreal = 0.0
    for fy in fys:
        asof = min(fy_end_date(fy), today)
        current = asof == today and fy_end_date(fy) >= today
        ts = pd.Timestamp(asof)
        # holdings at that date
        _, inv = fy_fifo(t, asof)
        mv = {'CORE': 0.0, 'SATELLITE': 0.0}
        cost_open = {'CORE': 0.0, 'SATELLITE': 0.0}
        for (ptype, stk), lots in inv.items():
            units = sum(l['qty'] for l in lots)
            if units <= 1e-9:
                continue
            cost = sum(l['qty'] * l['price'] for l in lots)
            h = hist.get(stk, pd.Series(dtype=float))
            h = h[h.index <= ts]
            if current and stk in cmp_now:
                px = cmp_now[stk]
            elif len(h) and (ts - h.index[-1]).days <= 6:
                px = float(h.iloc[-1])
            elif stk in manual:
                px = manual[stk]
            else:
                px = cost / units          # no price: carried at cost
                unpriced.add(stk)
            mv[ptype] = mv.get(ptype, 0.0) + units * px
            cost_open[ptype] = cost_open.get(ptype, 0.0) + cost
        unreal = sum(mv.values()) - sum(cost_open.values())
        # sales in this FY
        sy = sales[sales['fy'] == fy] if not sales.empty else sales
        stc = float(sy[sy['term'] == 'ST']['pnl'].sum()) if len(sy) else 0.0
        ltc = float(sy[sy['term'] == 'LT']['pnl'].sum()) if len(sy) else 0.0
        proceeds = float(sy['proceeds'].sum()) if len(sy) else 0.0
        cost_sold = float(sy['cost'].sum()) if len(sy) else 0.0
        c_fy = ch[ch['label'] == fy]
        sb = float(c_fy[c_fy['kind'] == 'CHARGE']['amount'].sum())
        dp = float(c_fy[c_fy['kind'] == 'DP_CHARGE']['amount'].sum())
        dv_all = entries[(entries['kind'] == 'DIVIDEND') & entries['date'].notna()]
        div_fy = float(dv_all[dv_all['date'].apply(lambda x: fy_label(x.date() if hasattr(x, 'date') else x)) == fy]['amount'].sum()) if len(dv_all) else 0.0
        div_cum = float(dv_all[dv_all['date'] <= ts]['amount'].sum()) if len(dv_all) else 0.0
        # cumulative to the date
        en = entries[entries['date'].notna() & (entries['date'] <= ts)]
        dep = float(en[en['kind'] == 'DEPOSIT']['amount'].sum())
        back = float(en[en['kind'] == 'TRANSFER_BACK']['amount'].sum())
        tt = t[t['Date of Trxn'] <= ts]
        amt = tt['Unit'].astype(float) * tt['Price'].astype(float)
        bought, sold_p = float(amt[amt > 0].sum()), float(-amt[amt < 0].sum())
        ch_cum = float(ch[ch['label'] <= fy]['amount'].sum())
        real_cum = float(sales[sales['sell_date'] <= ts]['pnl'].sum()) if not sales.empty else 0.0
        cash = dep - back - bought + sold_p - ch_cum
        out[fy] = {'asof': asof, 'current': current, 'proceeds': proceeds, 'cost_sold': cost_sold, 'stcg': stc, 'ltcg': ltc,
                   'sb': sb, 'dp': dp, 'div': div_fy, 'div_cum': div_cum, 'unreal': unreal, 'd_unreal': unreal - prev_unreal,
                   'mv_core': mv['CORE'], 'mv_sat': mv['SATELLITE'], 'cost_open': sum(cost_open.values()), 'cash': cash,
                   'capital': dep - back, 'real_net_cum': real_cum - ch_cum}
        prev_unreal = unreal
    return fys, out, sales, sorted(unpriced)

def render_fy_reports():
    ent, _bal = load_cash()
    fys, R, sales, unpriced = fy_reports(trades_df, ent)
    all_fys = fys
    if IS_MOBILE:   # narrow screen: one financial year at a time
        fys = [st.selectbox("Financial year", list(reversed(all_fys)), key="fy_mobile_pick")]
    cols = [f"FY {fy}" + (f" (to {R[fy]['asof']:%d-%b-%y})" if R[fy]['current'] else "") for fy in fys]
    HDR = "#e3eaf6"
    def line(label, key=None, fn=None, bold=False):
        cells = [(label, "#111", HDR) if bold else (label, None)]
        for fy in fys:
            v = fn(R[fy]) if fn else R[fy][key]
            cells.append((money(v, 0), "#111", HDR) if bold else (money(v, 0), pl_color(v) if key in ('stcg', 'ltcg') else None))
        return cells
    def head(label):
        return [(label, "#111", HDR)] + [("", "#111", HDR) for _ in fys]
    st.markdown("### 📘 Profit & Loss account")
    pl_rows = [
        line("Sale proceeds", 'proceeds'),
        line("Less: cost of shares sold (FIFO)", fn=lambda r: -r['cost_sold']),
        line("Short-term gain/(loss)  (held up to 12 months)", 'stcg'),
        line("Long-term gain/(loss)  (held over 12 months)", 'ltcg'),
        line("Realized profit/(loss)", fn=lambda r: r['stcg'] + r['ltcg'], bold=True),
        line("Less: Statutory & Broker charges", fn=lambda r: -r['sb']),
        line("Less: DP charges", fn=lambda r: -r['dp']),
        line("Net realized profit/(loss)", fn=lambda r: r['stcg'] + r['ltcg'] - r['sb'] - r['dp'], bold=True),
        line("Add: Dividend income", 'div'),
        line("Net realized profit/(loss) incl. dividends", fn=lambda r: r['stcg'] + r['ltcg'] - r['sb'] - r['dp'] + r['div'], bold=True),
        line("Add: change in unrealized gain/(loss) during the year", 'd_unreal'),
        line("Total profit/(loss) for the year", fn=lambda r: r['stcg'] + r['ltcg'] - r['sb'] - r['dp'] + r['div'] + r['d_unreal'], bold=True),
    ]
    render_compact_table(["Particulars"] + cols, pl_rows, left_cols=(0,), total_last=True, font_px=12, fit=True, shrink=True)
    st.markdown("### 📗 Balance Sheet")
    bs_rows = [
        head("ASSETS"),
        line("Equity shares at market value: Core", 'mv_core'),
        line("Equity shares at market value: Satellite", 'mv_sat'),
        line("Cash in broker accounts (derived)", 'cash'),
        line("Total assets", fn=lambda r: r['mv_core'] + r['mv_sat'] + r['cash'], bold=True),
        head("CAPITAL & RESERVES"),
        line("Net capital introduced (Deposits − Transferred back)", 'capital'),
        line("Realized profit/(loss) to date, net of charges", 'real_net_cum'),
        line("Unrealized gain/(loss) on holdings", 'unreal'),
        line("Total capital & reserves", fn=lambda r: r['capital'] + r['real_net_cum'] + r['unreal'], bold=True),
    ]
    render_compact_table(["Particulars"] + cols, bs_rows, left_cols=(0,), total_last=True, font_px=12, fit=True, shrink=True)
    st.caption("Memo: holdings at cost  " + "  |  ".join(f"FY {fy}: {money(R[fy]['cost_open'], 0)}" for fy in fys))
    st.caption("Memo: dividends received to date (credited to your bank, so not in the broker-cash line above)  " +
               "  |  ".join(f"FY {fy}: {money(R[fy]['div_cum'], 0)}" for fy in fys))
    # ---- Growth on net capital employed ----
    st.markdown("### 📈 Growth on net capital employed")
    def _val(r):
        return r['mv_core'] + r['mv_sat'] + r['cash']
    def _prev(fy):
        i = all_fys.index(fy)
        return R[all_fys[i - 1]] if i > 0 else None
    def _pct(v, base):
        return "-" if not base else f"{v / base:.1%}"
    def g_line(label, fn, pct=False, bold=False):
        cells = [(label, "#111", HDR) if bold else (label, None)]
        for fy in fys:
            v = fn(fy, R[fy], _prev(fy))
            if pct:
                txt, num = v
                cells.append((txt, "#111", HDR) if bold else (txt, pl_color(num) if num is not None else None))
            else:
                cells.append((money(v, 0), "#111", HDR) if bold else (money(v, 0), None))
        return cells
    def _gain(r):
        return _val(r) - r['capital']
    def _gain_prev(pr):
        return _gain(pr) if pr else 0.0
    def _base(r, pr):          # value at the start of the year + capital added during it
        return (_val(pr) if pr else 0.0) + r['capital'] - (pr['capital'] if pr else 0.0)
    g_rows = [
        g_line("Net capital added during the year", lambda fy, r, pr: r['capital'] - (pr['capital'] if pr else 0.0)),
        g_line("Net capital deployed to date", lambda fy, r, pr: r['capital']),
        g_line("Total value at year end (shares + broker cash)", lambda fy, r, pr: _val(r)),
        g_line("Gain to date", lambda fy, r, pr: _gain(r)),
        g_line("Growth to date on net capital", lambda fy, r, pr: (_pct(_gain(r), r['capital']), _gain(r) / r['capital'] if r['capital'] else None), pct=True, bold=True),
        g_line("Gain to date incl. dividends", lambda fy, r, pr: _gain(r) + r['div_cum']),
        g_line("Growth to date incl. dividends", lambda fy, r, pr: (_pct(_gain(r) + r['div_cum'], r['capital']), (_gain(r) + r['div_cum']) / r['capital'] if r['capital'] else None), pct=True, bold=True),
        g_line("Gain during the year", lambda fy, r, pr: _gain(r) - _gain_prev(pr)),
        g_line("Growth during the year (on opening value + capital added)", lambda fy, r, pr: (_pct(_gain(r) - _gain_prev(pr), _base(r, pr)), (_gain(r) - _gain_prev(pr)) / _base(r, pr) if _base(r, pr) else None), pct=True, bold=True),
        g_line("Growth during the year incl. dividends", lambda fy, r, pr: (_pct(_gain(r) - _gain_prev(pr) + r['div'], _base(r, pr)), (_gain(r) - _gain_prev(pr) + r['div']) / _base(r, pr) if _base(r, pr) else None), pct=True, bold=True),
    ]
    render_compact_table(["Particulars"] + cols, g_rows, left_cols=(0,), total_last=False, font_px=12, fit=True, shrink=True)
    st.caption("Overall growth = the last column (to date). Gain = total value (shares at market + broker cash) − net capital deployed, after all broker charges. "
               "Growth during the year = gain made in the year ÷ (value at the start of the year + capital added in it). "
               "These are simple percentages on the money put in, not time-weighted; the XIRR on the Overview page allows for when each deposit was made.")
    last = R[all_fys[-1]]
    typed = audit_cash_total()
    if abs(typed - last['cash']) >= 1:
        st.warning(f"Cash in the Balance Sheet is worked out from your deposits, transfers, trades and charges: {money(last['cash'], 0)}. "
                   f"The cash balance you entered in the Cash Flow tab is {money(typed, 0)} (difference {money(typed - last['cash'], 0)}). "
                   "A difference usually means a deposit, withdrawal, dividend or charge not yet entered.")
    if unpriced:
        st.warning("No closing price found for: " + ", ".join(unpriced) + ". Those holdings are carried at cost in the affected years.")
    st.caption("Financial year = 1 April to 31 March. Realized gains use FIFO and the holding period from buy date to sale date. "
               "Year-end values use the closing price of the last trading day on or before 31 March (current year: latest price). "
               "Charges and dividends are taken from the Cash Flow tab (dividends by ex-date, in the financial year they fall in). "
               "Dividends are shown as income in the Profit & Loss account; they go to your bank, so the Balance Sheet's broker cash does not include them.")
    with st.expander("🔎 Sales behind the realized profit/(loss)"):
        if sales.empty:
            st.caption("No sales yet.")
        else:
            pick = st.selectbox("Financial year", list(reversed(fys)), key="fy_sales_pick")
            sd = sales[sales['fy'] == pick].sort_values('sell_date').copy()
            if sd.empty:
                st.caption("No sales in this year.")
            else:
                sd['Sell date'] = sd['sell_date'].dt.strftime('%d-%b-%Y')
                sd['Buy date'] = sd['buy_date'].dt.strftime('%d-%b-%Y')
                sd = sd.rename(columns={'type': 'Type', 'stock': 'Stock', 'qty': 'Qty', 'buy_price': 'Buy price', 'sell_price': 'Sell price',
                                        'pnl': 'Profit/(loss)', 'term': 'Term'})
                st.dataframe(sd[['Stock', 'Type', 'Buy date', 'Sell date', 'Qty', 'Buy price', 'Sell price', 'Profit/(loss)', 'Term']]
                             .style.format({'Qty': '{:,.0f}', 'Buy price': '₹{:,.2f}', 'Sell price': '₹{:,.2f}', 'Profit/(loss)': '₹{:,.2f}'}),
                             use_container_width=True, hide_index=True)

PAGES = ["Dashboard Overview", "Core Holdings", "Satellite Holdings",
         "Profit/Loss", "Weekly Unrealized P/L", "Core & Satellite Audit", "FY P&L and Balance Sheet", "Individual Stock", "Trailing Stop Loss", "Tranche Stop-Loss Risk", "Trading Journal", "Trade Book & Add Trade", "Cash Flow", "Alerts"]

def do_logout():
    st.session_state["authenticated"] = False

def do_refresh():
    st.cache_data.clear()

NAV_LABELS = {
    "Dashboard Overview": "🏠 Overview", "Core Holdings": "🎯 Core", "Satellite Holdings": "🚀 Satellite",
    "Profit/Loss": "📉 Profit/Loss", "Weekly Unrealized P/L": "📅 Weekly", "Core & Satellite Audit": "🧾 Audit", "FY P&L and Balance Sheet": "🏦 FY Reports", "Individual Stock": "🔍 Stock", "Trailing Stop Loss": "🛡️ Trailing SL", "Tranche Stop-Loss Risk": "📐 Tranche SL Risk", "Trading Journal": "📓 Journal", "Trade Book & Add Trade": "📒 Trades", "Cash Flow": "💰 Cash Flow", "Alerts": "🔔 Alerts",
}

def _nav_changed():
    """Phone menu: tapping the highlighted button again would clear the choice; keep the current page."""
    v = st.session_state.get("nav_page")
    if v is None:
        st.session_state["nav_page"] = st.session_state.get("_last_page", PAGES[0])
    else:
        st.session_state["_last_page"] = v

# a page name saved by an older version of the menu (e.g. "Trade Book" / "Add Trade") would break the menu
for _k in ("nav_page", "_last_page"):
    if _k in st.session_state and st.session_state[_k] not in PAGES:
        st.session_state[_k] = PAGES[0]

if IS_MOBILE:
    st.session_state.setdefault("nav_page", PAGES[0])
    st.session_state.setdefault("_last_page", st.session_state["nav_page"])
    # every menu link is visible at once (wraps onto a few rows) — one tap to switch page
    page = st.pills("Menu", PAGES, selection_mode="single", key="nav_page",
                    format_func=lambda p: NAV_LABELS[p], label_visibility="collapsed",
                    on_change=_nav_changed)
    if page is None:
        page = st.session_state.get("_last_page", PAGES[0])
    with st.expander("🔄 Refresh prices / Logout"):
        st.button("🔄 Refresh Prices", on_click=do_refresh, use_container_width=True)
        st.button("Logout", on_click=do_logout, use_container_width=True)
else:
    st.sidebar.title("📌 Menu")
    page = st.sidebar.radio("Go to", PAGES, key="nav_page")

    if st.sidebar.button("Logout"):
        st.session_state["authenticated"] = False
        st.rerun()

    if st.sidebar.button("🔄 Refresh Prices"):
        st.cache_data.clear()
        st.rerun()

# --- KPI METRICS CARDS ---
if not portfolio_df.empty:
    curr_holdings = portfolio_df[portfolio_df['Units'] > 0]
    total_val = curr_holdings['Total_Value'].sum()
    total_cost = curr_holdings['Total_Cost'].sum()
    unrealized_pl = curr_holdings['Unrealized_PL'].sum()
    realized_pl = portfolio_df['Realized_PL'].sum()

    unreal_pct = (unrealized_pl / total_cost * 100) if total_cost > 0 else 0
    kpi_grid([
        ("Current Value", money(total_val), None, None),
        ("Total Invested", money(total_cost), None, None),
        ("Unrealized P&L", money(unrealized_pl), f"{unreal_pct:+.2f}%", pl_color(unrealized_pl)),
        ("Realized P&L", money(realized_pl), None, None),
    ])

st.markdown("---")

# --- PAGES ---
FORMAT_DICT = {
    'Avg_Cost': '₹{:.2f}', 'Total_Cost': '₹{:.2f}', 'CMP': '₹{:.2f}',
    'Total_Value': '₹{:.2f}', 'Unrealized_PL': '₹{:.2f}',
    'Realized_PL': '₹{:.2f}', 'Total_Net_Gain': '₹{:.2f}', 'IC(%)': '{:.1%}',
    'Yest_Close': '₹{:.2f}', 'Day_Change': '₹{:.2f}'
}

def render_totals_bar(df, color):
    """Bottom-of-page totals as four small tiles."""
    unreal, real, net = df['Unrealized_PL'].sum(), df['Realized_PL'].sum(), df['Total_Net_Gain'].sum()
    kpi_grid([
        ("Total Cost", money(df['Total_Cost'].sum()), None, None),
        ("Unrealized P&L", money(unreal), None, None, pl_color(unreal)),
        ("Realized P&L", money(real), None, None, pl_color(real)),
        ("Total Net Gain", money(net), None, None, pl_color(net)),
    ], small=True)

def go_to_stock(label):
    """Button callback: jump to the Individual Stock page with this stock pre-selected."""
    st.session_state["nav_page"] = "Individual Stock"
    st.session_state["_last_page"] = "Individual Stock"
    st.session_state["ind_stock_choice"] = label

def stock_label(ptype, stock, is_open=True):
    """Label used by the Individual Stock selector."""
    return f"{ptype} — {stock}" + ("" if is_open else "  (closed)")

def _link_listener():
    """One tiny script (per page load) that turns clicks on a table's stock link into a click on the matching hidden chip."""
    import streamlit.components.v1 as components
    components.html("""<script>
const P = window.parent, d = P.document;
if (P.__stkH) d.removeEventListener('click', P.__stkH, true);
P.__stkH = function (e) {
  const a = e.target.closest && e.target.closest('a.stk-link');
  if (!a) return;
  e.preventDefault();
  const box = d.querySelector('.st-key-hp_' + a.dataset.pill);
  if (!box) return;
  const b = Array.from(box.querySelectorAll('button')).find(x => x.innerText.trim() === a.dataset.stock);
  if (b) b.click();
};
d.addEventListener('click', P.__stkH, true);
</script>""", height=0)

def stock_link_pills(ptype, stocks, key, closed=()):
    """Desktop: a row of clickable stock chips; picking one opens its Individual Stock page."""
    if not stocks:
        return
    closed = set(closed)

    def _open():
        picked = st.session_state.get(key)
        st.session_state[key] = None          # reset so the same chip can be used again later
        if picked:
            go_to_stock(stock_label(ptype, picked, picked not in closed))

    # the chips stay in the page (hidden); the stock names inside the tables click them
    with st.container(key=f"hp_{key}"):
        st.pills("🔍 Open a stock's analysis", list(stocks), selection_mode="single", key=key, on_change=_open)
    _link_listener()

def stock_toggle_pills(stocks, key, state_key, ptype):
    """Hidden chips behind the small '+% / −%' marker next to a stock name: each click adds / removes the stock
    from the set kept in session_state[state_key]."""
    if not stocks:
        return
    def _flip():
        picked = st.session_state.get(key)
        st.session_state[key] = None
        if picked:
            cur = set(st.session_state.get(state_key, []))
            cur.symmetric_difference_update({f"{ptype}|{picked}"})
            st.session_state[state_key] = sorted(cur)
    with st.container(key=f"hp_{key}"):
        st.pills("Show % change", list(stocks), selection_mode="single", key=key, on_change=_flip)
    _link_listener()

def render_holdings_grid(df, ptype):
    """Core / Satellite holdings. Phone: a tappable stock link + small card per holding.
    Computer: the same compact bordered table as the Dashboard Overview, with a row of
    stock buttons above it that open the Individual Stock analysis."""
    if IS_MOBILE:
        for i, (_, r) in enumerate(df.iterrows(), start=1):
            st.button(f"{i}.  {r['Stock']}", key=f"hold_{ptype}_{i}_{r['Stock']}", type="tertiary",
                      on_click=go_to_stock, args=(f"{ptype} — {r['Stock']}",))
            render_cards([card_html(items=[
                ("CMP", money(r['CMP']), None), ("Units", f"{int(r['Units']):,}", None),
                ("Avg", money(r['Avg_Cost']), None), ("Invested", money(r['Total_Cost']), None),
                ("Value", money(r['Total_Value']), None), ("Unrealized", money(r['Unrealized_PL']), pl_color(r['Unrealized_PL'])),
                ("Realized", money(r['Realized_PL']), None), ("Net gain", money(r['Total_Net_Gain']), None),
                ("IC(%)", f"{r['IC(%)']:.1%}", None),
            ])])
        render_cards([card_html(title="Total", right=money(df['Total_Value'].sum()), total=True,
                                items=[("Total value", money(df['Total_Value'].sum()), None),
                                       ("IC(%)", f"{df['IC(%)'].sum():.1%}", None)])])
        st.caption("IC(%) = Total_Cost ÷ (all shares held at cost + cash in the broker accounts).")
        return

    stock_link_pills(ptype, df['Stock'].tolist(), f"open_stock_{ptype}")
    render_overview_open("", df, heading=False, sum_value_alloc=True, fit=True, ptype=ptype)
    st.caption("**IC(%)** = Total_Cost ÷ (all shares held at cost + cash), where cash = Deposits − Transferred Back − purchases "
               "+ sale proceeds − charges (worked out from your records, both accounts).  "
               "**Return_%** = Unrealized_PL ÷ Total_Cost.  "
               "Shading of Unrealized_PL to Total_Net_Gain follows Return_%: negative = light red, 0–25% = light blue, above 25% = green.")

def day_change_total(df):
    s = df['Day_Change']
    return s.s
