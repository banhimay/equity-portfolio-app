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
        cur.execute("""CREATE TABLE IF NOT EXISTS notes (
            id serial PRIMARY KEY, note_date date NOT NULL, title text, body text NOT NULL,
            created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now())""")
        cur.execute("""CREATE TABLE IF NOT EXISTS watchlist_links (
            id serial PRIMARY KEY, week_no int NOT NULL, week_date date NOT NULL, url text NOT NULL, label text,
            created_at timestamptz NOT NULL DEFAULT now())""")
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

# ---- Notes & weekly TradingView watchlist links (Postgres) ----
def notes_list():
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, note_date, coalesce(title,''), body FROM notes ORDER BY note_date DESC, id DESC")
        return cur.fetchall()

def note_add(d, title, body):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("INSERT INTO notes (note_date, title, body) VALUES (%s,%s,%s)", (d, (title or "").strip() or None, body.strip()))

def note_update(nid, d, title, body):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("UPDATE notes SET note_date=%s, title=%s, body=%s, updated_at=now() WHERE id=%s",
                    (d, (title or "").strip() or None, body.strip(), int(nid)))

def note_delete(nid):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("DELETE FROM notes WHERE id=%s", (int(nid),))

def wl_list():
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, week_no, week_date, url, coalesce(label,'') FROM watchlist_links ORDER BY week_date DESC, week_no DESC, id DESC")
        return cur.fetchall()

def wl_add(week_no, d, url, label):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("INSERT INTO watchlist_links (week_no, week_date, url, label) VALUES (%s,%s,%s,%s)",
                    (int(week_no), d, url.strip(), (label or "").strip() or None))

def wl_update(wid, week_no, d, url, label):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("UPDATE watchlist_links SET week_no=%s, week_date=%s, url=%s, label=%s WHERE id=%s",
                    (int(week_no), d, url.strip(), (label or "").strip() or None, int(wid)))

def wl_delete(wid):
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("DELETE FROM watchlist_links WHERE id=%s", (int(wid),))

def last_saturday(today):
    """The most recent Saturday on or before today."""
    return today - timedelta(days=(today.weekday() - 5) % 7)

PAGES = ["Dashboard Overview", "Core Holdings", "Satellite Holdings",
         "Profit/Loss", "Weekly Unrealized P/L", "Core & Satellite Audit", "FY P&L and Balance Sheet", "Individual Stock", "Trailing Stop Loss", "Tranche Stop-Loss Risk", "Trading Journal", "Trade Book & Add Trade", "Cash Flow", "Alerts", "Notes"]

def do_logout():
    st.session_state["authenticated"] = False

def do_refresh():
    st.cache_data.clear()

NAV_LABELS = {
    "Dashboard Overview": "🏠 Overview", "Core Holdings": "🎯 Core", "Satellite Holdings": "🚀 Satellite",
    "Profit/Loss": "📉 Profit/Loss", "Weekly Unrealized P/L": "📅 Weekly", "Core & Satellite Audit": "🧾 Audit", "FY P&L and Balance Sheet": "🏦 FY Reports", "Individual Stock": "🔍 Stock", "Trailing Stop Loss": "🛡️ Trailing SL", "Tranche Stop-Loss Risk": "📐 Tranche SL Risk", "Trading Journal": "📓 Journal", "Trade Book & Add Trade": "📒 Trades", "Cash Flow": "💰 Cash Flow", "Alerts": "🔔 Alerts", "Notes": "📝 Notes",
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
    return s.sum() if s.notna().any() else float('nan')

def tranche_count(ptype, stock, cmp_):
    lots = get_remaining_lots(processed_trades, ptype, stock)
    if not lots:
        return None
    return sum(1 for l in lots if l['price'] > 0)     # ₹0 bonus lots are not tranches

def render_overview_open(title, df, heading=True, sum_value_alloc=False, link_type=None, fit=False, ptype=None):
    pill_key = f"ov_open_{link_type}" if link_type else (f"open_stock_{ptype}" if ptype else None)
    if heading:
        st.markdown(f"#### {title} ({len(df)})")
    if df.empty:
        st.caption("No open positions.")
        return
    rows = []
    cards = []
    # Dashboard Overview only: which holdings can take their next tranche right now (price and budget rules, see the stock page planner)
    _show_next = bool(link_type and not ptype)
    _nxt = {}
    if _show_next:
        _plans, _icb = load_tranche_plans(), ic_base_global()
        for _, _r in df.iterrows():
            try:
                _lots = get_remaining_lots(processed_trades, link_type, _r['Stock'])
                _k = sum(1 for l in _lots if l['price'] > 0)
                _pc, _nn = _plans.get((link_type, _r['Stock']), (PLAN_DEFAULT_PCT, default_plan_n(_k)))
                _pl = tranche_plan_calc(_lots, float(_r['CMP']), _icb, _pc, _nn) if _lots else None
                if _pl and _pl['eligible']:
                    _nxt[_r['Stock']] = _pl
            except Exception:
                pass
    if link_type and not IS_MOBILE:
        stock_link_pills(link_type, df['Stock'].tolist(), f"ov_open_{link_type}")
    for i, (_, r) in enumerate(df.iterrows(), start=1):
        # CMP is coloured by today's move: above yesterday's close = green, below = red
        cmp_color = None
        if pd.notna(r['Yest_Close']) and r['CMP'] > 0 and r['CMP'] != r['Yest_Close']:
            cmp_color = UP if r['CMP'] > r['Yest_Close'] else DOWN
        cards.append(card_html(
            title=f"{i}. {r['Stock']}", right=money(r['CMP']), right_color=cmp_color,
            items=[("Units", f"{int(r['Units']):,}", None), ("Avg", money(r['Avg_Cost']), None),
                   ("Yest", money(r['Yest_Close']), None), ("1 Day", money(r['Day_Change']), pl_color(r['Day_Change'])),
                   ("Invested", money(r['Total_Cost']), None), ("Value", money(r['Total_Value']), None),
                   ("Unrealized", money(r['Unrealized_PL']), None), ("Realized", money(r['Realized_PL']), None),
                   ("Net gain", money(r['Total_Net_Gain']), None), ("IC(%)", f"{r['IC(%)']:.1%}", None)]
                  + ([("Next tranche", f"➕ T{_nxt[r['Stock']]['next_no']} · qty {_nxt[r['Stock']]['qty']}", UP)] if r['Stock'] in _nxt else [])))
        # Return_% = Unrealized_PL / Total_Cost; it shades Unrealized_PL..Total_Net_Gain:
        # negative = light red, 0-25% = light blue, above 25% = green
        ret = (r['Unrealized_PL'] / r['Total_Cost']) if r['Total_Cost'] else 0.0
        shade = "#f6c6c6" if ret < 0 else ("#c9def5" if ret <= 0.25 else "#b5e3b0")
        rows.append([
            (i, None), (("LINK", pill_key, r['Stock']) if pill_key else r['Stock'], None), (f"{int(r['Units']):,}", None),
            (money(r['Avg_Cost']), None), (money(r['Total_Cost']), None),
            (money(r['CMP']), cmp_color), (money(r['Yest_Close']), None),
            (money(r['Day_Change']), pl_color(r['Day_Change'])),
            (money(r['Total_Value']), None), (money(r['Unrealized_PL']), "#111", shade),
            (money(r['Realized_PL']), "#111", shade), (money(r['Total_Net_Gain']), "#111", shade),
            (f"{r['IC(%)']:.1%}", None), (f"{ret:.1%}", None),
            ("—" if (tc := tranche_count(ptype or link_type or r.get('Type'), r['Stock'], r['CMP'])) is None else tc, None),
        ] + ([(f"➕ T{_nxt[r['Stock']]['next_no']} · qty {_nxt[r['Stock']]['qty']}", UP) if r['Stock'] in _nxt else ("", None)] if _show_next else []))
    tot = day_change_total(df)
    val_sum, alloc_sum, cost_sum = df['Total_Value'].sum(), df['IC(%)'].sum(), df['Total_Cost'].sum()
    unreal_sum = df['Unrealized_PL'].sum()
    if IS_MOBILE:
        extra = [("Total invested", money(cost_sum), None), ("Total value", money(val_sum), None),
                 ("Unrealized", money(unreal_sum), pl_color(unreal_sum)), ("IC(%)", f"{alloc_sum:.1%}", None)]
        total_card = card_html(title="Total 1_Day_Change", right=money(tot), right_color=pl_color(tot),
                               items=extra, total=True)
        if link_type:
            for i, ((_, r), card) in enumerate(zip(df.iterrows(), cards), start=1):
                st.button(f"{i}.  {r['Stock']}", key=f"ovb_{link_type}_{i}_{r['Stock']}", type="tertiary",
                          on_click=go_to_stock, args=(stock_label(link_type, r['Stock']),))
                render_cards([card])
            render_cards([total_card])
        else:
            render_cards(cards + [total_card])
        return
    tail = [(money(val_sum), None), (money(unreal_sum), pl_color(unreal_sum)), ("", None), ("", None),
            (f"{alloc_sum:.1%}", None), (f"{(unreal_sum / cost_sum):.1%}" if cost_sum else "-", None), ("", None)] + ([("", None)] if _show_next else [])
    rows.append([("", None), ("Total", None), ("", None), ("", None), (money(cost_sum), None), ("", None), ("", None),
                 (money(tot), pl_color(tot))] + tail)
    render_compact_table(
        ['#', 'Stock', 'Units', 'Avg_Cost', 'Total_Cost', 'CMP', 'Yest_Close', '1_Day_Change',
         'Total_Value', 'Unrealized_PL', 'Realized_PL', 'Total_Net_Gain', 'IC(%)', 'Return_%', 'Tranche'] + (['Next\ntranche'] if _show_next else []),
        rows, left_cols=(1,), total_last=True, font_px=12 if (link_type or fit) else 13, fit=bool(link_type) or fit,
        shrink=bool(link_type)
    )
    if _nxt:
        st.caption("**➕ T_n · qty q** = this holding can take its next tranche now: today's price is at least 6% above the last tranche and the "
                   "stock's budget (6–8% of IC, set on its stock page; first time 7% and 3 tranches) has room. q is the quantity to buy.")

def render_day_change_summary(core_df, sat_df):
    core_t, sat_t = day_change_total(core_df), day_change_total(sat_df)
    both = [x for x in (core_t, sat_t) if pd.notna(x)]
    grand = sum(both) if both else float('nan')
    kpi_grid([
        ("Core 1_Day_Change", money(core_t), None, None, pl_color(core_t)),
        ("Satellite 1_Day_Change", money(sat_t), None, None, pl_color(sat_t)),
        ("Total 1_Day_Change", money(grand), None, None, pl_color(grand)),
    ], small=True)

def render_overview_booked(title, df, trades):
    """P/L booked = every stock with at least one sale: fully squared off and partially sold."""
    ptype_b = str(df['Type'].iloc[0]) if len(df) else ""
    rows_data = []
    for _, r in df.iterrows():
        lots = build_closed_lots_table(trades, r['Type'], r['Stock'])
        if lots.empty:
            continue
        cost, proceeds, pl = lots['Invested'].sum(), lots['Proceeds'].sum(), lots['Realized P/L'].sum()
        rows_data.append({
            'Stock': r['Stock'],
            'Status': 'Squared off' if r['Units'] == 0 else 'Partial',
            'Units_Left': int(r['Units']), 'Qty_Sold': lots['Qty'].sum(),
            'Cost': cost, 'Proceeds': proceeds, 'PL': pl,
            'Ret': (pl / cost) if cost else float('nan'),
            'Last_Sale': lots['Sell Date'].max(),
        })
    if not rows_data:
        st.markdown(f"#### {title} (0)")
        st.caption("No sales booked yet.")
        return
    rows_data.sort(key=lambda d: d['PL'], reverse=True)   # Realized_PL, largest to smallest
    if IS_MOBILE:
        t_cost = sum(d['Cost'] for d in rows_data)
        t_proc = sum(d['Proceeds'] for d in rows_data)
        t_pl = sum(d['PL'] for d in rows_data)
        cards = []
        for i, d in enumerate(rows_data, start=1):
            c = pl_color(d['PL'])
            cards.append(card_html(
                title=f"{i}. {d['Stock']}", badge=d['Status'], right=money(d['PL']), right_color=c,
                items=[("Qty sold", f"{d['Qty_Sold']:,.0f}", None), ("Units left", f"{d['Units_Left']:,}", None),
                       ("Cost", money(d['Cost']), None), ("Proceeds", money(d['Proceeds']), None),
                       ("Return", "-" if pd.isna(d['Ret']) else f"{d['Ret']:.1%}", c),
                       ("Last sale", fmt_date(d['Last_Sale']), None)]))
        cards.append(card_html(
            title="Total", right=money(t_pl), right_color=pl_color(t_pl), total=True,
            items=[("Cost", money(t_cost), None), ("Proceeds", money(t_proc), None),
                   ("Return", f"{t_pl / t_cost:.1%}" if t_cost else "-", pl_color(t_pl))]))
        with st.expander(f"{title} ({len(rows_data)})  ·  {money(t_pl)}", expanded=False):
            for i, d in enumerate(rows_data, start=1):
                st.button(f"{i}.  {d['Stock']}", key=f"bkb_{ptype_b}_{i}_{d['Stock']}", type="tertiary",
                          on_click=go_to_stock, args=(stock_label(ptype_b, d['Stock'], d['Units_Left'] > 0),))
                render_cards([cards[i - 1]])
            render_cards([cards[-1]])
        return
    st.markdown(f"#### {title} ({len(rows_data)})")
    stock_link_pills(ptype_b, [d['Stock'] for d in rows_data], f"bk_open_{ptype_b}",
                     closed=[d['Stock'] for d in rows_data if d['Units_Left'] == 0])
    rows = []
    for i, d in enumerate(rows_data, start=1):
        c = pl_color(d['PL'])
        rows.append([
            (i, None), (("LINK", f"bk_open_{ptype_b}", d['Stock']), None), (d['Status'], None), (f"{d['Units_Left']:,}", None),
            (f"{d['Qty_Sold']:,.0f}", None), (money(d['Cost']), None), (money(d['Proceeds']), None),
            (money(d['PL']), c), ("-" if pd.isna(d['Ret']) else f"{d['Ret']:.1%}", c),
            (fmt_date(d['Last_Sale']), None),
        ])
    t_cost = sum(d['Cost'] for d in rows_data)
    t_proc = sum(d['Proceeds'] for d in rows_data)
    t_pl = sum(d['PL'] for d in rows_data)
    rows.append([("", None), ("Total", None), ("", None), ("", None),
                 (f"{sum(d['Qty_Sold'] for d in rows_data):,.0f}", None),
                 (money(t_cost), None), (money(t_proc), None), (money(t_pl), pl_color(t_pl)),
                 (f"{t_pl / t_cost:.1%}" if t_cost else "-", pl_color(t_pl)), ("", None)])
    render_compact_table(
        ['#', 'Stock', 'Status', 'Units_Left', 'Qty_Sold', 'Cost_of_Sold', 'Sale_Proceeds',
         'Realized_PL', 'Return_%', 'Last_Sale'],
        rows, left_cols=(1, 2), total_last=True, font_px=12, fit=True, shrink=True
    )

def render_pl_booked(title, df, is_loss):
    """Squared-off stocks only. Avg_Cost = average buy price of the units sold (FIFO).
    The Realized_PL total at the bottom is highlighted (red for losses, green for profits)."""
    st.markdown(f"#### {title} ({len(df)})")
    if df.empty:
        st.caption("None yet.")
        return
    total = df['Realized_PL'].sum()
    tint, ink = ("#FDE2E2", "#B71C1C") if is_loss else ("#DFF5E1", "#1B5E20")
    kind = "loss" if is_loss else "profit"
    if IS_MOBILE:
        for i, (_, r) in enumerate(df.iterrows(), start=1):
            c = pl_color(r['Realized_PL'])
            st.button(f"{i}.  {r['Stock']}", key=f"plb_{kind}_{r['Type']}_{i}_{r['Stock']}", type="tertiary",
                      on_click=go_to_stock, args=(stock_label(r['Type'], r['Stock'], False),))
            render_cards([card_html(
                badge=r['Type'], right=money(r['Realized_PL']), right_color=c,
                items=[("Avg cost", money(r['Avg_Cost']), None), ("CMP", money(r['CMP']), None)])])
        render_cards([card_html(title="Total Realized_PL", right=money(total), right_color=ink,
                                total=True, bg=tint)])
        return
    for ptype in sorted(df['Type'].unique()):   # clickable stock names open the Individual Stock page
        stock_link_pills(ptype, df.loc[df['Type'] == ptype, 'Stock'].tolist(), f"plb_open_{kind}_{ptype}",
                         closed=df.loc[df['Type'] == ptype, 'Stock'].tolist())
    rows = []
    for i, (_, r) in enumerate(df.iterrows(), start=1):
        rows.append([
            (i, None), (r['Type'], None), (("LINK", f"plb_open_{kind}_{r['Type']}", r['Stock']), None),
            (money(r['Avg_Cost']), None), (money(r['Total_Cost']), None), (money(r['CMP']), None),
            (money(r['Total_Value']), None), (money(r['Unrealized_PL']), None),
            (money(r['Realized_PL']), pl_color(r['Realized_PL'])), (money(r['Total_Net_Gain']), None),
        ])
    rows.append([("", None), ("", None), ("Total", None), ("", None), ("", None), ("", None),
                 ("", None), ("", None), (money(total), ink, tint), ("", None)])
    render_compact_table(
        ['#', 'Type', 'Stock', 'Avg_Cost', 'Total_Cost', 'CMP', 'Total_Value',
         'Unrealized_PL', 'Realized_PL', 'Total_Net_Gain'],
        rows, left_cols=(1, 2), total_last=True, font_px=13
    )

def render_pl_partial(title, df, trades, is_loss=False):
    """Stocks that are still held but have already sold some units (partially realized), at a profit or a loss.
    Figures cover only the units sold (FIFO); Avg_Cost = average buy price of those units."""
    rows_data = []
    for _, r in df.iterrows():
        lots = build_closed_lots_table(trades, r['Type'], r['Stock'])
        if lots.empty:
            continue
        qty, cost, proceeds, pl = lots['Qty'].sum(), lots['Invested'].sum(), lots['Proceeds'].sum(), lots['Realized P/L'].sum()
        rows_data.append({'Type': r['Type'], 'Stock': r['Stock'], 'Units_Left': int(r['Units']), 'Qty': qty,
                          'Avg': (cost / qty) if qty else 0.0, 'Cost': cost, 'Proceeds': proceeds, 'PL': pl,
                          'Ret': (pl / cost) if cost else float('nan')})
    rows_data.sort(key=lambda d: d['PL'], reverse=not is_loss)
    st.markdown(f"#### {title} ({len(rows_data)})")
    if not rows_data:
        st.caption("None yet.")
        return
    t_qty = sum(d['Qty'] for d in rows_data)
    t_cost = sum(d['Cost'] for d in rows_data)
    t_proc = sum(d['Proceeds'] for d in rows_data)
    t_pl = sum(d['PL'] for d in rows_data)
    tint, ink = ("#FDE2E2", "#B71C1C") if is_loss else ("#DFF5E1", "#1B5E20")
    kind = "loss" if is_loss else "profit"
    if IS_MOBILE:
        for i, d in enumerate(rows_data, start=1):
            st.button(f"{i}.  {d['Stock']}", key=f"ppb_{kind}_{d['Type']}_{i}_{d['Stock']}", type="tertiary",
                      on_click=go_to_stock, args=(stock_label(d['Type'], d['Stock']),))
            render_cards([card_html(badge=d['Type'], items=[
                ("Realized", money(d['PL']), pl_color(d['PL'])), ("Return", "-" if pd.isna(d['Ret']) else f"{d['Ret']:.1%}", None),
                ("Units left", f"{d['Units_Left']:,}", None), ("Qty sold", f"{d['Qty']:,.0f}", None),
                ("Avg cost", money(d['Avg']), None), ("Proceeds", money(d['Proceeds']), None)])])
        render_cards([card_html(title="Total Realized_PL", right=money(t_pl), right_color=ink, total=True, bg=tint,
                                items=[("Qty sold", f"{t_qty:,.0f}", None), ("Cost of sold", money(t_cost), None),
                                       ("Proceeds", money(t_proc), None)])])
        return
    # one chip row per type would mix labels, so link by the type each stock belongs to
    for ptype in sorted({d['Type'] for d in rows_data}):
        stock_link_pills(ptype, [d['Stock'] for d in rows_data if d['Type'] == ptype], f"pp_open_{kind}_{ptype}")
    rows = []
    for i, d in enumerate(rows_data, start=1):
        rows.append([(i, None), (d['Type'], None), (("LINK", f"pp_open_{kind}_{d['Type']}", d['Stock']), None), (f"{d['Units_Left']:,}", None),
                     (f"{d['Qty']:,.0f}", None), (money(d['Avg']), None), (money(d['Cost']), None),
                     (money(d['Proceeds']), None), (money(d['PL']), pl_color(d['PL'])),
                     ("-" if pd.isna(d['Ret']) else f"{d['Ret']:.1%}", pl_color(d['PL']))])
    rows.append([("", None), ("", None), ("Total", None), ("", None), (f"{t_qty:,.0f}", None), ("", None),
                 (money(t_cost), None), (money(t_proc), None), (money(t_pl), ink, tint),
                 (f"{t_pl / t_cost:.1%}" if t_cost else "-", ink)])
    render_compact_table(
        ['#', 'Type', 'Stock', 'Units_Left', 'Qty_Sold', 'Avg_Cost', 'Cost_of_Sold', 'Sale_Proceeds',
         'Realized_PL', 'Return_%'],
        rows, left_cols=(1, 2), total_last=True, font_px=12, fit=True, shrink=True
    )

def trailing_sl_table(ptype):
    """One row per open position of this type: last entered ('trailing') stop-loss vs CMP."""
    out = []
    sub = portfolio_df[(portfolio_df['Type'] == ptype) & (portfolio_df['Units'] > 0)].sort_values('Stock')
    for _, r in sub.iterrows():
        lots = get_remaining_lots(processed_trades, ptype, r['Stock'])
        if not lots:
            continue
        manual = {}
        if not manual_sl_df.empty:
            ms = manual_sl_df[(manual_sl_df['TYPE'] == ptype) & (manual_sl_df['Stock'] == r['Stock'])]
            for _, mr in ms.iterrows():
                manual[(str(mr['Buy_Date'])[:10], round(float(mr['Buy_Price']), 2))] = float(mr['SL_Price'])
        tdf = build_tranche_table(lots, float(r['CMP']), manual_sl=manual)
        entered = tdf['Stop-Loss Price'].dropna()
        tsl = float(entered.iloc[-1]) if len(entered) else float('nan')
        cmp_ = float(r['CMP'])
        out.append({'Stock': r['Stock'], 'WAC': float(tdf['Weighted Avg Cost'].iloc[-1]), 'Tranche': int(len(tdf)), 'Trailing_SL': tsl, 'CMP': cmp_,
                    'Diff': (cmp_ - tsl) if pd.notna(tsl) else float('nan'),
                    'Diff_pct': ((cmp_ - tsl) / tsl) if pd.notna(tsl) and tsl else float('nan')})
    return out

def render_trailing_sl(title, ptype):
    data = sorted(trailing_sl_table(ptype), key=lambda d: (-d['Tranche'], d['Stock']))   # most tranches first
    st.markdown(f"#### {title} ({len(data)})")
    if not data:
        st.caption("No open positions.")
        return
    if IS_MOBILE:
        for i, d in enumerate(data, start=1):
            c = None if pd.isna(d['Diff']) else (UP if d['Diff'] >= 0 else DOWN)
            st.button(f"{i}.  {d['Stock']}", key=f"tslb_{ptype}_{i}_{d['Stock']}", type="tertiary",
                      on_click=go_to_stock, args=(stock_label(ptype, d['Stock']),))
            render_cards([card_html(items=[
                ("Wtd Avg Cost", money(d['WAC'], 0), None), ("Tranche", str(d['Tranche']), None),
                ("CMP", money(d['CMP'], 0), None),
                ("Trailing SL", "—" if pd.isna(d['Trailing_SL']) else money(d['Trailing_SL'], 0), None),
                ("Difference from CMP", "—" if pd.isna(d['Diff']) else f"{money(d['Diff'], 0)} ({d['Diff_pct']:+.0%})", c)])])
        return
    stock_link_pills(ptype, [d['Stock'] for d in data], f"tsl_open_{ptype}")
    rows = []
    for i, d in enumerate(data, start=1):
        c = None if pd.isna(d['Diff']) else (UP if d['Diff'] >= 0 else DOWN)
        rows.append([
            (i, None), (("LINK", f"tsl_open_{ptype}", d['Stock']), None), (money(d['WAC'], 0), None), (d['Tranche'], None),
            ("—" if pd.isna(d['Trailing_SL']) else money(d['Trailing_SL'], 0), None),
            (money(d['CMP'], 0), None),
            ("—" if pd.isna(d['Diff']) else f"{money(d['Diff'], 0)} ({d['Diff_pct']:+.0%})", c),
        ])
    render_compact_table(['SL', 'STOCK', 'Weighted Avg Cost', 'Tranche', 'Trailing SL', 'CMP', 'Difference from CMP'], rows,
                         left_cols=(1,), auto_width=True, font_px=13)

# ---- TRADING JOURNAL (TechnoFunda Transaction_Log layout), built only from the Trade Book ----
def _manual_sl_map(ptype, stock):
    out = {}
    if manual_sl_df is not None and not manual_sl_df.empty:
        ms = manual_sl_df[(manual_sl_df['TYPE'].astype(str).str.upper() == ptype) &
                          (manual_sl_df['Stock'].astype(str).str.strip().str.upper() == stock)]
        for _, mr in ms.iterrows():
            out[(str(mr['Buy_Date'])[:10], round(float(mr['Buy_Price']), 2))] = float(mr['SL_Price'])
    return out

def _cash_balance_fn():
    """Account balance on a date = deposits − transferred back up to that date (both accounts).
    Realized P/L booked before the date is added by the journal itself. None when there is no cash data."""
    if not DATABASE_URL:
        return None
    try:
        ent, _ = load_cash()
    except Exception:
        return None
    dated = ent[ent['kind'].isin(['DEPOSIT', 'TRANSFER_BACK']) & ent['date'].notna()].copy()
    if dated.empty:
        return None
    dated['signed'] = dated.apply(lambda r: r['amount'] if r['kind'] == 'DEPOSIT' else -r['amount'], axis=1)
    dated = dated.sort_values('date')
    dates, cums = list(dated['date']), list(dated['signed'].cumsum())

    def bal(d):
        v = 0.0
        for dd, c in zip(dates, cums):
            if dd <= d:
                v = c
            else:
                break
        return v
    return bal

def build_journal(trades):
    """One row per tranche (each buy in a position). A tranche that was partly sold gives a Closed row
    for the sold units and an Open row for the rest. Position = holding from first buy until fully sold.
    Initial SL follows the app's ladder on the tranches as bought: T1 10% below buy, T2 keeps T1's ₹ risk,
    T3 breakeven, T4+ the manual (Shaktiman) stop. Current SL = the stop the app shows today for the position."""
    if trades is None or trades.empty:
        return pd.DataFrame(), {}
    t = trades.copy()
    t['Date of Trxn'] = pd.to_datetime(t['Date of Trxn'])
    t['_T'] = t['TYPE'].astype(str).str.strip().str.upper()
    t['_S'] = t['Stock'].astype(str).str.strip().str.upper()
    t = t.sort_values('Date of Trxn', kind='stable')
    _c = trade_charges(t)
    t['_CH'] = _c['stat'] + _c['dp']
    cmp_map = {(r['Type'], r['Stock']): float(r['CMP']) for _, r in portfolio_df.iterrows()} if not portfolio_df.empty else {}
    today = pd.Timestamp(ist_now().date())

    positions = []
    for (pt, stk), g in t.groupby(['_T', '_S'], sort=False):
        pos = None
        for _, r in g.iterrows():
            q, p, d = float(r['Unit']), float(r['Price']), r['Date of Trxn']
            if q > 0:
                if pos is None or sum(l['rem'] for l in pos['lots']) <= 1e-9:
                    pos = {'type': pt, 'stock': stk, 'start': d, 'lots': []}
                    positions.append(pos)
                pos['lots'].append({'date': d, 'price': p, 'qty': q, 'rem': q, 'exits': [],
                                    'bchg_u': float(r['_CH']) / q, 'sell_chg': 0.0})
            elif q < 0 and pos is not None:
                s = -q
                s_chg_u = float(r['_CH']) / s
                for lot in pos['lots']:
                    if s <= 1e-9:
                        break
                    if lot['rem'] <= 1e-9:
                        continue
                    c = min(lot['rem'], s)
                    lot['rem'] -= c
                    s -= c
                    lot['exits'].append((d, p, c))
                    lot['sell_chg'] += c * s_chg_u
    positions.sort(key=lambda x: (x['start'], x['stock']))

    # realized P/L events (date, amount) -> account balance on a date includes P/L booked before it
    pl_events = sorted((d, (px - lot['price']) * c) for pos in positions for lot in pos['lots'] for d, px, c in lot['exits'])
    cash_bal = _cash_balance_fn()

    def acct_bal(d):
        if cash_bal is None:
            return float('nan')
        return cash_bal(d) + sum(a for dd, a in pl_events if dd < d)

    rows = []
    for pno, pos in enumerate(positions, start=1):
        pt, stk = pos['type'], pos['stock']
        manual = _manual_sl_map(pt, stk)
        cum_q = cum_inv = 0.0
        prev_risk = None
        for k, lot in enumerate(pos['lots'], start=1):
            cum_q += lot['qty']
            cum_inv += lot['qty'] * lot['price']
            wavg = cum_inv / cum_q if cum_q else 0.0
            if k == 1:
                sl = lot['price'] * 0.90
            elif k == 2:
                sl = wavg - (prev_risk / cum_q) if prev_risk is not None and cum_q else float('nan')
            elif k == 3:
                sl = wavg
            else:   # Shaktiman: the manual stop if one was saved, else breakeven (the floor from T3 on)
                sl = manual.get((lot['date'].strftime('%Y-%m-%d'), round(lot['price'], 2)), wavg)
            lot['tranche'] = k
            risk_pos = (wavg - sl) * cum_q
            if pd.notna(risk_pos):
                prev_risk = risk_pos
            # bonus / free shares (bought at ₹0) carry no risk of their own
            lot['init_sl'] = sl if lot['price'] > 0 else float('nan')

        open_lots = [l for l in pos['lots'] if l['rem'] > 1e-9]
        cmp_ = cmp_map.get((pt, stk), float('nan'))
        cur_sl = float('nan')
        if open_lots:
            tdf = build_tranche_table([{'date': l['date'], 'price': l['price'], 'remaining': l['rem']} for l in open_lots],
                                      cmp_ if pd.notna(cmp_) else 0.0, manual_sl=manual)
            entered = tdf['Stop-Loss Price'].dropna()
            cur_sl = float(entered.iloc[-1]) if len(entered) else float('nan')

        for lot in pos['lots']:
            entry, isl, d = lot['price'], lot['init_sl'], lot['date']
            per_share_risk = entry - isl if pd.notna(isl) else float('nan')
            bal = acct_bal(d)
            base = {'Date': d, 'Long/Short': 'Long', 'Type': pt, 'Company Name': stk, 'Position No.': pno,
                    'Tranche No.': lot['tranche'], 'Entry Price': entry, 'Account Balance': bal,
                    'Initial SL Price': isl, '1R Price': entry + per_share_risk if pd.notna(per_share_risk) else float('nan')}

            def part(qty, **kw):
                dep = qty * entry
                irisk = per_share_risk * qty if pd.notna(per_share_risk) else float('nan')
                r = dict(base)
                r.update({'Buy Charges': qty * lot['bchg_u'], 'No. of Shares': qty, 'Amount Deployed': dep,
                          'IC(%)': dep / bal if bal and pd.notna(bal) else float('nan'),
                          'Initial Risk': irisk,
                          '% Of Account Risked': irisk / bal if bal and pd.notna(bal) and pd.notna(irisk) else float('nan')})
                r.update(kw)
                return r

            sold = sum(c for _, _, c in lot['exits'])
            if sold > 1e-9:
                exit_px = sum(px * c for _, px, c in lot['exits']) / sold
                exit_d = max(dd for dd, _, _ in lot['exits'])
                pl = sum((px - entry) * c for _, px, c in lot['exits'])
                irisk = per_share_risk * sold if pd.notna(per_share_risk) else float('nan')
                rows.append(part(sold, **{
                    'Current SL Price': float('nan'), 'Residual Risk': 0.0, 'Actual Exit Price': exit_px, 'Exit Date': exit_d,
                    'Closed Position P/L': pl, 'Unrealized P/L': float('nan'),
                    'Sell Charges': lot['sell_chg'], 'Net P/L': pl - sold * lot['bchg_u'] - lot['sell_chg'],
                    'Account Change %': pl / bal if bal and pd.notna(bal) else float('nan'), 'Status': 'Closed',
                    'R Factor': pl / irisk if pd.notna(irisk) and irisk > 0 else float('nan'),
                    'Duration (Days)': int((exit_d - d).days)}))
            if lot['rem'] > 1e-9:
                q = lot['rem']
                irisk = per_share_risk * q if pd.notna(per_share_risk) else float('nan')
                unreal = (cmp_ - entry) * q if pd.notna(cmp_) else float('nan')
                rows.append(part(q, **{
                    'Current SL Price': cur_sl, 'Residual Risk': (entry - cur_sl) * q if pd.notna(cur_sl) else float('nan'),
                    'Actual Exit Price': float('nan'), 'Exit Date': pd.NaT,
                    'Closed Position P/L': float('nan'), 'Unrealized P/L': unreal,
                    'Sell Charges': float('nan'), 'Net P/L': unreal - q * lot['bchg_u'] if pd.notna(unreal) else float('nan'),
                    'Account Change %': float('nan'), 'Status': 'Open',
                    'R Factor': unreal / irisk if pd.notna(irisk) and irisk > 0 and pd.notna(unreal) else float('nan'),
                    'Duration (Days)': int((today - d).days)}))

    jdf = pd.DataFrame(rows)
    closed = jdf[jdf['Status'] == 'Closed'] if not jdf.empty else jdf
    opn = jdf[jdf['Status'] == 'Open'] if not jdf.empty else jdf
    net_dep = cash_bal(today) if cash_bal else float('nan')
    closed_pl = float(closed['Closed Position P/L'].sum()) if len(closed) else 0.0
    acct = net_dep + closed_pl if pd.notna(net_dep) else float('nan')
    resid = float(opn['Residual Risk'].clip(lower=0).sum()) if len(opn) else 0.0
    rf = closed['R Factor'].dropna() if len(closed) else pd.Series(dtype=float)
    summary = {
        'net_dep': net_dep, 'closed_pl': closed_pl, 'acct': acct, 'resid': resid,
        'resid_pct': resid / acct if pd.notna(acct) and acct else float('nan'),
        'n_closed': int(len(closed)), 'n_open': int(len(opn)),
        'win_rate': float((closed['Closed Position P/L'] > 0).mean()) if len(closed) else float('nan'),
        'avg_r': float(rf.mean()) if len(rf) else float('nan'),
        'avg_days': float(closed['Duration (Days)'].mean()) if len(closed) else float('nan'),
        'positions': len(positions),
    }
    return jdf, summary

def render_price_chart(sel_type, sel_stock, cmp_price=None):
    """Price chart for one stock, held or sold: every buy (blue up-triangle) and sale (red down-triangle) at its price,
    the average buy price of each round (orange dashed; a round ends when the position is fully sold), and, for
    shares still held, the weekly Friday closes (grey line) and the latest close."""
    import contextlib
    _stack = contextlib.ExitStack()
    try:
        import altair as alt
        sub = processed_trades[(processed_trades['TYPE'].astype(str).str.strip().str.upper() == sel_type) &
                               (processed_trades['Stock'].astype(str).str.strip().str.upper() == str(sel_stock).strip().upper())].copy()
        if sub.empty:
            return
        sub['Date of Trxn'] = pd.to_datetime(sub['Date of Trxn'])
        sub = sub.sort_values('Date of Trxn', kind='stable')
        marks, rounds, held, cur = [], [], 0.0, None
        for _, r in sub.iterrows():
            q, px, d = float(r['Unit']), float(r['Price']), r['Date of Trxn']
            if q > 0:
                if cur is None:
                    cur = {'start': d, 'cost': 0.0, 'qty': 0.0, 'sells': []}
                cur['cost'] += q * px
                cur['qty'] += q
                held += q
                marks.append({'date': d, 'price': px, 'qty': q, 'kind': 'Bought', 'rnd': len(rounds), 'pl': None})
            elif q < 0 and cur is not None:
                avg = cur['cost'] / cur['qty'] if cur['qty'] else 0.0
                pl = (px - avg) * (-q)
                held += q
                marks.append({'date': d, 'price': px, 'qty': -q, 'kind': 'Sold', 'rnd': len(rounds), 'pl': pl})
                cur['end'] = d
                if held <= 1e-9:
                    cur['avg'] = avg
                    rounds.append(cur)
                    cur, held = None, 0.0
        today = pd.Timestamp(ist_now().date())
        wk = weekly_load()
        wk = wk[(wk['type'].astype(str).str.upper() == sel_type) & (wk['stock'].astype(str).str.strip().str.upper() == str(sel_stock).strip().upper())] if len(wk) else wk
        wk_df = pd.DataFrame({'date': pd.to_datetime(wk['friday']), 'price': wk['close'].astype(float)}) if len(wk) and cur is not None else pd.DataFrame(columns=['date', 'price'])
        if cur is not None:
            cur['avg'] = cur['cost'] / cur['qty'] if cur['qty'] else 0.0
            last = max([wk_df['date'].max()] if len(wk_df) else [] + [sub['Date of Trxn'].max()])
            cur['end'] = max(last, sub['Date of Trxn'].max())
            rounds.append(cur)
        seg = pd.DataFrame([{'start': r['start'], 'end': r['end'] if r.get('end') is not None else today, 'avg': r['avg']} for r in rounds])
        mk = pd.DataFrame(marks)
        mk['label'] = mk.apply(lambda r: f"₹{r['price']:,.2f} × {r['qty']:,.0f}", axis=1)
        mk['tip_pl'] = mk['pl'].apply(lambda v: "" if v is None or pd.isna(v) else f"{v:+,.0f} vs round average")
        mk['date_s'] = mk['date'].dt.strftime('%d %b %Y')
        BLUE, RED, ORANGE, GREY, GREEN_ = "#1565C0", "#C62828", "#C97A00", "#8A94A0", "#2E7D32"
        ys = list(mk['price']) + list(wk_df['price']) + list(seg['avg'])
        lo, hi = min(ys), max(ys)
        pad = (hi - lo) * 0.18 or hi * 0.1
        yscale = alt.Scale(domain=[max(lo - pad, 0), hi + pad], nice=False)
        xmin = min(mk['date'].min(), seg['start'].min()) - pd.Timedelta(days=10)
        xmax = max(mk['date'].max(), wk_df['date'].max() if len(wk_df) else mk['date'].max()) + pd.Timedelta(days=14)
        xenc = alt.X('date:T', title=None, scale=alt.Scale(domain=[xmin, xmax]), axis=alt.Axis(format='%b %y', labelFlush=False, tickCount='month', labelOverlap=True))
        yenc = alt.Y('price:Q', title='Price (₹)', scale=yscale)
        layers = []
        if len(wk_df):
            layers.append(alt.Chart(wk_df).mark_line(color=GREY, strokeWidth=1.6, point=alt.OverlayMarkDef(color=GREY, size=18))
                          .encode(x=xenc, y=yenc, tooltip=[alt.Tooltip('date:T', title='Friday close', format='%d %b %Y'), alt.Tooltip('price:Q', title='Close ₹', format=',.2f')]))
        layers.append(alt.Chart(seg).mark_rule(color=ORANGE, strokeDash=[6, 4], strokeWidth=1.6)
                      .encode(x=alt.X('start:T', scale=alt.Scale(domain=[xmin, xmax])), x2='end:T', y=alt.Y('avg:Q', scale=yscale),
                              tooltip=[alt.Tooltip('avg:Q', title='Average buy price ₹', format=',.2f')]))
        shape = alt.Shape('kind:N', scale=alt.Scale(domain=['Bought', 'Sold'], range=['triangle-up', 'triangle-down']), legend=None)
        colour = alt.Color('kind:N', scale=alt.Scale(domain=['Bought', 'Sold'], range=[BLUE, RED]), legend=None)
        layers.append(alt.Chart(mk).mark_point(filled=True, opacity=1, stroke='white', strokeWidth=0.8)
                      .encode(x=xenc, y=yenc, shape=shape, color=colour, size=alt.Size('qty:Q', legend=None, scale=alt.Scale(range=[70, 420])),
                              tooltip=[alt.Tooltip('kind:N', title=''), alt.Tooltip('date_s:N', title='Date'), alt.Tooltip('price:Q', title='Price ₹', format=',.2f'),
                                       alt.Tooltip('qty:Q', title='Qty', format=',.0f'), alt.Tooltip('tip_pl:N', title='Result')]))
        if len(mk) <= 14:
            layers.append(alt.Chart(mk).mark_text(dy=-16, fontSize=10, color='#6B7785')
                          .transform_filter(alt.datum.kind == 'Bought').encode(x=xenc, y=yenc, text='label:N'))
            layers.append(alt.Chart(mk).mark_text(dy=18, fontSize=10, fontWeight='bold', color=RED)
                          .transform_filter(alt.datum.kind == 'Sold').encode(x=xenc, y=yenc, text='label:N'))
        if len(wk_df):
            lastp = wk_df.sort_values('date').iloc[-1]
            layers.append(alt.Chart(pd.DataFrame([{'date': lastp['date'], 'price': lastp['price']}])).mark_point(filled=True, color=GREEN_, size=90, opacity=1)
                          .encode(x=xenc, y=yenc, tooltip=[alt.Tooltip('price:Q', title='Latest close ₹', format=',.2f')]))
        _stack.enter_context(st.expander("📈 Buy / sell price chart", expanded=False))
        st.altair_chart(alt.layer(*layers).properties(height=300 if IS_MOBILE else 380), use_container_width=True)
        tot_pl = sum(m['pl'] for m in marks if m['pl'] is not None)
        bits = ["▲ blue = bought, ▼ red = sold (bigger = more shares)", "orange dashed = average buy price of the round"]
        if len(wk_df):
            bits.append(f"grey line = weekly Friday close (green dot = latest, ₹{lastp['price']:,.2f})")
        else:
            bits.append("no weekly price line: weekly closes are kept only for shares you still hold")
        if any(m['pl'] is not None for m in marks):
            bits.append(f"sales so far {tot_pl:+,.0f} vs the average buy price of their round, before charges")
        st.caption(" · ".join(bits) + ". Hover or tap a marker for details.")
    except Exception as e:
        st.caption(f"Price chart not available ({e}).")
    finally:
        try:
            _stack.close()
        except Exception:
            pass

def render_stock_charges(sel_type, sel_stock):
    """Charges on one stock: every tranche (open or closed) with its buy charges, sell charges and Net P/L."""
    try:
        _jd, _ = build_journal(processed_trades)
        _js = _jd[(_jd['Company Name'] == str(sel_stock).strip().upper()) & (_jd['Type'] == sel_type)] if not _jd.empty else _jd
        if len(_js):
            with st.expander("💸 Charges on this stock — every tranche, buy and sell", expanded=bool((_js['Status'] == 'Closed').all())):
                _cr = [[(int(r['Position No.']), None), (int(r['Tranche No.']), None), (pd.Timestamp(r['Date']).strftime('%d-%b-%y'), None),
                        (fmt_num(r['No. of Shares'], 0), None), (money(r['Buy Charges']), None),
                        ("-" if pd.isna(r['Exit Date']) else pd.Timestamp(r['Exit Date']).strftime('%d-%b-%y'), None),
                        (money(r['Sell Charges']) if r['Status'] == 'Closed' else "-", None),
                        (r['Status'], None),
                        (money(r['Net P/L'], 0), pl_color(r['Net P/L']))] for _, r in _js.sort_values(['Position No.', 'Tranche No.', 'Status']).iterrows()]
                _cr.append([("", None), ("", None), ("Total", None), (fmt_num(_js['No. of Shares'].sum(), 0), None),
                            (money(float(_js['Buy Charges'].sum())), None), ("", None),
                            (money(float(_js['Sell Charges'].sum())), None), ("", None),
                            (money(float(_js['Net P/L'].sum()), 0), pl_color(float(_js['Net P/L'].sum())))])
                render_compact_table(['Pos', 'T', 'Buy date', 'Shares', 'Buy charges', 'Sell date', 'Sell charges (incl. DP)', 'Status', 'Net P/L'],
                                     _cr, left_cols=(2, 5, 7), auto_width=True, total_last=True, font_px=12)
                st.caption("Net P/L = P/L after buy and sell charges (open tranches: after buy charges only). Charges are this stock's share of each "
                           "contract note's day total, by trade value; the sale DP charge is flat per stock.")
    except Exception:
        pass

def tranche_sl_risk_rows():
    """One row per position (a stock held, or sold out), from the Trading Journal's tranche data:
    T1 buy and stop, then the effective stop of T2 and T3 as % below the position's average cost and below the tranche's own price."""
    jdf, _ = build_journal(processed_trades)
    out = []
    if jdf is None or jdf.empty:
        return out
    for (pt, stk, pno), g in jdf.groupby(['Type', 'Company Name', 'Position No.']):
        tr = {}
        for k, h in g.groupby('Tranche No.'):
            q = float(h['No. of Shares'].sum())
            tr[int(k)] = {'date': h['Date'].iloc[0], 'px': float(h['Entry Price'].iloc[0]), 'sl': h['Initial SL Price'].iloc[0], 'q': q,
                          'risk': float(h['Initial Risk'].sum(min_count=1)) if h['Initial Risk'].notna().any() else float('nan')}
        cq = ci = 0.0
        for k in sorted(tr):
            cq += tr[k]['q']
            ci += tr[k]['q'] * tr[k]['px']
            tr[k]['avg'] = ci / cq if cq else float('nan')
        out.append({'type': pt, 'stock': stk, 'pos': int(pno), 'open': bool((g['Status'] == 'Open').any()), 'tr': tr})
    out.sort(key=lambda r: (not r['open'], r['stock'], r['pos']))
    return out

def render_tranche_sl_risk():
    rows = tranche_sl_risk_rows()
    if not rows:
        st.info("No trades yet.")
        return
    c1, c2 = st.columns(2)
    with c1:
        f_status = st.segmented_control("Status", ["All", "Holding", "Sold"], default="All", key="tsl_status")
    with c2:
        f_type = st.segmented_control("Type", ["All", "CORE", "SATELLITE"], default="All", key="tsl_type")
    pct2 = lambda x: "-" if x is None or pd.isna(x) else f"{x:.2%}"
    tbl = []
    for r in rows:
        if f_status == "Holding" and not r['open'] or f_status == "Sold" and r['open']:
            continue
        if f_type in ("CORE", "SATELLITE") and r['type'] != f_type:
            continue
        t = r['tr']
        t1, t2, t3 = t.get(1), t.get(2), t.get(3)
        def sl_info(x):
            if x is None or pd.isna(x['sl']):
                return None
            return x
        cells = [(r['stock'], None), ("Core" if r['type'] == "CORE" else "Sat", None), ("Holding" if r['open'] else "Sold", "#1F4E78" if r['open'] else None),
                 (f"#{r['pos']}", None),
                 (pd.Timestamp(t1['date']).strftime('%d-%b-%y') if t1 else "-", None),
                 (money(t1['px']) if t1 else "-", None),
                 (money(t1['sl']) if t1 and pd.notna(t1['sl']) else "-", None),
                 (money(t1['risk'], 0) if t1 and pd.notna(t1['risk']) else "-", None)]
        for x in (t2, t3):
            if x is None or pd.isna(x['sl']) or x['px'] <= 0:
                cells += [(money(x['px']) if x else "-", None), ("-", None), ("-", None), ("-", None)]
            else:
                cells += [(money(x['px']), None), (money(x['sl']), None),
                          (pct2((x['avg'] - x['sl']) / x['avg']), None), (pct2((x['px'] - x['sl']) / x['px']), None)]
        cells.append((len(t), None))
        tbl.append(cells)
    if not tbl:
        st.caption("Nothing matches these filters.")
        return
    render_compact_table(['Stock', 'Type', 'Status', 'Pos', 'T1 date', 'T1 buy ₹', 'T1 stop ₹', 'T1 risk ₹',
                          'T2 buy ₹', 'T2 stop ₹', 'T2 % below avg', 'T2 % below own',
                          'T3 buy ₹', 'T3 stop ₹', 'T3 % below avg', 'T3 % below own', 'Tranches'],
                         tbl, left_cols=(0, 1, 2), font_px=12, fit=True, shrink=True,
                         bands=[(4, 7, "33,150,243"), (8, 11, "76,175,80"), (12, 15, "255,152,0")])
    st.caption("Colour bands: blue = T1, green = T2, orange = T3. T1 stop is 10% below its buy price. T2 stop keeps the position's total ₹ risk equal to T1's risk, so it is only a few % below the "
               "average cost. T3 stop is the average cost of T1–T3, so it is 0% below average cost, but can be far below T3's own buy price. "
               "'% below avg' = how far the stop is below the position's average cost at that tranche; '% below own' = how far below that "
               "tranche's own buy price (what that tranche alone loses if the stop is hit). Stocks with one or two tranches show '-' for the missing ones, "
               "and a ₹0 bonus lot shows no stop. Sold = fully squared off, shown with the stops the ladder would have set.")

PLANNER_MIN_STEP = 0.06     # next tranche must be at least 6% above the last tranche's buy price
PLAN_WEIGHTS = [w for _, w in IDEAL_PYRAMID]     # pyramid proportions 2.00 : 1.75 : 1.50 : 1.00 : 0.75
PLAN_DEFAULT_PCT = 7.0      # target allocation for one stock, % of IC (you choose 6 to 8% on the stock page)

def default_plan_n(k):
    """Tranches planned when none is saved: 3, or one more than already held (up to 5)."""
    return max(3, min(5, k + 1))

def load_tranche_plans():
    """{(type, stock): (target %, tranches planned)} saved from the stock page."""
    if not DATABASE_URL:
        return {}
    try:
        db_init()
        with db_connect() as conn, conn.cursor() as cur:
            cur.execute("SELECT type, stock, target_pct::float, n_tranches FROM tranche_plan")
            return {(t, st_): (float(p_), int(n_)) for t, st_, p_, n_ in cur.fetchall()}
    except Exception:
        return {}

def save_tranche_plan(ptype, stock, pct, n):
    if not DATABASE_URL:
        return
    db_init()
    with db_connect() as conn, conn.cursor() as cur:
        cur.execute("INSERT INTO tranche_plan (type, stock, target_pct, n_tranches) VALUES (%s,%s,%s,%s) "
                    "ON CONFLICT (type, stock) DO UPDATE SET target_pct=EXCLUDED.target_pct, n_tranches=EXCLUDED.n_tranches, updated_at=now()",
                    (ptype, stock, float(pct), int(n)))

def ic_base_global():
    """IC base exactly as on the Audit page: Core + Satellite invested + cash."""
    try:
        return sum(r['Inv'] for r in audit_rows("CORE")) + sum(r['Inv'] for r in audit_rows("SATELLITE")) + audit_cash_base()
    except Exception:
        return 0.0

def tranche_plan_calc(lots, cmp_price, ic_base, target_pct, n_planned):
    """Next tranche sized from what you actually hold. Budget = target % x IC. What is left after the tranches you hold
    is shared among the tranches still to come in pyramid proportion (1.75 : 1.50 : 1.00 : 0.75), each no bigger than the
    one before, whole shares, and a tranche is eligible only when the price is at least 6% above the last tranche."""
    open_lots = [l for l in lots if l['remaining'] > 1e-9 and l['price'] > 0]      # tranches still held (bonus lots are not tranches)
    if not open_lots or not ic_base or ic_base <= 0 or not cmp_price or cmp_price <= 0:
        return None
    n_planned = max(3, min(5, int(n_planned)))
    k = len(open_lots)
    held_cost = sum(l['remaining'] * l['price'] for l in open_lots)
    held_qty = sum(l['remaining'] for l in lots if l['remaining'] > 1e-9)
    budget = target_pct / 100.0 * ic_base
    last_px, last_amt = open_lots[-1]['price'], open_lots[-1]['remaining'] * open_lots[-1]['price']
    trigger = last_px * (1 + PLANNER_MIN_STEP)
    price_ok = cmp_price >= trigger - 1e-9
    out = {'k': k, 'n_planned': n_planned, 'budget': budget, 'held_cost': held_cost, 'held_qty': held_qty, 'room': budget - held_cost,
           'next_no': k + 1, 'qty': 0, 'amount': 0.0, 'eligible': False, 'rows': [], 'checks': [], 'verdict': '', 'short': '',
           'level': 'info', 'last_px': last_px, 'last_amt': last_amt, 'trigger': trigger, 'price_ok': price_ok,
           'open_lots': open_lots, 'allowed': 0.0, 'complete': False}
    pos, rows = 0.0, []
    for i, l in enumerate(open_lots, 1):
        amt = l['remaining'] * l['price']
        pos += amt
        rows.append({'no': i, 'status': '✔ held', 'date': l['date'], 'trigger': None, 'planned': amt, 'qty': l['remaining'],
                     'amount': amt, 'pos': pos, 'pct': pos / ic_base, 'held': True})
    out['rows'] = rows
    if k >= n_planned:
        out.update(complete=True, level='info', verdict=f"All {n_planned} planned tranches are already used — raise the number of tranches to plan another.",
                   short=f"all {n_planned} tranches used")
        return out
    prev_px, prev_amt, pos, first = last_px, last_amt, held_cost, True
    for j in range(k + 1, n_planned + 1):
        trig = prev_px * (1 + PLANNER_MIN_STEP)
        px = max(cmp_price, trig) if first else trig
        room = budget - pos
        share = PLAN_WEIGHTS[j - 1] / sum(PLAN_WEIGHTS[j - 1:n_planned])
        allowed = max(min(room * share, prev_amt, room), 0.0)
        q = int(allowed // px) if px > 0 else 0
        amt = q * px
        pos += amt
        rows.append({'no': j, 'status': ('➜ next' if first else 'later'), 'date': None, 'trigger': trig, 'planned': allowed, 'qty': q,
                     'amount': amt, 'pos': pos, 'pct': pos / ic_base, 'held': False, 'px': px})
        if first:
            out.update(allowed=allowed, qty=q if price_ok else 0, amount=amt if price_ok else 0.0)
            first_q, first_room, first_cap = q, room, (prev_amt < room * share)
        prev_px, first = px, False
        if q == 0:
            break
        prev_amt = amt
    n = k + 1
    jump = cmp_price / last_px - 1 if last_px > 0 else 0.0
    after = held_cost + out['qty'] * cmp_price
    out['checks'] = [
        (f"Price not below the last tranche's buy price (T{k} {money(last_px)})",
         "✓ OK" if cmp_price >= last_px else f"✗ current {money(cmp_price)} is below — no averaging down", cmp_price >= last_px),
        (f"Price at least {PLANNER_MIN_STEP:.0%} above the last tranche (needs {money(trigger)} or more)",
         f"{'✓' if price_ok else '✗'} {jump:+.1%} vs T{k}" + ("" if price_ok else f" — wait for {money(trigger)}"), price_ok),
        (f"Pyramid: not bigger than the last tranche (T{k} {money(last_amt, 0)})",
         f"✓ {money(out['qty'] * cmp_price, 0)}" if out['qty'] * cmp_price <= last_amt + 1 else "✗ bigger", out['qty'] * cmp_price <= last_amt + 1),
        (f"Position after buy within the {target_pct:g}% budget ({money(budget, 0)})",
         f"{'✓' if after <= budget + 1 else '✗'} {money(after, 0)} = {after / ic_base:.2%} of IC", after <= budget + 1),
        ("Tranches used (bonus lots not counted)", f"✓ {k} of {n_planned} used — next is T{n}", True),
    ]
    if first_room <= 0:
        out.update(level='bad', verdict=f"⛔ T{n} — no room: the position already uses the whole {target_pct:g}% budget ({held_cost / ic_base:.2%} of IC).",
                   short=f"T{n} no room")
    elif not price_ok:
        out.update(level='wait', verdict=f"⏳ T{n} not yet — wait for {money(trigger)} or more (today {jump:+.1%} vs T{k}; needs +{PLANNER_MIN_STEP:.0%}).",
                   short=f"T{n} wait for {money(trigger)}")
    elif first_q <= 0:
        out.update(level='bad', verdict=f"⛔ T{n} — nothing to buy: one share ({money(cmp_price)}) is more than the {money(out['allowed'], 0)} this tranche may take.",
                   short=f"T{n} qty 0")
    else:
        out.update(eligible=True, level='ok',
                   verdict=f"✅ T{n} is eligible — buy {first_q} shares ({money(first_q * cmp_price, 0)} at {money(cmp_price)}).",
                   short=f"T{n} eligible · qty {first_q}")
    return out

def _save_tranche_plan_cb(ptype, stock, k):
    try:
        pct = st.session_state.get(f"tp_pct_{ptype}_{stock}") or PLAN_DEFAULT_PCT
        n = st.session_state.get(f"tp_n_{ptype}_{stock}") or default_plan_n(k)
        save_tranche_plan(ptype, stock, pct, n)
    except Exception:
        pass

def render_next_tranche_planner(sel_type, sel_stock, lots, cmp_price, ic_base):
    """Next tranche sized from the tranches you actually hold, inside a budget of 6-8% of IC for the stock (you choose the
    % and 3 to 5 tranches). Shows whether the next tranche is eligible, the quantity, every check and the plan to the last tranche."""
    try:
        open_lots = [l for l in lots if l['remaining'] > 1e-9 and l['price'] > 0]
        if not open_lots or not ic_base or ic_base <= 0 or not cmp_price or cmp_price <= 0:
            return
        k = len(open_lots)
        kp, kn = f"tp_pct_{sel_type}_{sel_stock}", f"tp_n_{sel_type}_{sel_stock}"
        saved = load_tranche_plans().get((sel_type, sel_stock))
        pct = st.session_state.get(kp) or (saved[0] if saved else PLAN_DEFAULT_PCT)
        n_pl = st.session_state.get(kn) or (saved[1] if saved else default_plan_n(k))
        pct = min([6.0, 6.5, 7.0, 7.5, 8.0], key=lambda v: abs(v - pct))
        n_pl = min(max(int(n_pl), 3), 5)
        P = tranche_plan_calc(lots, cmp_price, ic_base, pct, n_pl)
        if not P:
            return
        with st.expander(f"🧮 Next tranche planner — {P['short']}", expanded=False):
            c1, c2 = st.columns(2)
            with c1:
                st.segmented_control("Target allocation for this stock (% of IC)", [6.0, 6.5, 7.0, 7.5, 8.0], selection_mode="single",
                                     default=pct, format_func=lambda v: f"{v:g}%", key=kp,
                                     on_change=_save_tranche_plan_cb, args=(sel_type, sel_stock, k))
            with c2:
                st.segmented_control("Tranches planned", [3, 4, 5], selection_mode="single", default=n_pl, key=kn,
                                     on_change=_save_tranche_plan_cb, args=(sel_type, sel_stock, k))
            used = P['held_cost'] / P['budget'] if P['budget'] else 0
            kpi_grid([("IC base (invested + cash)", money(ic_base, 0), None, None),
                      (f"Budget for this stock ({pct:g}%)", money(P['budget'], 0), None, None),
                      ("Used so far", money(P['held_cost'], 0), f"{P['held_cost'] / ic_base:.2%} of IC · {used:.0%} of budget", None),
                      ("Remaining budget", money(max(P['room'], 0), 0), f"for T{k + 1}–T{n_pl}" if k < n_pl else None, None)], small=True)
            st.progress(min(max(used, 0.0), 1.0), text=f"Budget used: {used:.0%}")
            {'ok': st.success, 'wait': st.warning, 'bad': st.error, 'info': st.info}[P['level']](P['verdict'])
            if P['checks']:
                render_compact_table(['Eligibility check', 'Result'],
                                     [[(a_, None), (b_, UP if ok_ else DOWN)] for a_, b_, ok_ in P['checks']], left_cols=(0, 1), auto_width=True, font_px=12)
            # ---- the whole plan ----
            st.markdown("**The whole plan**")
            prow = []
            for r_ in P['rows']:
                if r_['held']:
                    prow.append([(f"T{r_['no']}", None), (f"✔ held (bought {pd.Timestamp(r_['date']).strftime('%d-%b-%y')})", None), ("—", None),
                                 (money(r_['planned'], 0), None), (f"{r_['qty']:,.0f}", None), (money(r_['amount'], 0), None),
                                 (money(r_['pos'], 0), None), (f"{r_['pct']:.2%}", None)])
                else:
                    if r_['status'] == '➜ next':
                        stt = "➜ next — eligible now" if P['eligible'] else "➜ next — not yet"
                    else:
                        stt = "later"
                    bg = "#d9e8ff" if r_['status'] == '➜ next' else None
                    cells = [(f"T{r_['no']}", None), (stt, None),
                             (money(r_['trigger']) + (" (last + 6%)" if r_['status'] == '➜ next' else " (if the tranche before is bought at its trigger)"), None),
                             (money(r_['planned'], 0), None), (f"{r_['qty']}", None), (money(r_['amount'], 0), None),
                             (money(r_['pos'], 0), None), (f"{r_['pct']:.2%}", None)]
                    prow.append([(c_[0], "#111", bg) if bg else c_ for c_ in cells])
            render_compact_table(['Tranche', 'Status', 'Eligible when price is at least', 'Planned amount', 'Qty', 'Amount', 'Position after', '% of IC'],
                                 prow, left_cols=(1, 2), font_px=12)
            # ---- what-if grid ----
            st.markdown(f"**What-if: quantity for T{k + 1} at today's price**")
            grid = []
            for tp in (6.0, 7.0, 8.0):
                cells = [(f"{tp:g}%  ({money(tp / 100 * ic_base, 0)})", None)]
                for nn in (3, 4, 5):
                    G = tranche_plan_calc(lots, cmp_price, ic_base, tp, nn)
                    if not G or G['complete']:
                        txt = "all used"
                    elif not G['price_ok']:
                        txt = "wait"
                    elif G['room'] <= 0:
                        txt = "no room"
                    else:
                        txt = f"qty {G['qty']}"
                    cur_ = (abs(tp - pct) < 1e-9 and nn == n_pl)
                    cells.append((txt, "#111", "#d9e8ff") if cur_ else (txt, None))
                grid.append(cells)
            render_compact_table(['Target allocation', '3 tranches', '4 tranches', '5 tranches'], grid, left_cols=(0,), font_px=12)
            # ---- stop-loss after the buy ----
            qty = P['qty']
            if qty > 0:
                n = k + 1
                q_all = P['held_qty'] + qty
                c_all = P['held_cost'] + qty * cmp_price
                avg = c_all / q_all
                if n == 2:
                    t1 = open_lots[0]
                    sl = avg - (0.10 * t1['price'] * t1['remaining']) / q_all
                else:
                    sl = avg    # T3 onward: breakeven (T4+ may carry your manual stop; this is the floor)
                st.markdown(f"**Stop-loss after this buy** ({'T2 rule: same ₹ risk as T1' if n == 2 else 'breakeven = average cost'}): "
                            f"qty {q_all:,.0f} · average cost {money(avg)} · stop {money(sl)} "
                            f"({(avg - sl) / avg:.2%} below average cost, {(cmp_price - sl) / cmp_price:.1%} below this tranche's price)")
            if P['held_cost'] > P['budget'] + 1:
                excess = P['held_cost'] - P['budget']
                need, sold_txt, run = excess, [], 0.0
                for l in lots:
                    if need <= 0:
                        break
                    sh = min(l['remaining'], int(-(-need // l['price'])) if l['price'] > 0 else l['remaining'])
                    if sh <= 0:
                        continue
                    sold_txt.append(f"{sh:,.0f} of the {pd.Timestamp(l['date']).strftime('%d-%b-%y')} lot @ {money(l['price'])}")
                    need -= sh * l['price']
                    run += sh * l['price']
                st.markdown(f"**Over the {pct:g}% budget** by {money(excess, 0)} ({P['held_cost'] / ic_base:.2%} of IC vs {pct:g}%). "
                            f"To trim under FIFO, the oldest shares go first: " + "; ".join(sold_txt) + f" (about {money(run, 0)} at cost).")
            order = " → ".join(f"{l['remaining']:,.0f} sh @ {money(l['price'])} ({pd.Timestamp(l['date']).strftime('%d-%b-%y')})" for l in lots)
            st.caption("FIFO sell order, oldest first: " + order + (f" → new T{k + 1} lot" if qty > 0 else "") + ". "
                       f"Budget = target % × IC. What is left after the tranches you hold is shared among the tranches still to come in pyramid proportion "
                       f"(1.75 : 1.50 : 1.00 : 0.75), each no bigger than the one before, whole shares only, and the last planned tranche takes what is left. "
                       f"A tranche needs a price at least {PLANNER_MIN_STEP:.0%} above the last one. Your choices are saved for this stock "
                       f"(first time: 7% and 3 tranches, or one more than you hold if you already hold 3 or more). "
                       "Only the tranches you still hold count (sold ones are ignored); position size is the cost of those shares.")
    except Exception as _exc:
        st.caption(f"Next tranche planner not available: {_exc}")

JOURNAL_COLS = ['Date', 'Long/Short', 'Type', 'Company Name', 'Position No.', 'Tranche No.', 'Entry Price',
                'Account Balance', 'No. of Shares', 'Amount Deployed', 'IC(%)', 'Initial SL Price', 'Initial Risk',
                'Current SL Price', 'Residual Risk', '1R Price', 'Actual Exit Price', 'Exit Date', '% Of Account Risked',
                'Closed Position P/L', 'Unrealized P/L', 'Account Change %', 'Status', 'R Factor', 'Duration (Days)',
                'Buy Charges', 'Sell Charges', 'Net P/L']

def journal_excel(jdf, summary):
    """Transaction_Log-style workbook: summary block on top, then the journal table."""
    from io import BytesIO
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Transaction_Log"
    bold = Font(bold=True)
    ws['A1'] = "Investing Journal"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A2'] = f"Generated {ist_now().strftime('%d-%b-%Y %H:%M')} IST from the portfolio app"
    ws['A2'].font = Font(italic=True, color="666666")
    info = [("Net Deposited", summary['net_dep'], '₹#,##0'), ("Closed Position P/L", summary['closed_pl'], '₹#,##0;-₹#,##0'),
            ("Account Balance", summary['acct'], '₹#,##0'), ("Open Position Residual Risk", summary['resid'], '₹#,##0'),
            ("Residual Risk as % of Account", summary['resid_pct'], '0.00%'), ("Win Rate (closed)", summary['win_rate'], '0.0%'),
            ("Average R (closed)", summary['avg_r'], '0.00"x"')]
    for i, (lab, val, fmt) in enumerate(info):
        r = 3 + i
        ws.cell(row=r, column=1, value=lab).font = bold
        c = ws.cell(row=r, column=3, value=None if val is None or pd.isna(val) else float(val))
        c.number_format = fmt
    hdr_row = 3 + len(info) + 1
    fill = PatternFill("solid", fgColor="1F4E78")
    thin = Side(style="thin", color="BFBFBF")
    for j, col in enumerate(JOURNAL_COLS, start=1):
        c = ws.cell(row=hdr_row, column=j, value=col)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    fmts = {'Date': 'dd-mmm-yy', 'Exit Date': 'dd-mmm-yy', 'IC(%)': '0.0%', '% Of Account Risked': '0.00%',
            'Account Change %': '0.00%', 'R Factor': '0.00"x";-0.00"x"', 'No. of Shares': '#,##0',
            'Position No.': '0', 'Tranche No.': '0', 'Duration (Days)': '0'}
    green, red = Font(color="1B8A3A"), Font(color="C62828")
    for i, (_, r) in enumerate(jdf[JOURNAL_COLS].iterrows(), start=hdr_row + 1):
        for j, col in enumerate(JOURNAL_COLS, start=1):
            v = r[col]
            if isinstance(v, pd.Timestamp):
                v = None if pd.isna(v) else v.to_pydatetime()
            elif v is not None and not isinstance(v, str) and pd.isna(v):
                v = None
            c = ws.cell(row=i, column=j, value=v)
            c.number_format = fmts.get(col, '#,##0.00;-#,##0.00')
            c.border = Border(bottom=thin)
            if col in ('Closed Position P/L', 'Unrealized P/L', 'R Factor', 'Account Change %', 'Net P/L') and isinstance(v, (int, float)) and v != 0:
                c.font = green if v > 0 else red
            if col == 'Status':
                c.font = Font(bold=True, color="1F4E78" if v == 'Open' else "666666")
    for j, col in enumerate(JOURNAL_COLS, start=1):
        ws.column_dimensions[get_column_letter(j)].width = max(10, min(16, len(col) + 2))
    ws.column_dimensions['D'].width = 16
    ws.row_dimensions[hdr_row].height = 32
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=5)
    ws.auto_filter.ref = f"A{hdr_row}:{get_column_letter(len(JOURNAL_COLS))}{hdr_row + len(jdf)}"
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()

def journal_type_summary(jdf, acct, ptype):
    """Journal-style figures for one bucket (CORE / SATELLITE). Percentages are of the whole account."""
    sub = jdf[jdf['Type'] == ptype] if not jdf.empty else jdf
    closed = sub[sub['Status'] == 'Closed']
    opn = sub[sub['Status'] == 'Open']
    rf = closed['R Factor'].dropna()
    deployed = float(opn['Amount Deployed'].sum())
    resid = float(opn['Residual Risk'].clip(lower=0).sum())
    ok = pd.notna(acct) and acct
    return {
        'deployed': deployed, 'deployed_pct': deployed / acct if ok else float('nan'),
        'unreal': float(opn['Unrealized P/L'].sum()) if len(opn) else 0.0,
        'closed_pl': float(closed['Closed Position P/L'].sum()) if len(closed) else 0.0,
        'resid': resid, 'resid_pct': resid / acct if ok else float('nan'),
        'win_rate': float((closed['Closed Position P/L'] > 0).mean()) if len(closed) else float('nan'),
        'avg_r': float(rf.mean()) if len(rf) else float('nan'),
        'avg_days': float(closed['Duration (Days)'].mean()) if len(closed) else float('nan'),
        'n_closed': int(len(closed)),
        'pos_open': int(opn['Position No.'].nunique()), 'pos_all': int(sub['Position No.'].nunique()),
    }

def render_type_summary(title, ptype, jdf=None, acct=None):
    """Core / Satellite portfolio summary cards (journal figures for that bucket only)."""
    if jdf is None:
        jdf, sm = build_journal(processed_trades)
        acct = sm.get('acct') if sm else float('nan')
    if jdf.empty or not (jdf['Type'] == ptype).any():
        return
    s = journal_type_summary(jdf, acct, ptype)
    pct = lambda v, d=1: "-" if v is None or pd.isna(v) else f"{v:.{d}%}"
    rx = lambda v: "-" if v is None or pd.isna(v) else f"{v:.2f}x"
    st.markdown(f"#### {title}")
    kpi_grid([
        ("Deployed (open, at cost)", money(s['deployed'], 0), f"{pct(s['deployed_pct'])} of account", None),
        ("Unrealized P/L", money(s['unreal'], 0), pct(s['unreal'] / s['deployed']) if s['deployed'] else None,
         pl_color(s['unreal']), pl_color(s['unreal'])),
        ("Closed Position P/L", money(s['closed_pl'], 0), None, None, pl_color(s['closed_pl'])),
        ("Open Residual Risk", money(s['resid'], 0), f"{pct(s['resid_pct'], 2)} of account", None),
        ("Win Rate", pct(s['win_rate']), f"{s['n_closed']} closed rows", None),
        ("Average R", rx(s['avg_r']), "closed rows", None, pl_color(s['avg_r'])),
        ("Avg Holding", "-" if pd.isna(s['avg_days']) else f"{s['avg_days']:.0f} days", "closed rows", None),
        ("Positions", f"{s['pos_open']} open", f"{s['pos_all']} in total", None),
    ], small=True)

def render_journal():
    jdf, sm = build_journal(processed_trades)
    if jdf.empty:
        st.info("No trades yet.")
        return
    pct = lambda v, d=1: "-" if v is None or pd.isna(v) else f"{v:.{d}%}"
    rx = lambda v: "-" if v is None or pd.isna(v) else f"{v:.2f}x"
    st.markdown("#### 📊 Whole portfolio")
    kpi_grid([
        ("Account Balance", money(sm['acct'], 0), f"Deposited {money(sm['net_dep'], 0)}", None),
        ("Closed Position P/L", money(sm['closed_pl'], 0), None, None, pl_color(sm['closed_pl'])),
        ("Open Residual Risk", money(sm['resid'], 0), f"{pct(sm['resid_pct'], 2)} of account", None),
        ("Win Rate", pct(sm['win_rate']), f"{sm['n_closed']} closed rows", None),
        ("Average R", rx(sm['avg_r']), "closed rows", None, pl_color(sm['avg_r'])),
        ("Avg Holding", "-" if pd.isna(sm['avg_days']) else f"{sm['avg_days']:.0f} days", f"{sm['positions']} positions", None),
    ], small=True)
    render_type_summary("🎯 Core portfolio", "CORE", jdf, sm['acct'])
    render_type_summary("🚀 Satellite portfolio", "SATELLITE", jdf, sm['acct'])
    st.markdown("#### 📓 Journal")

    c1, c2 = st.columns(2)
    with c1:
        f_status = st.segmented_control("Status", ["All", "Open", "Closed"], default="Open" if IS_MOBILE else "All", key="jr_status")
    with c2:
        f_type = st.segmented_control("Type", ["All", "CORE", "SATELLITE"], default="All", key="jr_type")
    stocks = sorted(jdf['Company Name'].unique())
    f_stock = st.selectbox("Stock", ["All stocks"] + stocks, key="jr_stock")
    f_pos = None
    if f_stock != "All stocks":
        # a stock can be bought, sold out and bought again: each round is its own position
        _ps = jdf[jdf['Company Name'] == f_stock]
        if f_type in ("CORE", "SATELLITE"):
            _ps = _ps[_ps['Type'] == f_type]
        _opts = {}
        for _pn, _g in _ps.groupby('Position No.'):
            _st = "open" if (_g['Status'] == 'Open').any() else "closed"
            _opts[f"Position #{_pn} · {_g['Type'].iloc[0].title()} · started {pd.Timestamp(_g['Date'].min()).strftime('%d-%b-%y')} · {_st}"] = _pn
        _labels = ["All positions"] + sorted(_opts, key=lambda k: -_opts[k])
        _pick = st.selectbox("Position", _labels, key=f"jr_pos_{f_stock}",
                             help="Pick one buy-to-sell round of this stock to see only its tranches.")
        if _pick != "All positions":
            f_pos = _opts[_pick]
    v = jdf
    if f_status in ("Open", "Closed"):
        v = v[v['Status'] == f_status]
    if f_type in ("CORE", "SATELLITE"):
        v = v[v['Type'] == f_type]
    if f_stock != "All stocks":
        v = v[v['Company Name'] == f_stock]
    if f_pos is not None:
        v = v[v['Position No.'] == f_pos]
    v = v.sort_values(['Position No.', 'Tranche No.', 'Status'], ascending=[False, True, True], kind='stable')

    st.download_button("⬇️ Download Journal (Excel)", journal_excel(jdf, sm),
                       file_name=f"Investing_Journal_{ist_now().strftime('%Y%m%d')}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption(f"{len(v)} rows · newest position first · Initial SL from your ladder (T1 −10%, T2 same ₹ risk, "
               "T3 breakeven, T4+ your manual stop or breakeven if none saved) · R = P/L ÷ initial risk (open rows: unrealized) · "
               "₹0 buys (bonus) carry no risk")
    st.caption("💸 Charges: each contract note's charges are one total for the day, so every stock gets its share of that day's turnover "
               "(STT, exchange, SEBI, GST on both sides; stamp duty on buys only). The sale DP charge is a flat ₹15.045 per stock sold that day, "
               "split by quantity. Buy_Chg / Sell_Chg are the charges on each tranche's shares; Net_P/L = P/L − buy − sell charges "
               "(open rows: after buy charges only, sell charges follow when sold).")
    try:
        _ent, _ = load_cash() if DATABASE_URL else (None, None)
        if _ent is not None:
            with st.expander("🔎 Charges cross-check against the Cash Flow tab"):
                _rr = [[(a, None), (fy, None), (money(ms), None), (money(bs), None),
                        (money(ms - bs), "#C62828" if abs(ms - bs) >= 5 else "#1B8A3A"),
                        (money(md), None), (money(bd), None)] for a, fy, ms, bs, md, bd in charges_recon(processed_trades, _ent)]
                render_compact_table(['Account', 'FY', 'Statutory (modelled)', 'Booked', 'Diff', 'DP on sales (modelled)', 'DP booked'],
                                     _rr, left_cols=(0, 1), auto_width=True, font_px=12)
                st.caption("Statutory charges are modelled at the exchange rates, so they should match the contract notes to within a few rupees; "
                           "a larger difference means a contract note is not booked yet. Booked DP is higher than DP on sales because it also holds "
                           "yearly/enabling DP charges (AMC, DDPI) that belong to the account, not to a stock.")
    except Exception:
        pass
    if v.empty:
        st.caption("Nothing matches these filters.")
        return
    d8 = lambda x: "-" if pd.isna(x) else pd.Timestamp(x).strftime('%d-%b-%y')
    if IS_MOBILE:
        cards = []
        for _, r in v.iterrows():
            is_open = r['Status'] == 'Open'
            plv = r['Unrealized P/L'] if is_open else r['Closed Position P/L']
            items = [("Date", d8(r['Date']), None), ("Shares", f"{r['No. of Shares']:,.0f}", None),
                     ("Entry", money(r['Entry Price']), None), ("Deployed", money(r['Amount Deployed'], 0), None),
                     ("Initial SL", money(r['Initial SL Price']), None), ("Initial risk", money(r['Initial Risk'], 0), None),
                     ("1R price", money(r['1R Price']), None), ("% acct risked", pct(r['% Of Account Risked'], 2), None)]
            if is_open:
                items += [("Current SL", money(r['Current SL Price']), None),
                          ("Residual risk", money(r['Residual Risk'], 0), pl_color(-r['Residual Risk']) if pd.notna(r['Residual Risk']) else None)]
            else:
                items += [("Exit", money(r['Actual Exit Price']), None), ("Exit date", d8(r['Exit Date']), None),
                          ("Acct change", pct(r['Account Change %'], 2), pl_color(r['Account Change %']))]
            items += [("R factor", rx(r['R Factor']), pl_color(r['R Factor'])), ("Days", f"{r['Duration (Days)']}", None),
                      ("Buy charges", money(r['Buy Charges']), None),
                      ("Sell charges", money(r['Sell Charges']) if not is_open else "-", None),
                      ("Net P/L", money(r['Net P/L'], 0), pl_color(r['Net P/L']))]
            cards.append(card_html(title=f"#{r['Position No.']} {r['Company Name']} · T{r['Tranche No.']}",
                                   badge=f"{r['Type'][:4]} · {r['Status']}", right=money(plv, 0), right_color=pl_color(plv), items=items))
        render_cards(cards)
        return
    rows = []
    for _, r in v.iterrows():
        is_open = r['Status'] == 'Open'
        rr = r['Residual Risk']
        rows.append([
            (r['Position No.'], None), (r['Tranche No.'], None), (d8(r['Date']), None), (r['Type'][:4], None),
            (r['Company Name'], None), (money(r['Entry Price']), None), (f"{r['No. of Shares']:,.0f}", None),
            (money(r['Amount Deployed'], 0), None), (pct(r['IC(%)']), None),
            (money(r['Initial SL Price']), None), (money(r['Initial Risk'], 0), None),
            (money(r['Current SL Price']), None), (money(rr, 0) if is_open else "-", pl_color(-rr) if is_open and pd.notna(rr) else None),
            (money(r['1R Price']), None), (money(r['Actual Exit Price']), None), (d8(r['Exit Date']), None),
            (pct(r['% Of Account Risked'], 2), None),
            (money(r['Closed Position P/L'], 0), pl_color(r['Closed Position P/L'])),
            (money(r['Unrealized P/L'], 0), pl_color(r['Unrealized P/L'])),
            (money(r['Buy Charges']), None), (money(r['Sell Charges']) if not is_open else "-", None),
            (money(r['Net P/L'], 0), pl_color(r['Net P/L'])),
            (pct(r['Account Change %'], 2), pl_color(r['Account Change %'])),
            (r['Status'], "#1F4E78" if is_open else None), (rx(r['R Factor']), pl_color(r['R Factor'])),
            (r['Duration (Days)'], None),
        ])
    render_compact_table(['Pos', 'T', 'Date', 'Type', 'Stock', 'Entry', 'Shares', 'Deployed', 'IC(%)', 'Initial_SL',
                          'Initial_Risk', 'Current_SL', 'Residual_Risk', '1R_Price', 'Exit_Price', 'Exit_Date',
                          '%_Acct_Risked', 'Closed_P/L', 'Unrealized_P/L', 'Buy_Chg', 'Sell_Chg', 'Net_P/L', 'Acct_Chg_%', 'Status', 'R', 'Days'],
                         rows, left_cols=(4,), font_px=12, fit=True, shrink=True)

# ---- weekly Unrealized_PL snapshots: catch up once per session (Friday closes are fetched from price history) ----
_weekly_missing = {}
if DATABASE_URL and not portfolio_df.empty:
    _wk_flag = f"wk_checked_{completed_fridays(1)[0]}"
    if not st.session_state.get(_wk_flag):
        try:
            _weekly_missing = weekly_catch_up()
            st.session_state[_wk_flag] = True
        except Exception as _exc:
            _weekly_missing = {"error": [str(_exc)]}

# ---- one menu entry for both: choose Trade Book or Add Trade inside it ----
if page == "Trade Book & Add Trade":
    _sec = st.segmented_control("Section", ["📒 Trade Book", "➕ Add Trade"], default="📒 Trade Book",
                                key="tb_section", label_visibility="collapsed")
    page = "Add Trade" if _sec == "➕ Add Trade" else "Trade Book"

def render_portfolio_xirr(open_df):
    """Whole-portfolio XIRR: deposits are money out, transfers back are money in, and today's value
    (shares at market + cash in the broker accounts) is the final money in."""
    if not DATABASE_URL:
        return
    try:
        ent, _typed = load_cash()
        bal = derived_cash_by_account(ent)
    except Exception:
        return
    ent = ent.dropna(subset=['date'])
    dep = ent[ent['kind'] == 'DEPOSIT']
    back = ent[ent['kind'] == 'TRANSFER_BACK']
    if dep.empty:
        return
    cash = float(sum(bal.get(a, 0.0) for a in ACCOUNTS))
    held = float(open_df['Total_Value'].sum())
    today_val = held + cash
    divs = ent[ent['kind'] == 'DIVIDEND']
    flows = [(r['date'], -float(r['amount'])) for _, r in dep.iterrows()] + \
            [(r['date'], float(r['amount'])) for _, r in back.iterrows()] + \
            [(r['date'], float(r['amount'])) for _, r in divs.iterrows()] + \
            [(pd.Timestamp(ist_now().date()), today_val)]
    rate = xirr_rate(flows)
    days = (flows[-1][0] - min(d for d, _ in flows)).days
    total_dep, total_back = float(dep['amount'].sum()), float(back['amount'].sum())
    total_div = float(divs['amount'].sum())
    gain = today_val + total_back + total_div - total_dep
    col = None if rate is None else (UP if rate >= 0 else DOWN)
    xirr_tile = ("Portfolio XIRR (annualised)", "n/a" if rate is None else (">1,000%" if rate > 10 else f"{rate:.1%}"),
                 f"since {fmt_date(min(d for d, _ in flows))} · {days:,} days", col, col)
    gain_tile = ("Net gain on money put in", money(gain, 0), f"{gain / (total_dep - total_back):.1%} of net deployed" if (total_dep - total_back) > 0 else None, pl_color(gain), None)
    value_tile = ("Value today (shares + cash)", money(today_val, 0), f"shares {money(held, 0)} · cash {money(cash, 0)}", None, None)
    cn_tile = None
    try:   # contract notes up to: date of the last trade held for each demat
        _cn = trades_df.dropna(subset=['Account']).groupby('Account')['Date of Trxn'].max()
        if len(_cn):
            cn_tile = ("Contract notes up to", "\n".join(f"{a}: {d.strftime('%d-%b-%Y')}" for a, d in _cn.items()), None, None)
    except Exception:
        cn_tile = None
    if IS_MOBILE:
        kpi_grid([xirr_tile, gain_tile], small=True)
        kpi_grid([value_tile] + ([cn_tile] if cn_tile else []), small=True)
    else:
        kpi_grid([xirr_tile, gain_tile, value_tile] + ([cn_tile] if cn_tile else []), small=True)
    st.caption("XIRR uses your deposits (money out), transfers back and dividends received (money in) and today's value as the final money in. "
               "Cash is the balance typed in the Cash Flow tab. "
               + (f"Includes {money(total_div, 0)} of dividends recorded so far." if total_div else "No dividends are recorded yet."))

def holdings_upload_xlsx(df, sheet_name):
    """Broker-style export: Stock, Current Value, Return since purchase % (unrealized / cost, in % points)."""
    from io import BytesIO
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook(); ws = wb.active; ws.title = sheet_name
    ws.append(["Stock", "Current Value", "Return since purchase %"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
    for _, r in df.iterrows():
        cost = float(r['Total_Cost'])
        ret = float(r['Unrealized_PL']) / cost * 100 if cost else 0.0
        ws.append([str(r['Stock']), round(float(r['Total_Value']), 2), round(ret, 2)])
    for i in range(2, ws.max_row + 1):
        ws.cell(i, 2).number_format = '#,##0.00'; ws.cell(i, 3).number_format = '0.00'
    ws.column_dimensions['A'].width = 16; ws.column_dimensions['B'].width = 16; ws.column_dimensions['C'].width = 26
    ws.freeze_panes = "A2"
    buf = BytesIO(); wb.save(buf)
    return buf.getvalue()

def render_export_button(df, label, sheet_name, key):
    if df.empty:
        return
    st.download_button("⬆️ Export for upload", holdings_upload_xlsx(df, sheet_name),
                       file_name=f"{label}_Holdings_{ist_now().strftime('%Y%m%d')}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=key)
    st.caption("Excel with Stock, Current Value and Return since purchase % (unrealized ÷ cost) for the open holdings below.")

if page == "Dashboard Overview":
    st.subheader("📊 Dashboard Overview")
    if portfolio_df.empty:
        st.info("No trades yet. Add one from the 'Trade Book & Add Trade' page.")
    else:
        open_df = portfolio_df[portfolio_df['Units'] > 0]
        render_portfolio_xirr(open_df)
        _ret = lambda d: (d['Unrealized_PL'] / d['Total_Cost'].where(d['Total_Cost'] != 0)).fillna(0.0)
        core_open = open_df[open_df['Type'] == 'CORE']
        sat_open = open_df[open_df['Type'] == 'SATELLITE']
        core_open = core_open.assign(_r=_ret(core_open)).sort_values('_r', ascending=False, kind='stable').drop(columns='_r')   # Return_% high to low
        sat_open = sat_open.assign(_r=_ret(sat_open)).sort_values('_r', ascending=False, kind='stable').drop(columns='_r')
        render_overview_open("🎯 Core Holdings", core_open, link_type="CORE")
        render_overview_open("🚀 Satellite Holdings", sat_open, link_type="SATELLITE")
        render_day_change_summary(core_open, sat_open)
        render_overview_booked("✅ Core P/L Booked", portfolio_df[portfolio_df['Type'] == 'CORE'], processed_trades)
        render_overview_booked("✅ Satellite P/L Booked", portfolio_df[portfolio_df['Type'] == 'SATELLITE'], processed_trades)

elif page == "Core Holdings":
    st.subheader("🎯 Core Holdings")
    core = portfolio_df[(portfolio_df['Type'] == 'CORE') & (portfolio_df['Units'] > 0)].drop(columns=['Type'])
    core = core.assign(_r=((core['Unrealized_PL'] / core['Total_Cost'].where(core['Total_Cost'] != 0)).fillna(0.0))).sort_values('_r', ascending=False, kind='stable').drop(columns='_r').reset_index(drop=True)   # Return_% high to low
    core.index = core.index + 1
    render_type_summary("📊 Core portfolio summary", "CORE")
    render_export_button(core, "Core", "Core Holdings", "exp_core")
    render_holdings_grid(core, 'CORE')
    render_totals_bar(core, '#1F77B4')

elif page == "Satellite Holdings":
    st.subheader("🚀 Satellite Holdings")
    sat = portfolio_df[(portfolio_df['Type'] == 'SATELLITE') & (portfolio_df['Units'] > 0)].drop(columns=['Type'])
    sat = sat.assign(_r=((sat['Unrealized_PL'] / sat['Total_Cost'].where(sat['Total_Cost'] != 0)).fillna(0.0))).sort_values('_r', ascending=False, kind='stable').drop(columns='_r').reset_index(drop=True)   # Return_% high to low
    sat.index = sat.index + 1
    render_type_summary("📊 Satellite portfolio summary", "SATELLITE")
    render_export_button(sat, "Satellite", "Satellite Holdings", "exp_sat")
    render_holdings_grid(sat, 'SATELLITE')
    render_totals_bar(sat, '#D62728')

elif page == "Profit/Loss":
    st.subheader("📉 Profit / Loss Booked")
    squared = portfolio_df[portfolio_df['Units'] == 0].copy()
    avg_costs = []
    for _, r in squared.iterrows():
        lots_done = build_closed_lots_table(processed_trades, r['Type'], r['Stock'])
        qty = lots_done['Qty'].sum() if not lots_done.empty else 0
        avg_costs.append(lots_done['Invested'].sum() / qty if qty else 0.0)
    squared['Avg_Cost'] = avg_costs
    render_pl_booked("🔻 Booked Losses & Closed Positions",
                     squared[squared['Realized_PL'] < 0].sort_values('Realized_PL'), is_loss=True)
    render_pl_booked("🟢 Booked Profits & Closed Positions",
                     squared[squared['Realized_PL'] > 0].sort_values('Realized_PL', ascending=False), is_loss=False)
    held_partial = portfolio_df[(portfolio_df['Units'] > 0) & (portfolio_df['Realized_PL'] > 0)]
    render_pl_partial("🟡 Partially Realized Profits (still holding)", held_partial, processed_trades)
    held_partial_loss = portfolio_df[(portfolio_df['Units'] > 0) & (portfolio_df['Realized_PL'] < 0)]
    render_pl_partial("🟠 Partially Realized Losses (still holding)", held_partial_loss, processed_trades, is_loss=True)

elif page == "Individual Stock":
    st.subheader("🔍 Individual Stock Analysis")
    GREEN, RED = "#1B8A3A", "#C62828"

    if portfolio_df.empty:
        st.info("No positions to analyze.")
    else:
        all_pos = portfolio_df.copy()
        all_pos['Open'] = all_pos['Units'] > 0
        all_pos = all_pos.sort_values(['Open', 'Stock'], ascending=[False, True])
        options = {}
        for _, r in all_pos.iterrows():
            label = f"{r['Type']} — {r['Stock']}" + ("" if r['Open'] else "  (closed)")
            options[label] = (r['Type'], r['Stock'])
        if st.session_state.get("ind_stock_choice") not in options:
            st.session_state.pop("ind_stock_choice", None)
        choice = st.selectbox("Select a stock (open positions first, then closed)", list(options.keys()),
                              key="ind_stock_choice")
        sel_type, sel_stock = options[choice]
        lots = get_remaining_lots(processed_trades, sel_type, sel_stock)
        pos_row = all_pos[(all_pos['Type'] == sel_type) & (all_pos['Stock'] == sel_stock)].iloc[0]
        cmp_price = float(pos_row['CMP'])

        _closed_left = False
        if not lots:
            st.info("No open position — this stock is fully squared off. Its realized results are below.")
            render_stock_charges(sel_type, sel_stock)
        else:
            stock_manual = {}
            if not manual_sl_df.empty:
                msub = manual_sl_df[(manual_sl_df['TYPE'] == sel_type) & (manual_sl_df['Stock'] == sel_stock)]
                for _, mr in msub.iterrows():
                    stock_manual[(str(mr['Buy_Date'])[:10], round(float(mr['Buy_Price']), 2))] = float(mr['SL_Price'])
            tranche_df = build_tranche_table(lots, cmp_price, manual_sl=stock_manual)
            # Trailing SL = the last stop-loss that was entered: the latest manual (Shaktiman) value if any,
            # otherwise the formula SL of the last tranche among 1-3
            _sl_entered = tranche_df['Stop-Loss Price'].dropna()
            trailing_sl = float(_sl_entered.iloc[-1]) if len(_sl_entered) else float('nan')

            total_qty = tranche_df['Cum. Qty'].iloc[-1]
            total_investment = tranche_df['Investment'].sum()
            weighted_avg = tranche_df['Weighted Avg Cost'].iloc[-1]
            current_sl_price = tranche_df['Stop-Loss Price'].iloc[-1]
            current_risk = tranche_df['Risk Amount (₹)'].iloc[-1]
            sl_pending = pd.isna(current_sl_price)
            current_val = total_qty * cmp_price
            current_pl = current_val - total_investment
            current_pl_pct = (current_pl / total_investment) if total_investment > 0 else 0

            if sl_pending:
                sl_value, sl_sub, sl_sub_color = "—", "Enter the Shaktiman SL below", "#B26A00"
            elif current_risk > 0:
                sl_value, sl_sub, sl_sub_color = money(current_sl_price), f"Risk ₹{current_risk:,.2f}", DOWN
            elif current_risk < 0:
                sl_value, sl_sub, sl_sub_color = money(current_sl_price), f"Locks in ₹{abs(current_risk):,.2f} profit", UP
            else:
                sl_value, sl_sub, sl_sub_color = money(current_sl_price), "Risk-free (breakeven)", UP
            kpi_grid([
                ("CMP", money(cmp_price), None, None),
                ("Weighted Avg Cost", money(weighted_avg), None, None),
                ("Unrealized P&L", money(current_pl), f"{current_pl_pct*100:+.2f}%", pl_color(current_pl)),
            ])
            if not sl_pending and current_sl_price > 0:
                sl_gap_pct = (cmp_price - current_sl_price) / current_sl_price * 100
                sl_pct_txt = f"CMP {abs(sl_gap_pct):.1f}% {'above' if sl_gap_pct >= 0 else 'below'} SL"
                sl_pct_col = UP if sl_gap_pct >= 0 else DOWN
                sl_tile = ("Current Stop-Loss", sl_value, sl_pct_txt, sl_pct_col, sl_pct_col)
            else:
                sl_tile = ("Current Stop-Loss", sl_value, sl_sub, sl_sub_color, sl_sub_color)
            _ic_sub = None
            try:   # IC (%) exactly as on the Core & Satellite Audit page: invested value / (Core + Satellite invested + cash)
                _o1, _o2 = audit_rows(sel_type), audit_rows("SATELLITE" if sel_type == "CORE" else "CORE")
                _icb = sum(r['Inv'] for r in _o1) + sum(r['Inv'] for r in _o2) + audit_cash_base()
                _m1 = next((r for r in _o1 if str(r['Stock']).strip().upper() == str(sel_stock).strip().upper()), None)
                if _m1 and _icb > 0:
                    _ic_sub = f"IC {_m1['Inv'] / _icb:.2%}"
            except Exception:
                _ic_sub = None
            kpi_grid([
                ("Total Invested Amount", money(total_investment), _ic_sub, None),
                ("Current Value", money(current_val), None, None),
                sl_tile,
            ], small=True)

            try:
                _rs = range_status(sel_stock, sel_type) if sel_type in RANGE_CFG else None
            except Exception:
                _rs = {"flag": False, "reason": "price history not available right now (Yahoo) — refresh in a minute"}
            if _rs:
                _rc = RANGE_CFG[sel_type]
                if _rs.get('flag'):
                    _pos = ""
                    if cmp_price > _rs['top']:
                        _pos = f"CMP is above the top now — a breakout once the {_rc['label']} candle closes there."
                    elif 0 < cmp_price < _rs['bottom']:
                        _pos = f"CMP is below the bottom now — a breakdown once the {_rc['label']} candle closes there."
                    st.markdown(f"##### ↔ Range-bound ({_rc['label']} closes)")
                    kpi_grid([
                        ("Status", "↔ Range-bound", f"{_rs['n']} {_rc['label']} closes inside", "#B26A00", "#B26A00"),
                        ("Top of range (highest close)", money(_rs['top']), None, None),
                        ("Bottom of range (lowest close)", money(_rs['bottom']), None, None),
                    ], small=True)
                    kpi_grid([
                        ("Range width", f"{_rs['width']:.1%}", None, None),
                        (f"Closes inside", str(_rs['n']), None, None),
                        ("Touches (top / bottom)", f"{_rs['tops']} / {_rs['bots']}", None, None),
                    ], small=True)
                    st.caption(f"Breaks out when a {_rc['label']} close is above {money(_rs['top'])} · breaks down when a close is below "
                               f"{money(_rs['bottom'])}. The flag turns off the {_rc['unit'].replace('mo','month').replace('wk','week')} that happens. {_pos}")
                else:
                    st.caption(f"↔ Range-bound ({_rc['label']}): **no** — {_rs.get('reason') or 'no range'}.")

            if sel_type in SR_CFG and cmp_price > 0:
                try:
                    _sl = sr_levels(sel_stock, sel_type)
                except Exception:
                    _sl = []
                    st.caption("📐 Support & resistance: price history not available right now (Yahoo) — refresh in a minute.")
                if _sl:
                    _sup, _res = sr_split(_sl, cmp_price, 2)
                    with st.expander(f"📐 Support & resistance ({SR_CFG[sel_type]['label']} closes)", expanded=False):
                        _srows = []
                        for _tag_i, l in reversed(list(enumerate(_res, start=1))):
                            _srows.append([(f"Resistance {_tag_i}", DOWN), (money(l['price']), None), (f"{(l['price'] - cmp_price) / cmp_price:+.1%}", None),
                                           (str(l['touches']) if l['touches'] else "—", None), (l['tag'] or "—", None),
                                           (fmt_date(l['last']) if l['last'] else "—", None)])
                        _srows.append([("CMP", None), (money(cmp_price), None), ("", None), ("", None), ("", None), ("", None)])
                        for _tag_i, l in enumerate(_sup, start=1):
                            _srows.append([(f"Support {_tag_i}", UP), (money(l['price']), None), (f"{(l['price'] - cmp_price) / cmp_price:+.1%}", None),
                                           (str(l['touches']) if l['touches'] else "—", None), (l['tag'] or "—", None),
                                           (fmt_date(l['last']) if l['last'] else "—", None)])
                        render_compact_table(['Level', 'Price', 'vs CMP', 'Touches', 'Also', 'Last tested'], _srows, left_cols=(0, 4), font_px=12)
                        if not _res:
                            st.caption("No resistance above — the stock is at its highest close in the history checked.")
                        if not _sup:
                            st.caption("No support below — the stock is at its lowest close in the history checked.")
                        st.caption("Levels are swing highs/lows of closing prices (wicks ignored) that fall within "
                                   f"{SR_CFG[sel_type]['tol']:.0%} of each other; Touches = how many swings sit at the level. "
                                   "21 EMA and the 1-year highest/lowest close are shown as extra reference levels. A guide to where price has turned before, not a forecast.")

            st.markdown("#### Tranche Breakdown & Stop-Loss (open position)")
            MANUAL_BG = "#FFE08A"   # yellow = enter this cell by hand
            t_rows = []
            for _, r in tranche_df.iterrows():
                gp, gc = r['Growth % vs Prev Tranche'], r['Growth % vs CMP']
                pl = r['Tranche P/L (₹)']
                sl_p, risk = r['Stop-Loss Price'], r['Risk Amount (₹)']
                trail_pl = r['Qty'] * (trailing_sl - r['Buy Price']) if pd.notna(trailing_sl) else float('nan')
                if r['Manual SL']:
                    sl_cell = (("enter ↓" if pd.isna(sl_p) else fmt_num(sl_p)), None, MANUAL_BG)
                elif r['Locked']:
                    sl_cell = (fmt_num(sl_p), None, MANUAL_BG)
                else:
                    sl_cell = (fmt_num(sl_p), None)
                t_rows.append([
                    (int(r['Tranche']), None), (r['Buy Date'], None),
                    (fmt_num(r['Buy Price']), None), (fmt_num(r['Qty'], 0), None),
                    (fmt_num(r['Investment'], 0), None), (fmt_num(r['Cum. Qty'], 0), None),
                    (fmt_num(r['Weighted Avg Cost']), None),
                    ("—" if pd.isna(gp) else f"{gp:.1%}", None),
                    ("—" if pd.isna(gc) else f"{gc:.1%}", GREEN if gc >= 0 else RED),
                    (r['Stop-Loss Rule'], None),
                    sl_cell,
                    ("—" if pd.isna(risk) else fmt_num(risk, 0), None),
                    (fmt_num(pl, 0), GREEN if pl >= 0 else RED),
                    ("—" if pd.isna(trailing_sl) else fmt_num(trailing_sl), None),
                    ("—" if pd.isna(trailing_sl) else fmt_num(trail_pl, 0),
                     None if pd.isna(trailing_sl) else (GREEN if trail_pl >= 0 else RED)),
                ])
            render_compact_table(
                ['#', 'Date', 'Buy ₹', 'Qty', 'Inv ₹', 'Cum Qty', 'Avg ₹',
                 'Δ Prev', 'Δ CMP', 'SL Rule', 'SL ₹', 'Risk ₹', 'P/L ₹', 'Trailing SL ₹', 'P/L @ Trail SL ₹'],
                t_rows, left_cols=(1, 9), font_px=11
            )
            render_stock_charges(sel_type, sel_stock)
            if not pd.isna(trailing_sl):
                trail_total = float((tranche_df['Qty'] * (trailing_sl - tranche_df['Buy Price'])).sum())
                st.caption(f"Trailing SL ₹{trailing_sl:,.2f} = the last stop-loss entered. P/L @ Trail SL = "
                           f"Qty × (Trailing SL − Buy ₹): what each tranche makes or loses if the stop is hit. "
                           f"Total if hit: {'-' if trail_total < 0 else ''}₹{abs(trail_total):,.0f}.")
            st.caption("SL rule: Tranche 1 = 10% below its buy price · Tranche 2 = same ₹ risk as "
                       "Tranche 1 · Tranche 3 = breakeven (avg cost of all tranches) · "
                       "Tranche 4+ = Shaktiman — stop-loss entered by hand (yellow cell) · "
                       "Manual (locked) = a stop-loss you fixed for the whole position (below).")

        # ---- four foldable panels in one row: click one to open it below, click again to close ----
        _lock_now = stock_manual.get(LOCK_KEY, 0.0) if lots else 0.0
        manual_rows = tranche_df[tranche_df['Manual SL']] if lots else None
        hist = load_sl_history(sel_type, sel_stock) if lots else None
        _panel_names = {"lock": "🔒 Lock a manual stop-loss for the whole position" + (f" — active at ₹{_lock_now:,.2f}" if _lock_now > 0 else ""),
                        "sl": "✍️ Shaktiman stop-loss — enter by hand",
                        "hist": f"🕘 Stop-loss history ({0 if hist is None else len(hist)} changes)",
                        "fifo": "📋 FIFO table"}
        _panel_ids = (["lock"] if lots else []) + (["sl"] if (lots and not manual_rows.empty) else []) + \
                     (["hist"] if (lots and not hist.empty) else []) + ["fifo"]
        _pick = st.pills("Panels", _panel_ids, selection_mode="single", default=None,
                         format_func=lambda k: _panel_names[k], key=f"panels_{sel_type}_{sel_stock}",
                         label_visibility="collapsed")

        if lots:
            # ---- whole-position locked stop-loss: for a fully deployed stock, overrides the rule-based SL ----
            if _pick == "lock":
                st.caption("Use this when you will add no more tranches. The number you enter replaces the rule-based "
                           "stop-loss, and the risk, Risk : Reward and Trailing SL pages all use it. Enter 0 to remove it "
                           "and go back to the rules.")
                with st.form(f"lock_form_{sel_type}_{sel_stock}"):
                    _default = _lock_now if _lock_now > 0 else (0.0 if sl_pending else float(current_sl_price))
                    lock_val = st.number_input("Stop-loss price for the whole position (₹)", min_value=0.0,
                                               value=max(_default, 0.0), step=0.05, format="%.2f",
                                               key=f"lock_{sel_type}_{sel_stock}")
                    if lock_val > 0:
                        _kept = total_qty * (lock_val - weighted_avg)
                        _gap = (cmp_price - lock_val) / lock_val * 100 if lock_val else 0
                        st.caption(f"If hit: {'profit' if _kept >= 0 else 'loss'} of ₹{abs(_kept):,.0f} on {total_qty:,.0f} shares "
                                   f"(avg ₹{weighted_avg:,.2f}). CMP is {abs(_gap):.1f}% {'above' if _gap >= 0 else 'below'} this level.")
                        if lock_val >= cmp_price:
                            st.warning("This stop-loss is at or above the current price, so it would trigger immediately.")
                    if st.form_submit_button("🔒 Save locked stop-loss"):
                        try:
                            save_manual_sl(sel_type, sel_stock, {LOCK_KEY: float(lock_val)})
                            load_sl_history.clear()
                        except Exception as exc:
                            st.error(f"Could not save the stop-loss: {exc}")
                        else:
                            st.rerun()

            if _pick == "sl" and not manual_rows.empty:
                if True:
                    with st.form(f"sl_form_{sel_type}_{sel_stock}"):
                        entries = {}
                        for _, mr in manual_rows.iterrows():
                            existing = mr['Stop-Loss Price']
                            entries[(mr['Buy Date'], round(float(mr['Buy Price']), 2))] = st.number_input(
                                f"Tranche {int(mr['Tranche'])} — bought {mr['Buy Date']} @ ₹{mr['Buy Price']:,.2f}",
                                min_value=0.0, value=0.0 if pd.isna(existing) else float(existing),
                                step=0.05, format="%.2f",
                                key=f"sl_{sel_type}_{sel_stock}_{mr['Buy Date']}_{mr['Buy Price']}")
                        if st.form_submit_button("💾 Save stop-loss"):
                            try:
                                save_manual_sl(sel_type, sel_stock, entries)
                                load_sl_history.clear()
                            except Exception as exc:
                                st.error(f"Could not save the stop-loss: {exc}")
                            else:
                                st.rerun()
                    if DATABASE_URL:
                        st.caption("Saved in the database — your trailing stop-loss values survive every deploy.")
                    else:
                        st.caption("⚠️ No database connected: values are kept in the app file and reset on deploy.")
            if _pick == "hist" and not hist.empty:
                if True:
                    if True:
                        h_rows = []
                        for _, hr in hist.iterrows():
                            ts = pd.Timestamp(hr['changed_at']).tz_convert('Asia/Kolkata')
                            h_rows.append([
                                (f"{ts.day}-{ts.strftime('%b-%Y %H:%M')}", None),
                                ("Whole position (locked SL)" if hr['buy_date'] == 'OVERRIDE'
                                 else f"{hr['buy_date']} @ ₹{hr['buy_price']:,.2f}", None),
                                ("cleared" if hr['sl_price'] == 0 else money(hr['sl_price']), None),
                            ])
                        render_compact_table(['When (IST)', 'Tranche (bought)', 'Stop-loss ₹'], h_rows,
                                             left_cols=(0, 1), auto_width=True)

        if _pick == "fifo":
            fifo_df = build_fifo_calc_table(processed_trades, sel_type, sel_stock)
            fifo_rows = []
            for _, r in fifo_df.iterrows():
                fifo_rows.append([
                    (r['Type'], None), (r['Stock'], None), (fmt_date(r['Buy_Date']), None),
                    (fmt_num(r['Buy_Price']), None), (fmt_num(r['Buy_Qty'], 0), None),
                    (fmt_num(r['Cum_Buy'], 0), None), (fmt_num(r['Cum_Sold'], 0), None),
                    (fmt_num(r['Depleted'], 0), None), (fmt_num(r['Rem_Qty'], 0), None),
                    (fmt_num(r['Rem_Value']), None),
                ])
            render_compact_table(
                ['Type', 'Stock', 'Buy_Date', 'Buy_Price', 'Buy_Qty', 'Cum_Buy',
                 'Cum_Sold', 'Depleted', 'Rem_Qty', 'Rem_Value'],
                fifo_rows, left_cols=(0, 1), auto_width=True
            )

        if IS_MOBILE:
            st.caption("↔ Swipe a table sideways to see all its columns.")

        # ---- XIRR for this stock (open or closed) ----
        _xr, _xd, _xf = stock_xirr(sel_type, sel_stock, cmp_price, float(pos_row['Units']))
        _out = -sum(a for _, a, *_r in _xf if a < 0)
        _in = sum(a for _, a, *_r in _xf if a > 0)
        _div = sum(a for _, a, k, *_r in _xf if k == "Dividend")
        _net = _in - _out
        _xcol = None if _xr is None else (UP if _xr >= 0 else DOWN)
        kpi_grid([
            ("XIRR (annualised)", fmt_xirr(_xr, _xd), f"over {_xd:,} days" if _xd else None, _xcol, _xcol),
            ("Total bought", money(_out), None, None),
            ("Sold + held value" if pos_row['Units'] > 0 else "Total sold", money(_in - _div),
             f"net {money(_net)}" + (f" · incl. dividends {money(_div)}" if _div else ""), pl_color(_net), None),
        ], small=True)
        if _xr is not None and _xd < 90:
            st.caption("This stock has been held for under 3 months, so the annualised XIRR is not meaningful.")
        elif _xr is None:
            st.caption("XIRR cannot be computed yet (needs at least one buy and one sale or holding value).")
        with st.expander("XIRR cash flows"):
            _xrows = [[(fmt_date(d), None), (kind, None), ("" if q is None else fmt_num(q, 0), None),
                       ("" if p is None else fmt_num(p), None),
                       (money(a), UP if a >= 0 else DOWN)] for d, a, kind, q, p in _xf]
            render_compact_table(['Date', 'Flow', 'Qty', 'Price', 'Amount ₹'], _xrows, left_cols=(0, 1), auto_width=True)
            st.caption("Buys are money out (red), sales and dividends are money in (green). The shares still held count as money in today "
                       "at the current price. XIRR is the single annual rate that makes all these dated flows add up to zero. "
                       "It is before brokerage and taxes. Dividends are those recorded in the Cash Flow tab.")

        if lots:
            _closed_pre = build_closed_lots_table(processed_trades, sel_type, sel_stock)
            _closed_left = _closed_pre.empty        # nothing sold yet: the short note sits under Risk : Reward
            _lad_col, _pyr_col = st.columns([1, 1])
            with _lad_col:
                st.markdown("#### Profit Target Ladder")
                pcts = [10, 15, 20, 25]
                _cur_pct = (cmp_price / weighted_avg - 1) * 100 if weighted_avg else 0
                render_compact_table(
                    ['Profit target'] + [f"+{p}%" for p in pcts] + [f"Current {_cur_pct:+.1f}%"],
                    [[("Target price ₹", None)] + [(fmt_num(weighted_avg * (1 + p / 100)), None) for p in pcts]
                     + [(fmt_num(cmp_price), None)]],
                    left_cols=(0,), auto_width=True
                )
                st.markdown("#### Risk : Reward")
                reward_15pct = total_investment * 0.15
                if sl_pending:
                    st.caption("Enter the Shaktiman stop-loss above to see Risk : Reward.")
                elif current_risk > 0:
                    ratio = reward_15pct / current_risk
                    st.markdown(
                        f"<p style='font-size:20px; font-weight:800; color:#8B0000;'>"
                        f"1 : {ratio:.1f}  <span style='font-size:14px; font-weight:400; color:#555;'>"
                        f"(risk ₹{current_risk:,.0f} vs. reward at 15% profit target)</span></p>",
                        unsafe_allow_html=True
                    )
                else:
                    st.markdown(
                        "<p style='font-size:20px; font-weight:800; color:#008000;'>"
                        "Position is risk-free — stop-loss is at or above breakeven.</p>",
                        unsafe_allow_html=True
                    )
                if _closed_left:
                    st.markdown("#### Closed Positions — Realized P/L")
                    st.caption("No shares have been sold yet for this stock.")
            with _pyr_col:
                st.markdown("#### Tranching Pyramid")
                # IC (%) exactly as on the Core & Satellite Audit page: invested value ÷ (Core + Satellite invested + cash)
                _own, _oth = audit_rows(sel_type), audit_rows("SATELLITE" if sel_type == "CORE" else "CORE")
                _ic_base = sum(r['Inv'] for r in _own) + sum(r['Inv'] for r in _oth) + audit_cash_base()
                _me = next((r for r in _own if str(r['Stock']).strip().upper() == str(sel_stock).strip().upper()), None)
                render_tranche_pyramids(_pyramid_df(tranche_df), sel_stock, sel_type,   # ₹0 bonus lots are not tranches: folded into the previous tranche
                                        cap_base=_ic_base if _ic_base > 0 else None,
                                        ic_pct=(_me['Inv'] / _ic_base) if (_me and _ic_base > 0) else None)
            render_next_tranche_planner(sel_type, sel_stock, lots, cmp_price, _ic_base)

        closed_df = build_closed_lots_table(processed_trades, sel_type, sel_stock)
        if not closed_df.empty or not _closed_left:
            st.markdown("#### Closed Positions — Realized P/L")
        if closed_df.empty:
            if not _closed_left:
                st.caption("No shares have been sold yet for this stock.")
        else:
            c_rows = []
            for _, r in closed_df.iterrows():
                pl, ret = r['Realized P/L'], r['Return %']
                col = GREEN if pl >= 0 else RED
                c_rows.append([
                    (int(r['Cycle']), None),
                    (fmt_date(r['Buy Date']), None), (fmt_num(r['Buy Price']), None),
                    (fmt_date(r['Sell Date']), None), (fmt_num(r['Sell Price']), None),
                    (fmt_num(r['Qty'], 0), None),
                    (fmt_num(r['Invested'], 0), None), (fmt_num(r['Proceeds'], 0), None),
                    (fmt_num(pl, 0), col),
                    ("—" if pd.isna(ret) else f"{ret:.1%}", col),
                    (int(r['Days Held']), None),
                ])
            render_compact_table(
                ['Cycle', 'Buy Date', 'Buy ₹', 'Sell Date', 'Sell ₹', 'Qty',
                 'Invested ₹', 'Proceeds ₹', 'Realized P/L ₹', 'Return', 'Days'],
                c_rows, left_cols=(1, 3)
            )
            st.caption("Each row is a sale matched FIFO to the buy lot it closed. Cycle 2, 3… means the stock "
                       "was bought again after the earlier position was fully squared off.")
            tot_pl = closed_df['Realized P/L'].sum()
            tot_inv = closed_df['Invested'].sum()
            tot_col = GREEN if tot_pl >= 0 else RED
            st.markdown(
                f"<p style='font-size:20px; font-weight:800; color:{tot_col};'>"
                f"Total Realized P/L: ₹{tot_pl:,.2f} "
                f"<span style='font-size:14px; font-weight:400;'>"
                f"({len(closed_df)} closed lot{'s' if len(closed_df) != 1 else ''}, {(tot_pl / tot_inv if tot_inv else 0):.1%} on ₹{tot_inv:,.0f} invested)"
                f"</span></p>",
                unsafe_allow_html=True
            )

        render_price_chart(sel_type, sel_stock)

elif page == "Trailing Stop Loss":
    st.subheader("🛡️ Trailing Stop Loss")
    if portfolio_df.empty:
        st.info("No positions yet.")
    else:
        render_trailing_sl("🚀 Satellite Holdings", "SATELLITE")
        render_trailing_sl("🎯 Core Holdings", "CORE")
        st.caption("Trailing SL = the last stop-loss entered for the stock: your latest Shaktiman value "
                   "(tranche 4+), otherwise the rule-based SL of its last tranche. Tranche = number of open "
                   "tranches. Difference from CMP = CMP − Trailing SL (green = CMP above the stop, red = below). Stocks are listed with the most tranches first.")

elif page == "Tranche Stop-Loss Risk":
    st.subheader("📐 Tranche Stop-Loss Risk")
    render_tranche_sl_risk()

elif page == "Trading Journal":
    st.subheader("📓 Trading Journal")
    render_journal()

elif page == "Weekly Unrealized P/L":
    st.subheader("📅 Weekly Unrealized P/L")
    st.caption("Unrealized_PL of the stocks you held at each Friday's market close (FIFO cost, closing price of that day). "
               "Only stocks you hold now are shown; the last 12 Fridays are kept.")
    if not DATABASE_URL:
        st.info("Weekly snapshots are stored in the database, which is not connected here.")
    else:
        if _weekly_missing:
            _bad = "; ".join(f"{k}: {', '.join(v)}" for k, v in _weekly_missing.items())
            st.warning(f"Could not price some stocks, so these weeks were not saved yet (will retry): {_bad}")
        wk = weekly_load()
        _held = held_now()
        wk = wk[[ (str(t).upper(), str(x).strip().upper()) in _held for t, x in zip(wk['type'], wk['stock'])]] if len(wk) else wk
        if wk.empty:
            st.info("No weekly data saved yet.")
        else:
            wk['friday'] = pd.to_datetime(wk['friday'])
            all_f = sorted(wk['friday'].unique(), reverse=True)
            shown = all_f[:WEEKLY_KEEP]
            tot_by_f = wk.groupby('friday')['unrealized'].sum()
            def _lbl(f):
                return pd.Timestamp(f).strftime("%d-%b-%y")
            if True:   # same compact-table view on phone and computer (like Tranche Stop-Loss Risk)
                hdr = ['#', 'Stock'] + [_lbl(f) for f in shown]
                _sel = set(st.session_state.get("wk_pct_sel", []))
                show_all = st.toggle("Show % growth / fall vs previous Friday for all stocks", value=False, key="wk_show_pct")
                if not IS_MOBILE:
                    st.caption("Or click the small **+%** next to a stock's name to show its % change row (click **−%** to hide it again).")
                for ptype, ttl in (("SATELLITE", "🚀 Satellite Holdings"), ("CORE", "🎯 Core Holdings")):
                    sub = wk[(wk['type'] == ptype) & (wk['friday'].isin(shown))]
                    if sub.empty:
                        continue
                    st.markdown(f"#### {ttl}")
                    piv = sub.pivot_table(index='stock', columns='friday', values='unrealized', aggfunc='sum')
                    piv_all = wk[wk['type'] == ptype].pivot_table(index='stock', columns='friday', values='unrealized', aggfunc='sum')
                    piv_cl = sub.pivot_table(index='stock', columns='friday', values='close', aggfunc='last')
                    order = sorted(piv.index)
                    if not IS_MOBILE:
                        stock_link_pills(ptype, order, f"wk_open_{ptype}")
                        stock_toggle_pills(order, f"wk_pct_{ptype}", "wk_pct_sel", ptype)
                    def _pct_cell(cur, prev):
                        """% growth / fall of unrealized P/L vs the previous Friday (sign = direction of the move)."""
                        if pd.isna(cur) or pd.isna(prev) or abs(prev) < 0.005:
                            return ("–", None)
                        pc = (cur - prev) / abs(prev) * 100
                        return (f"{'▲' if pc > 0 else '▼' if pc < 0 else ''} {pc:+.1f}%".strip(), pl_color(pc))
                    def _prev_f(f):
                        fi = all_f.index(f)
                        return all_f[fi + 1] if fi + 1 < len(all_f) else None
                    def _fall_alert(series, close_series=None):
                        """Deepest fall (15% or more) on any later Friday from the highest unrealized P/L among the shown Fridays.
                        Returns (alert cell, price-fall cell); the price fall is the stock price's % fall from its close in the
                        peak-P/L week to its latest close."""
                        ser = series.reindex(sorted(shown)).dropna()          # oldest -> newest
                        if ser.empty or ser.max() <= 0:
                            return ("N/A", None), ("N/A", None)
                        peak_d, peak = ser.idxmax(), float(ser.max())
                        later = ser[ser.index > peak_d]
                        if later.empty:
                            return ("N/A", None), ("N/A", None)
                        worst = float((peak - later.min()) / peak * 100)
                        if worst >= 15:
                            pf = ("N/A", None)
                            try:
                                cs = close_series.reindex(sorted(shown)).dropna()
                                p0, p1 = float(cs.loc[peak_d]), float(cs.iloc[-1])
                                if p0 > 0:
                                    pf = (f"▼ {(p0 - p1) / p0 * 100:.1f}%" if p1 < p0 else f"▲ {(p1 - p0) / p0 * 100:.1f}%",
                                          "#B71C1C" if p1 < p0 else "#2E7D32")
                            except Exception:
                                pass
                            return (("WRAP", f"▼ {worst:.1f}% fall from {_lbl(peak_d)}"), "#B71C1C"), pf
                        return ("N/A", None), ("N/A", None)
                    trs = []
                    for i, stk in enumerate(order, start=1):
                        _on = show_all or f"{ptype}|{stk}" in _sel
                        cells = [(i, None), ((stk if IS_MOBILE else ("LINK", f"wk_open_{ptype}", stk, f"wk_pct_{ptype}", _on)), None)]
                        pcts = [("", None), ("", None)]
                        for f in shown:
                            v = piv.loc[stk].get(f, float('nan'))
                            cells.append(("–", None) if pd.isna(v) else (money(v, 0), pl_color(v)))
                            pf = _prev_f(f)
                            pv = piv_all.loc[stk].get(pf, float('nan')) if (pf is not None and stk in piv_all.index) else float('nan')
                            pcts.append(_pct_cell(v, pv))
                        _al, _pf = _fall_alert(piv.loc[stk], piv_cl.loc[stk])
                        cells.append(_al)
                        cells.append(_pf)
                        pcts.append(("", None)); pcts.append(("", None))
                        trs.append(cells)
                        if _on:
                            trs.append(pcts)
                    tots = [("", None), ("Total", None)]
                    tot_pcts = [("", None), ("", None)]
                    _tp = wk[wk['type'] == ptype].groupby('friday')['unrealized'].sum()
                    for f in shown:
                        tv = float(sub[sub['friday'] == f]['unrealized'].sum()) if (sub['friday'] == f).any() else float('nan')
                        tots.append(("–", None) if pd.isna(tv) else (money(tv, 0), pl_color(tv)))
                        pf = _prev_f(f)
                        tot_pcts.append(_pct_cell(tv, float(_tp[pf]) if (pf is not None and pf in _tp.index) else float('nan')))
                    tots += [("", None), ("", None)]; tot_pcts += [("", None), ("", None)]
                    trs.append(tots)
                    if show_all:
                        trs.append(tot_pcts)
                    render_compact_table(hdr + ['Alert', 'Price fall'], trs, left_cols=(1, 2 + len(shown)), tot_rows=2 if show_all else 1,
                                         font_px=12, fit=True, shrink=True)
                st.markdown("#### 📊 All holdings")
                tr1 = [("", None), ("Unrealized P/L", None)]
                tr2 = [("", None), ("Change vs previous Friday", None)]
                tr3 = [("", None), ("% growth / fall vs previous Friday", None)]
                for f in shown:
                    tv = float(tot_by_f[f])
                    tr1.append((money(tv, 0), pl_color(tv)))
                    fi = all_f.index(f)
                    if fi + 1 < len(all_f):
                        pv = float(tot_by_f[all_f[fi + 1]])
                        dv = tv - pv
                        tr2.append((money(dv, 0), pl_color(dv)))
                        if abs(pv) > 0.005:
                            pc = dv / abs(pv) * 100          # % of last week's unrealized P/L (sign = direction of the move)
                            tr3.append((f"{'▲' if pc > 0 else '▼' if pc < 0 else ''} {pc:+.1f}%".strip(), pl_color(pc)))
                        else:
                            tr3.append(("–", None))
                    else:
                        tr2.append(("–", None))
                        tr3.append(("–", None))
                render_compact_table(hdr, [tr1, tr2, tr3], left_cols=(1,), font_px=12, fit=True, shrink=True)
                st.caption("% growth / fall = this Friday's change ÷ the previous Friday's unrealized P/L (green ▲ = grew, red ▼ = fell). "
                           "Shown as – when the previous week's total was nil.")
        with st.expander("⚙️ Manage snapshots"):
            st.caption("Snapshots are taken automatically for each completed Friday. Use these only to repair or extend history.")
            c1, c2 = st.columns(2)
            if c1.button("Recompute latest Friday (replace)"):
                _f = completed_fridays(1)
                _rows, _miss = weekly_compute(_f, processed_trades, overrides_df, held_now())
                weekly_save(_rows, replace=True)
                st.success(f"Saved {len(_rows)} stocks for {_f[0]:%d-%b-%Y}.") if _rows else st.warning(f"Not saved; unpriced: {_miss}")
            if c2.button("Fill any missing Fridays (last 12 weeks)"):
                _miss = weekly_catch_up()
                st.success("Up to date.") if not _miss else st.warning(f"Not saved (unpriced stocks): { {k.isoformat(): v for k, v in _miss.items()} }")

elif page == "Core & Satellite Audit":
    st.subheader("🧾 Core & Satellite Audit")
    if portfolio_df.empty:
        st.info("No positions yet.")
    else:
        render_audit("🎯 Core Audit", "CORE", "SATELLITE")
        render_audit("🚀 Satellite Audit", "SATELLITE", "CORE")
        render_audit_split()
        st.caption("Start Date = first buy date of the lots still held (FIFO). HP = whole months held. "
                   "IC = Invested Value ÷ total invested (Core + Satellite + Cash). CC = Current Value ÷ total current value. "
                   "ROI = Current ÷ Invested − 1. Cash = derived from deposits − transfers back − purchases + sale proceeds − charges "
                   "(the same base as IC(%) on the dashboard).")

elif page == "FY P&L and Balance Sheet":
    st.subheader("🏦 Financial-year Profit/Loss & Balance Sheet")
    if not DATABASE_URL:
        st.info("This report needs the database (deposits, transfers and charges).")
    elif trades_df.empty:
        st.info("No trades yet.")
    else:
        render_fy_reports()

elif page == "Trade Book":
    st.subheader("📒 Trade Book")
    if trades_df.empty:
        st.info("No trades recorded yet. Switch to ➕ Add Trade above to record one.")
    else:
        if st.session_state.get("mv_msg"):
            st.success(st.session_state.pop("mv_msg"))
        with st.expander("🔁 Move a stock between Satellite and Core"):
            st.caption("Only the marking changes. No buy or sell is recorded: the stock's trades, stop-losses and weekly "
                       "figures simply move to the other side. Its past realized P/L moves with it.")
            mv_dir = st.radio("Move", ["SATELLITE → CORE", "CORE → SATELLITE"], horizontal=True, key="mv_dir")
            _src, _dst = ("SATELLITE", "CORE") if mv_dir.startswith("SATELLITE") else ("CORE", "SATELLITE")
            _held = portfolio_df[(portfolio_df['Type'] == _src) & (portfolio_df['Units'] > 0)] if not portfolio_df.empty else portfolio_df
            _opts = sorted(_held['Stock'].astype(str).tolist()) if len(_held) else []
            if not _opts:
                st.info(f"No open {_src.title()} holdings to move.")
            else:
                mv_stock = st.selectbox("Stock", _opts, key="mv_stock")
                _r = _held[_held['Stock'].astype(str) == mv_stock].iloc[0]
                _clash = (not portfolio_df.empty) and bool(((portfolio_df['Type'] == _dst) & (portfolio_df['Stock'].astype(str) == mv_stock) & (portfolio_df['Units'] > 0)).any())
                st.markdown(f"**{esc(mv_stock)}** · {int(_r['Units']):,} units · invested ₹{float(_r['Total_Cost']):,.2f} → will be counted as **{_dst.title()}**.")
                if _clash:
                    st.warning(f"You already hold {mv_stock} in {_dst.title()}; the two positions will be combined.")
                if st.button(f"🔁 Move {mv_stock} to {_dst.title()}", type="primary", key="mv_go"):
                    try:
                        _n = move_stock_type(trades_df, overrides_df, mv_stock, _src, _dst)
                        st.session_state["mv_msg"] = f"Moved {mv_stock} to {_dst.title()} ({_n} trades re-marked)."
                        st.session_state["tb_ver"] = st.session_state.get("tb_ver", 0) + 1
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Could not move the stock: {exc}")

        tb_view = trades_df.copy()
        tb_view['_id'] = tb_view.index
        tb_view['Date of Trxn'] = pd.to_datetime(tb_view['Date of Trxn'])
        tb_view['Amount'] = tb_view['Price'].astype(float) * tb_view['Unit'].astype(float)
        tb_view['Action'] = tb_view['Unit'].apply(lambda u: 'BUY' if float(u) > 0 else 'SELL')

        f1, f2, f3 = st.columns(3)
        type_sel = f1.selectbox("Type", ["All", "CORE", "SATELLITE"])
        stock_sel = f2.selectbox("Stock", ["All"] + sorted(tb_view['Stock'].astype(str).unique().tolist()))
        action_sel = f3.selectbox("Action", ["All", "BUY", "SELL"])
        acct_sel = st.selectbox("Account", ["All"] + ACCOUNTS, key="tb_acct_sel")
        tb_view['Account'] = tb_view['Account'].fillna('')
        if acct_sel != "All":
            tb_view = tb_view[tb_view['Account'] == acct_sel]

        if type_sel != "All":
            tb_view = tb_view[tb_view['TYPE'] == type_sel]
        if stock_sel != "All":
            tb_view = tb_view[tb_view['Stock'].astype(str) == stock_sel]
        if action_sel != "All":
            tb_view = tb_view[tb_view['Action'] == action_sel]

        tb_view = tb_view.sort_values('Date of Trxn', ascending=False).reset_index(drop=True)
        tb_view.index = tb_view.index + 1
        tb_view = tb_view[['Account', 'TYPE', 'Stock', 'Date of Trxn', 'Action', 'Price', 'Unit', 'Amount', '_id']]

        # ---- table: tick a row's checkbox, then use ✏️ Edit / 🗑️ Delete just below ----
        if st.session_state.get("tb_msg"):
            st.success(st.session_state.pop("tb_msg"))

        disp = tb_view.drop(columns=['_id'])
        ev = st.dataframe(
            disp.style.format({
                'Date of Trxn': lambda d: d.strftime('%d-%b-%Y'),
                'Price': '₹{:,.2f}', 'Unit': '{:,.0f}', 'Amount': '₹{:,.2f}'
            }),
            use_container_width=True, on_select="rerun", selection_mode="single-row", key=f"tb_table_{st.session_state.get('tb_ver', 0)}"
        )
        sel_rows = ev.selection.rows if ev and ev.selection else []
        sel_id = int(tb_view['_id'].iloc[sel_rows[0]]) if sel_rows and sel_rows[0] < len(tb_view) else None
        if sel_id is None:
            st.caption("👆 Tick the box at the left of a row to edit or delete that trade.")
        else:
            sr = tb_view.iloc[sel_rows[0]]
            st.markdown(f"Selected: **{esc(str(sr['Stock']))}** · {sr['Date of Trxn'].strftime('%d-%b-%Y')} · "
                        f"{sr['Action']} {abs(float(sr['Unit'])):,.0f} @ ₹{float(sr['Price']):,.2f}")
            bb1, bb2, _sp = st.columns([1, 1, 3])
            if bb1.button("✏️ Edit", key="tb_btn_edit", use_container_width=True):
                st.session_state["tb_edit"] = sel_id
                st.session_state["tb_del"] = None
                st.rerun()
            if bb2.button("🗑️ Delete", key="tb_btn_del", use_container_width=True):
                st.session_state["tb_del"] = sel_id
                st.session_state["tb_edit"] = None
                st.rerun()

        edit_id = st.session_state.get("tb_edit")
        del_id = st.session_state.get("tb_del")
        if edit_id is not None and edit_id not in trades_df.index:
            edit_id = st.session_state["tb_edit"] = None
        if del_id is not None and del_id not in trades_df.index:
            del_id = st.session_state["tb_del"] = None

        if edit_id is not None:
            r = trades_df.loc[edit_id]
            try:
                r_date = pd.to_datetime(r['Date of Trxn']).date()
            except Exception:
                r_date = datetime.now().date()
            with st.form(f"tb_edit_form_{edit_id}"):
                st.markdown(f"**✏️ Edit trade — {esc(str(r['Stock']))}**")
                e1, e2 = st.columns(2)
                e_type = e1.selectbox("Type", ["CORE", "SATELLITE"], index=0 if str(r['TYPE']).upper() == "CORE" else 1)
                e_stock = e2.text_input("Stock Symbol", value=str(r['Stock']))
                e_date = e1.date_input("Transaction Date", r_date)
                e_price = e2.number_input("Price per Unit (₹)", min_value=0.0, step=0.01, value=float(r['Price']), format="%.4f")
                e_units = e1.number_input("Units (+ Buy, − Sell)", step=1, value=int(float(r['Unit'])))
                b1, b2 = st.columns(2)
                do_save = b1.form_submit_button("💾 Save changes", type="primary")
                do_cancel = b2.form_submit_button("Cancel")
            if do_cancel:
                st.session_state["tb_edit"] = None
                st.rerun()
            if do_save:
                e_stock = e_stock.upper().strip()
                if not e_stock or e_units == 0:
                    st.warning("Stock symbol is required and Units cannot be 0.")
                else:
                    old_key = (str(r['TYPE']).upper(), str(r['Stock']).strip(), pd.to_datetime(r['Date of Trxn']).strftime('%Y-%m-%d'), round(float(r['Price']), 2))
                    new_key = (e_type, e_stock, e_date.strftime('%Y-%m-%d'), round(float(e_price), 2))
                    upd = trades_df.copy()
                    upd.loc[edit_id, ['TYPE', 'Stock', 'Date of Trxn', 'Price', 'Unit', 'Amount']] = \
                        [e_type, e_stock, e_date.strftime('%Y-%m-%d'), e_price, e_units, e_price * e_units]
                    save_data(upd, overrides_df)
                    if float(r['Unit']) > 0 and int(e_units) > 0:
                        try:
                            rekey_manual_sl(old_key, new_key)
                        except Exception as exc:
                            st.session_state["tb_msg"] = f"Trade updated, but its stop-loss could not be moved: {exc}"
                    st.session_state["tb_edit"] = None
                    st.session_state["tb_ver"] = st.session_state.get("tb_ver", 0) + 1
                    st.session_state.setdefault("tb_msg", f"Updated trade for {e_stock}.")
                    st.rerun()

        if del_id is not None:
            r = trades_df.loc[del_id]
            st.warning(
                f"Delete this trade? **{esc(str(r['Stock']))}** · {pd.to_datetime(r['Date of Trxn']).strftime('%d-%b-%Y')} · "
                f"{'BUY' if float(r['Unit']) > 0 else 'SELL'} {abs(float(r['Unit'])):,.0f} @ ₹{float(r['Price']):,.2f}. "
                f"This changes your holdings and P/L.")
            d1, d2 = st.columns(2)
            if d1.button("🗑️ Yes, delete", type="primary", key="tb_del_yes"):
                upd = trades_df.drop(index=del_id).reset_index(drop=True)
                save_data(upd, overrides_df)
                st.session_state["tb_del"] = None
                st.session_state["tb_ver"] = st.session_state.get("tb_ver", 0) + 1
                st.session_state["tb_msg"] = f"Deleted trade for {str(r['Stock'])}."
                st.rerun()
            if d2.button("Cancel", key="tb_del_no"):
                st.session_state["tb_del"] = None
                st.rerun()

        buys = tb_view[tb_view['Action'] == 'BUY']['Amount'].sum()
        sells = -tb_view[tb_view['Action'] == 'SELL']['Amount'].sum()
        st.markdown(
            f"""
            <div style='display:flex; justify-content:space-between; flex-wrap:wrap;
                        padding:14px 18px; margin-top:10px; background-color:#F5F5F5;
                        border-top:3px solid #6A1B9A; border-radius:4px;'>
                <div style='font-size:20px; font-weight:800; color:#6A1B9A;'>Trades: {len(tb_view)}</div>
                <div style='font-size:20px; font-weight:800; color:#6A1B9A;'>Total Bought: ₹{buys:,.2f}</div>
                <div style='font-size:20px; font-weight:800; color:#6A1B9A;'>Total Sold: ₹{sells:,.2f}</div>
            </div>
            """,
            unsafe_allow_html=True
        )

        _dl = tb_view.drop(columns=['_id'])
        _x = BytesIO()
        with pd.ExcelWriter(_x, engine='openpyxl') as _w:
            _dl.to_excel(_w, sheet_name="Trade_Book", index=False)
            _ws = _w.sheets["Trade_Book"]
            for _i, _c in enumerate(_dl.columns, start=1):
                _ws.column_dimensions[_ws.cell(row=1, column=_i).column_letter].width = max(12, len(str(_c)) + 4)
        dl1, dl2, _ = st.columns([1, 1, 4])
        dl1.download_button(
            "⬇️ Download as CSV",
            _dl.to_csv(index=False).encode('utf-8'),
            file_name="trade_book.csv",
            mime="text/csv"
        )
        dl2.download_button(
            "⬇️ Download as XLSX",
            _x.getvalue(),
            file_name="trade_book.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

elif page == "Add Trade":
    st.subheader("📝 Record New Trade")
    if st.session_state.get("trade_saved_msg"):
        st.success(st.session_state.pop("trade_saved_msg"))
    known_symbols = sorted(trades_df['Stock'].astype(str).str.strip().str.upper().unique().tolist()) \
        if not trades_df.empty else []
    with st.form("new_trade_form"):
        c1, c2 = st.columns(2)
        with c1:
            p_type = st.selectbox("Type", ["CORE", "SATELLITE"])
            stock = st.selectbox(
                "Stock Symbol — type 2–3 letters to search",
                known_symbols, index=None, accept_new_options=True,
                placeholder="e.g. type BHE → BHEL  (new stock? type its full symbol)")
            stock = (stock or "").upper().strip()
            date = st.date_input("Transaction Date", datetime.now())
        with c2:
            price = st.number_input("Price per Unit (₹)", min_value=0.01, step=0.01, format="%.4f")
            units = st.number_input("Units (+ for Buy, - for Sell)", step=1)

        submitted = st.form_submit_button("Save Transaction")
        if submitted and not stock:
            st.warning("Please pick or type a stock symbol first.")
        if submitted and stock:
            new_row = pd.DataFrame([{
                'TYPE': p_type,
                'Stock': stock,
                'Date of Trxn': date.strftime('%Y-%m-%d'),
                'Price': price,
                'Unit': units,
                'Amount': price * units
            }])
            updated_trades = pd.concat([trades_df, new_row], ignore_index=True)
            save_data(updated_trades, overrides_df)
            st.session_state["trade_saved_msg"] = (
                f"Added trade for {stock} successfully!" if stock in known_symbols else
                f"Added trade for {stock} — this is a NEW symbol (first trade for it). "
                f"If that was a typo, tell me and I'll fix the Trade Book.")
            st.rerun()

elif page == "Cash Flow":
    st.subheader("💰 Cash Flow")
    if not DATABASE_URL:
        st.info("The Cash Flow page needs the database (DATABASE_URL), which is not connected here.")
        st.stop()
    try:
        ent, typed_bal = load_cash()
        bal = derived_cash_by_account(ent)
    except Exception as exc:
        st.error(f"Could not read the cash-flow data: {exc}")
        st.stop()

    def _sum(df, kind):
        return float(df.loc[df['kind'] == kind, 'amount'].sum()) if not df.empty else 0.0

    held = portfolio_df[portfolio_df['Units'] > 0] if not portfolio_df.empty else portfolio_df
    exposed = float(held['Total_Cost'].sum()) if len(held) else 0.0
    equity_val = float(held['Total_Value'].sum()) if len(held) else 0.0
    ovr = cash_get_override()
    if ovr:
        exposed, equity_val = ovr
    dep, back = _sum(ent, 'DEPOSIT'), _sum(ent, 'TRANSFER_BACK')
    bro_chg, dp_chg = _sum(ent, 'CHARGE'), _sum(ent, 'DP_CHARGE')
    chg = bro_chg + dp_chg
    cash_total = float(sum(bal.get(a, 0.0) for a in ACCOUNTS))
    _unt = untagged_trade_count()
    if _unt:
        st.warning(f"{_unt} trade(s) in the Trade Book have no account (YWA415/JAE735) and are left out of the cash balances. Tag them in the Trade Book.")
    net_dep = dep - back
    total_value = equity_val + cash_total   # worth now: shares at market value + cash
    gross = equity_val + cash_total - net_dep
    div_total = _sum(ent, 'DIVIDEND')
    net_profit = gross + div_total   # the cash balance is already after charges, so Gross Profit is too: do not deduct them again
    ret = (net_profit / net_dep) if net_dep else float('nan')

    st.markdown("#### Both accounts together")
    kpi_grid([
        ("Net Deployed", money(net_dep), None, None, None, "rgba(47,128,237,.20)"),
        ("Total Amount Deployed", money(dep), None, None),
        ("Total Transferred Back", money(back), None, None),
        ("Total Value (equity + cash)", money(total_value), None, None, None, "rgba(0,166,126,.20)"),
    ])
    kpi_grid([
        ("Exposed (Invested)", money(exposed), None, None),
        ("Cash Balance", money(cash_total), None, None),
        ("Equity Value on date", money(equity_val), None, None),
    ])
    kpi_grid([
        ("Statutory & Broker Charges", money(bro_chg), None, None),
        ("DP Charges", money(dp_chg), None, None),
        ("Charges Total", money(chg), None, None),
        ("Dividends received", money(_sum(ent, 'DIVIDEND')), None, None, UP if _sum(ent, 'DIVIDEND') else None),
    ], narrow=True)
    kpi_grid([
        ("Profit before charges", money(gross + chg), None, None, pl_color(gross + chg)),
        ("Profit after charges (before dividends)", money(gross), None, None, pl_color(gross)),
    ])
    kpi_grid([
        ("Net Profit (after charges, incl. dividends)", money(net_profit), None, None, pl_color(net_profit)),
        ("Return on Net Deployed", "-" if pd.isna(ret) else f"{ret:.2%}", None, None, pl_color(net_profit)),
    ])
    st.caption(("Exposed and Equity Value are the figures you typed in (see ✏️ below)." if ovr else
                "Exposed and Equity Value come from the holdings in this app (both accounts together).") +
               " Profit after charges = Equity Value + Cash Balance − Net Deployed; the Cash Balance is already after Statutory & Broker and DP charges, so they are not deducted again. Profit before charges = that + Charges Total. Net Profit = Profit after charges + Dividends received.")
    st.caption("💵 **How Cash Balance is derived:** the money lying unused in each broker account = Deposits − Transferred back to bank "
               "− cost of shares bought + sale proceeds − Statutory & Broker Charges − DP Charges. "
               "It is calculated automatically from the Cash Flow entries and the Trade Book (each account separately); "
               "the Cash Balance tile is both accounts added together. The figure you type from the broker/ledger (✏️ below) is only used "
               "to cross-check and flag any difference. Dividends go to your bank, not into broker cash.")

    for acct in ACCOUNTS:
        a_ent = ent[ent['account'] == acct]
        a_dep, a_back = _sum(a_ent, 'DEPOSIT'), _sum(a_ent, 'TRANSFER_BACK')
        a_bro, a_dp = _sum(a_ent, 'CHARGE'), _sum(a_ent, 'DP_CHARGE')
        st.markdown(f"#### {acct}")
        kpi_grid([
            ("Deposits", money(a_dep), None, None),
            ("Transferred Back", money(a_back), None, None),
            ("Net Deployed", money(a_dep - a_back), None, None),
            ("Statutory & Broker Charges", money(a_bro), None, None),
            ("DP Charges", money(a_dp), None, None),
            ("Cash Balance", money(bal.get(acct, 0.0)), None, None),
        ])
        _t = typed_bal.get(acct)
        if _t is not None:
            _d = round(bal.get(acct, 0.0) - float(_t), 2)
            if abs(_d) >= 1:
                st.warning(f"⚠️ {acct}: the app's cash {money(bal.get(acct, 0.0))} differs from the broker/ledger figure you entered "
                           f"({money(float(_t))}) by {money(abs(_d))}. Check for a missing or wrong trade, charge, deposit or transfer, "
                           f"or update the broker figure below once the contract note/ledger is verified.")
            else:
                st.caption(f"✅ {acct}: matches the broker/ledger figure ({money(float(_t))}).")

        def _dated_rows(kind):
            sub = a_ent[a_ent['kind'] == kind]
            rows = [[(i, None), (fmt_date(r['date']), None), (money(r['amount']), None)]
                    for i, (_, r) in enumerate(sub.iterrows(), start=1)]
            rows.append([("", None), ("Total", None), (money(float(sub['amount'].sum())), None)])
            return rows

        c1, c2, c3 = st.columns([1, 1, 1.5])
        with c1:
            st.markdown("**Deposits**")
            render_compact_table(['#', 'Date', 'Amount'], _dated_rows('DEPOSIT'), left_cols=(1,),
                                 auto_width=True, total_last=True, font_px=13)
        with c2:
            st.markdown("**Transferred back**")
            render_compact_table(['#', 'Date', 'Amount'], _dated_rows('TRANSFER_BACK'), left_cols=(1,),
                                 auto_width=True, total_last=True, font_px=13)
        with c3:
            st.markdown("**Charges** (by financial year)")
            ch = a_ent[a_ent['kind'].isin(['CHARGE', 'DP_CHARGE'])]
            fys = sorted(ch['label'].dropna().unique().tolist())
            ch_rows = []
            for fy in fys:
                b_amt = float(ch.loc[(ch['label'] == fy) & (ch['kind'] == 'CHARGE'), 'amount'].sum())
                d_amt = float(ch.loc[(ch['label'] == fy) & (ch['kind'] == 'DP_CHARGE'), 'amount'].sum())
                ch_rows.append([(fy, None), (money(b_amt), None), (money(d_amt), None), (money(b_amt + d_amt), None)])
            ch_rows.append([("Total", None), (money(a_bro), None), (money(a_dp), None), (money(a_bro + a_dp), None)])
            render_compact_table(['Fin. year', 'Statutory & Broker', 'DP Charges', 'Total'], ch_rows, left_cols=(0,),
                                 auto_width=True, total_last=True, font_px=13)

        a_div = a_ent[a_ent['kind'] == 'DIVIDEND']
        if not a_div.empty:
            st.markdown("**Dividends received** (do not change the broker cash balance; counted in XIRR and net gain)")
            d_rows = [[(i, None), (fmt_date(r['date']), None), (str(r['label']), None), (money(r['amount']), None)]
                      for i, (_, r) in enumerate(a_div.iterrows(), start=1)]
            d_rows.append([("", None), ("", None), ("Total", None), (money(float(a_div['amount'].sum())), None)])
            render_compact_table(['#', 'Ex-date', 'Stock', 'Amount'], d_rows, left_cols=(1, 2),
                                 auto_width=True, total_last=True, font_px=13)

    if st.session_state.get("cash_msg"):
        st.success(st.session_state.pop("cash_msg"))

    with st.expander("✏️ Add or update entries"):
        with st.form("cash_flow_form", clear_on_submit=True):
            st.markdown("**Record a deposit or a transfer back**")
            f1, f2 = st.columns(2)
            f_acct = f1.selectbox("Account", ACCOUNTS)
            f_kind = f2.selectbox("Type", ["Deposit", "Transferred back"])
            f_date = f1.date_input("Date", datetime.now())
            f_amt = f2.number_input("Amount (₹)", min_value=0.0, step=100.0)
            if st.form_submit_button("Save entry", type="primary"):
                if f_amt <= 0:
                    st.warning("Enter an amount above 0.")
                else:
                    cash_add_entry(f_acct, 'DEPOSIT' if f_kind == "Deposit" else 'TRANSFER_BACK', f_date, f_amt)
                    st.session_state["cash_msg"] = f"Saved {f_kind.lower()} of {money(f_amt)} for {f_acct}."
                    st.rerun()
        with st.form("cash_dividend_form", clear_on_submit=True):
            st.markdown("**Record a dividend received** (credited to your bank, so it does not change the broker cash balance)")
            v1, v2 = st.columns(2)
            v_acct = v1.selectbox("Account", ACCOUNTS, key="div_acct")
            v_stock = v2.text_input("Stock (as in the Trade Book, e.g. BEL)")
            v_date = v1.date_input("Date (ex-date or credit date)", datetime.now(), key="div_date")
            v_amt = v2.number_input("Dividend received (₹, before or after TDS as you prefer)", min_value=0.0, step=1.0, key="div_amt")
            if st.form_submit_button("Save dividend"):
                if v_amt <= 0 or not v_stock.strip():
                    st.warning("Enter the stock and an amount above 0.")
                else:
                    cash_add_entry(v_acct, 'DIVIDEND', v_date, v_amt, label=v_stock.strip().upper())
                    st.session_state["cash_msg"] = f"Saved dividend of {money(v_amt)} on {v_stock.strip().upper()} for {v_acct}."
                    st.rerun()
        with st.form("cash_charge_form", clear_on_submit=True):
            st.markdown("**Charges for a financial year** (saving the same head and year again replaces its amount)")
            g1, g2, g3, g4 = st.columns(4)
            g_acct = g1.selectbox("Account", ACCOUNTS, key="chg_acct")
            g_head = g2.selectbox("Charge head", ["Statutory & Broker Charges", "DP Charges"])
            g_fy = g3.text_input("Financial year", value="2026-27")
            g_amt = g4.number_input("Charges (₹)", min_value=0.0, step=1.0)
            if st.form_submit_button("Save charges"):
                if not g_fy.strip():
                    st.warning("Enter the financial year, e.g. 2026-27.")
                else:
                    cash_set_charge(g_acct, g_fy.strip(), g_amt, 'DP_CHARGE' if g_head == "DP Charges" else 'CHARGE')
                    st.session_state["cash_msg"] = f"Saved {g_head} of {money(g_amt)} for {g_acct}, {g_fy.strip()}."
                    st.rerun()
        with st.form("cash_holdings_form"):
            st.markdown("**Exposed and Equity Value** — by default taken from this app's holdings. "
                        "If your broker accounts hold more than the Trade Book, type the totals here.")
            k1, k2 = st.columns(2)
            k_exp = k1.number_input("Exposed / Invested (₹, both accounts)", min_value=0.0, step=100.0,
                                    value=float(ovr[0]) if ovr else float(exposed))
            k_eq = k2.number_input("Equity Value on date (₹, both accounts)", min_value=0.0, step=100.0,
                                   value=float(ovr[1]) if ovr else float(equity_val))
            kb1, kb2 = st.columns(2)
            if kb1.form_submit_button("Use these figures"):
                cash_set_override(k_exp, k_eq)
                st.session_state["cash_msg"] = "Now using the figures you typed for Exposed and Equity Value."
                st.rerun()
            if kb2.form_submit_button("Use the app's holdings"):
                cash_set_override(None, None)
                st.session_state["cash_msg"] = "Now using the holdings from this app."
                st.rerun()
        with st.form("cash_balance_form"):
            st.markdown("**Broker / ledger cash balance** (type the figure from your broker or contract note — used only to cross-check the automatic balance)")
            h1, h2 = st.columns(2)
            h_acct = h1.selectbox("Account", ACCOUNTS, key="bal_acct")
            h_amt = h2.number_input("Cash balance (₹)", min_value=0.0, step=1.0)
            if st.form_submit_button("Save cash balance"):
                cash_set_balance(h_acct, h_amt)
                st.session_state["cash_msg"] = f"Broker/ledger cash balance for {h_acct} recorded as {money(h_amt)} (cross-check only)."
                st.rerun()

    with st.expander("🗑️ Remove an entry"):
        if ent.empty:
            st.caption("No entries.")
        else:
            names = {int(r['id']): (f"{r['account']} · {'Deposit' if r['kind'] == 'DEPOSIT' else 'Transferred back' if r['kind'] == 'TRANSFER_BACK' else ('Dividend ' + str(r['label'])) if r['kind'] == 'DIVIDEND' else ('DP Charges ' if r['kind'] == 'DP_CHARGE' else 'Statutory & Broker Charges ') + str(r['label'])}"
                                    f"{'' if pd.isna(r['date']) else ' · ' + fmt_date(r['date'])} · {money(r['amount'])}")
                     for _, r in ent.iterrows()}
            pick = st.selectbox("Entry", list(names.keys()), format_func=lambda i: names[i], index=None,
                                placeholder="Pick the entry to remove")
            sure = st.checkbox("Yes, remove it")
            if st.button("🗑️ Remove entry", disabled=not (pick is not None and sure)):
                cash_delete_entry(pick)
                st.session_state["cash_msg"] = f"Removed: {names[pick]}"
                st.rerun()

elif page == "Alerts":
    st.subheader("🔔 Alerts")
    if portfolio_df.empty:
        st.info("No trades yet.")
    else:
        _open = portfolio_df[portfolio_df['Units'] > 0]
        _tname = {"CORE": "Core", "SATELLITE": "Satellite"}

        # ---------- 1 day change: every open holding, biggest gain first ----------
        _dc = _open.copy()
        _dc['_ok'] = _dc['Day_Change'].notna()
        _dc = _dc.sort_values(['_ok', 'Day_Change'], ascending=[False, False], kind='stable')
        _tot_dc = day_change_total(_dc)
        with st.expander(f"📊 1 Day Change — all open holdings ({len(_dc)})  ·  total {money(_tot_dc)}", expanded=True):
            _rows = []
            for _i, (_, r) in enumerate(_dc.iterrows(), start=1):
                _yv = float(r['Units']) * float(r['Yest_Close']) if pd.notna(r['Yest_Close']) else 0.0
                _pc = (r['Day_Change'] / _yv) if (pd.notna(r['Day_Change']) and _yv) else None
                _rows.append([(_i, None), (r['Stock'], None), (_tname.get(r['Type'], r['Type']), None),
                              (f"{int(r['Units']):,}", None), (money(r['CMP']), None), (money(r['Yest_Close']), None),
                              (money(r['Day_Change']), pl_color(r['Day_Change'])),
                              ("-" if _pc is None else f"{_pc:+.2%}", pl_color(r['Day_Change']))])
            _yv_all = float((_dc['Units'] * _dc['Yest_Close'].fillna(0)).sum())
            _rows.append([("", None), ("Total", None), ("", None), ("", None), ("", None), ("", None),
                          (money(_tot_dc), pl_color(_tot_dc)),
                          (f"{_tot_dc / _yv_all:+.2%}" if (_yv_all and pd.notna(_tot_dc)) else "-", pl_color(_tot_dc))])
            # advances (stocks up today) and declines (stocks down today), with their rupee totals
            _adv = _dc[_dc['Day_Change'] > 0]
            _dec = _dc[_dc['Day_Change'] < 0]
            _flat = len(_dc) - len(_adv) - len(_dec)
            def _yval(d):
                return float((d['Units'] * d['Yest_Close'].fillna(0)).sum())
            GBG, RBG = "#b5e3b0", "#f6c6c6"
            def _ad_row(label, d, bg):
                _v = float(d['Day_Change'].sum()) if len(d) else 0.0
                _y = _yval(d)
                return [("", "#111", bg), (label, "#111", bg), (f"{len(d)} of {len(_dc)} stocks", "#111", bg),
                        ("", "#111", bg), ("", "#111", bg), ("", "#111", bg),
                        (money(_v), "#111", bg), (f"{_v / _y:+.2%}" if _y else "-", "#111", bg)]
            _rows.append(_ad_row("Advances (up today)", _adv, GBG))
            _rows.append(_ad_row("Regress (down today)", _dec, RBG))
            render_compact_table(['#', 'Stock', 'Type', 'Units', 'CMP', 'Yest_Close', '1_Day_Change', '1 Day %'],
                                 _rows, left_cols=(1, 2), tot_rows=3, font_px=12)
            if _flat:
                st.caption(f"{_flat} holding(s) unchanged or without a price for today are in neither count.")
            st.caption("1_Day_Change = Units × (CMP − yesterday's close), biggest gain first, biggest fall last. "
                       "1 Day % = the change ÷ yesterday's value of that holding. "
                       "Advances / Regress = how many holdings are up / down today, with the rupee gain / fall they add up to.")

        # ---------- range-bound ----------
        for _pt in ("CORE", "SATELLITE"):
            _cfg = RANGE_CFG[_pt]
            _o = _open[_open['Type'] == _pt]
            _res = range_status_many(tuple(_o['Stock'].tolist()), _pt) if len(_o) else {}
            _hits = sorted([(stk, v) for stk, v in _res.items() if v and v.get('flag')], key=lambda kv: -kv[1]['n'])
            _bad = [stk for stk, v in _res.items() if v is None]
            with st.expander(f"↔ Range-bound — {_tname[_pt]} ({_cfg['label']} closes) ({len(_hits)})", expanded=False):
                if _bad:
                    st.caption(f"⚠️ Price history not available for {', '.join(_bad)} (Yahoo is busy) — refresh in a minute.")
                if not _hits:
                    st.caption("None right now.")
                else:
                    if not IS_MOBILE:
                        stock_link_pills(_pt, [k for k, _ in _hits], f"al_rng_{_pt}")
                    _rows = []
                    for _i, (stk, v) in enumerate(_hits, start=1):
                        _cmp = float(_o.loc[_o['Stock'] == stk, 'CMP'].iloc[0])
                        _pos = (_cmp - v['bottom']) / (v['top'] - v['bottom']) if v['top'] > v['bottom'] else 0
                        if _cmp > v['top']:
                            _txt, _col = f"above top — breakout if the {_cfg['label'].replace('ly', '')} closes here", "#B26A00"
                        elif 0 < _cmp < v['bottom']:
                            _txt, _col = f"below bottom — breakdown if the {_cfg['label'].replace('ly', '')} closes here", "#B26A00"
                        else:
                            _txt, _col = f"inside, {_pos:.0%} up the band", None
                        _rows.append([(_i, None), ((stk if IS_MOBILE else ("LINK", f"al_rng_{_pt}", stk)), None),
                                      (f"{v['n']} {_cfg['unit']}", None), (money(v['top']), None), (money(v['bottom']), None),
                                      (f"{v['width']:.1%}", None), (f"{v['tops']} / {v['bots']}", None),
                                      (money(_cmp), None), (_txt, _col)])
                    render_compact_table(['#', 'Stock', 'Closes inside', 'Top', 'Bottom', 'Width', 'Touches\ntop / bottom', 'CMP', 'CMP vs band'],
                                         _rows, left_cols=(1, 8), font_px=12)
                st.caption("Range-bound = closing prices (wicks ignored) stayed inside a band, tested on completed candles only: "
                           "monthly for Core, weekly for Satellite. It ends when a candle closes above the top or below the bottom. "
                           "Thresholds are in RANGE_CFG in the app code.")

        # ---------- 9/21 EMA on sold stocks ----------
        _sold = []
        for _, r in portfolio_df.iterrows():
            _lots = build_closed_lots_table(processed_trades, r['Type'], r['Stock'])
            if _lots.empty:
                continue
            _sold.append({'Stock': r['Stock'], 'Type': r['Type'], 'Units_Left': int(r['Units']),
                          'PL': _lots['Realized P/L'].sum(), 'Last_Sale': _lots['Sell Date'].max(),
                          'CMP': float(r['CMP']) if pd.notna(r['CMP']) else 0.0})
        _xm = ema_cross_up(tuple(d['Stock'] for d in _sold)) if _sold else {}
        _hit = [d for d in _sold if _xm.get(d['Stock'])]
        with st.expander(f"⬆ 9/21 EMA (weekly) — sold stocks where the 9 EMA has just crossed above the 21 EMA ({len(_hit)})", expanded=False):
            if not _hit:
                st.caption("None right now.")
            else:
                if not IS_MOBILE:
                    for _pt in ("CORE", "SATELLITE"):
                        _g = [d for d in _hit if d['Type'] == _pt]
                        if _g:
                            stock_link_pills(_pt, [d['Stock'] for d in _g], f"al_ema_{_pt}",
                                             closed=[d['Stock'] for d in _g if d['Units_Left'] == 0])
                _rows = []
                for _i, d in enumerate(sorted(_hit, key=lambda d: d['Stock']), start=1):
                    _rows.append([(_i, None), ((d['Stock'] if IS_MOBILE else ("LINK", f"al_ema_{d['Type']}", d['Stock'])), None),
                                  (_tname.get(d['Type'], d['Type']), None), (fmt_date(d['Last_Sale']), None),
                                  (money(d['PL']), pl_color(d['PL'])), (money(d['CMP']) if d['CMP'] > 0 else "—", None),
                                  ("⬆ 9>21", UP)])
                render_compact_table(['#', 'Stock', 'Type', 'Last sale', 'Realized P/L', 'CMP', 'Signal'],
                                     _rows, left_cols=(1, 2), font_px=12)
            st.caption("Weekly 9 EMA crossed above the 21 EMA from below at the latest weekly close — a possible re-entry watch for stocks you have sold.")

        # ---------- support & resistance for every open holding ----------
        for _pt in ("CORE", "SATELLITE"):
            _o = _open[_open['Type'] == _pt]
            if _o.empty:
                continue
            _allv = sr_levels_many(tuple(_o['Stock'].tolist()), _pt)
            with st.expander(f"📐 Support & Resistance — {_tname[_pt]} ({SR_CFG[_pt]['label']} closes) ({len(_o)})", expanded=False):
                _badsr = [k for k, v in _allv.items() if v is None]
                if _badsr:
                    st.caption(f"⚠️ Price history not available for {', '.join(_badsr)} (Yahoo is busy) — refresh in a minute.")
                if not IS_MOBILE:
                    stock_link_pills(_pt, _o['Stock'].tolist(), f"al_sr_{_pt}")
                _rows = []
                for _i, (_, r) in enumerate(_o.iterrows(), start=1):
                    _cmp = float(r['CMP']) if pd.notna(r['CMP']) else 0.0
                    _lv = _allv.get(r['Stock']) or []
                    if _cmp <= 0 or not _lv:
                        _cells = [("—", None)] * 4
                    else:
                        _sup, _res = sr_split(_lv, _cmp, 2)
                        _cells = [sr_cell(_res[1], _cmp, DOWN) if len(_res) > 1 else ("—", None),
                                  sr_cell(_res[0], _cmp, DOWN) if _res else ("—", None),
                                  sr_cell(_sup[0], _cmp, UP) if _sup else ("—", None),
                                  sr_cell(_sup[1], _cmp, UP) if len(_sup) > 1 else ("—", None)]
                    _rows.append([(_i, None), ((r['Stock'] if IS_MOBILE else ("LINK", f"al_sr_{_pt}", r['Stock'])), None),
                                  (money(_cmp), None)] + _cells)
                render_compact_table(['#', 'Stock', 'CMP', 'Resistance 2', 'Resistance 1', 'Support 1', 'Support 2'],
                                     _rows, left_cols=(1,), font_px=12)
                st.caption("Each cell: level · swings at that level (n×) · reference tag · distance from CMP. "
                           "Levels are swing highs/lows of closing prices (wicks ignored) within a few % of each other, on completed candles: "
                           "monthly for Core, weekly for Satellite. The 21 EMA and 1-year highest/lowest close are added as reference levels. "
                           "A guide to where price has turned before, not a forecast.")

elif page == "Notes":
    st.subheader("📝 Notes & Weekly Watchlist")
    if not DATABASE_URL:
        st.info("Notes need the database connection, which is not set up here.")
    else:
        _today = ist_now().date()
        _fd = lambda d: d.strftime("%a %d-%b-%Y")
        _msg = st.session_state.pop("notes_msg", None)
        if _msg:
            st.success(_msg)
        tab_notes, tab_wl = st.tabs(["📝 Notes", "📈 Weekly Watchlist"])

        # ---------------- Notes ----------------
        with tab_notes:
            with st.form("note_add_form", clear_on_submit=True):
                _c1, _c2 = st.columns([1, 2])
                _nd = _c1.date_input("Date", value=_today, key="note_new_date", format="DD/MM/YYYY")
                _nt = _c2.text_input("Title (optional)", key="note_new_title")
                _nb = st.text_area("Note", height=140, key="note_new_body", placeholder="Write your note here")
                if st.form_submit_button("💾 Save note", use_container_width=True):
                    if not _nb.strip():
                        st.warning("Write something in the note first.")
                    else:
                        note_add(_nd, _nt, _nb)
                        st.session_state["notes_msg"] = "Note saved."
                        st.rerun()
            _all = notes_list()
            _q = st.text_input("🔎 Search notes", key="note_search", placeholder="word in title or note").strip().lower()
            _rows = [r for r in _all if not _q or _q in (r[2] + " " + r[3]).lower()]
            st.caption(f"{len(_rows)} of {len(_all)} notes · newest first")
            for nid, nd, nt, nb in _rows:
                _head = f"{_fd(nd)}  ·  {nt}" if nt else f"{_fd(nd)}  ·  {nb.strip().splitlines()[0][:50]}"
                with st.expander(_head, expanded=False):
                    st.markdown(nb.replace("\n", "  \n"))
                    st.divider()
                    _e1, _e2 = st.columns([1, 2])
                    _ed = _e1.date_input("Date", value=nd, key=f"note_ed_d_{nid}", format="DD/MM/YYYY")
                    _et = _e2.text_input("Title", value=nt, key=f"note_ed_t_{nid}")
                    _eb = st.text_area("Note", value=nb, height=140, key=f"note_ed_b_{nid}")
                    _b1, _b2 = st.columns(2)
                    if _b1.button("💾 Update", key=f"note_upd_{nid}", use_container_width=True):
                        if _eb.strip():
                            note_update(nid, _ed, _et, _eb)
                            st.session_state["notes_msg"] = "Note updated."
                            st.rerun()
                        else:
                            st.warning("A note cannot be empty.")
                    _sure = _b2.checkbox("Yes, delete", key=f"note_sure_{nid}")
                    if _b2.button("🗑️ Delete", key=f"note_del_{nid}", disabled=not _sure, use_container_width=True):
                        note_delete(nid)
                        st.session_state["notes_msg"] = "Note deleted."
                        st.rerun()

        # ---------------- Weekly TradingView watchlist links ----------------
        with tab_wl:
            _links = wl_list()
            if _links:
                _lid, _lw, _ld, _lu, _ll = _links[0]
                st.markdown(f"**Latest: Week {_lw}** · {_fd(_ld)}" + (f" · {_ll}" if _ll else ""))
                st.link_button(f"📈 Open Week {_lw} watchlist", _lu, use_container_width=True)
            else:
                st.caption("No watchlist link saved yet. Add Week 1 below.")
            _next_wk = (max(r[1] for r in _links) + 1) if _links else 1
            with st.form("wl_add_form", clear_on_submit=True):
                st.markdown("**Add this week's TradingView watchlist link**")
                _w1, _w2 = st.columns(2)
                _wn = _w1.number_input("Week no.", min_value=1, value=int(_next_wk), step=1, key=f"wl_new_wk_{_next_wk}")
                _wd = _w2.date_input("Saturday date", value=last_saturday(_today), key="wl_new_date", format="DD/MM/YYYY")
                _wu = st.text_input("TradingView link", key="wl_new_url", placeholder="https://www.tradingview.com/watchlists/...")
                _wl = st.text_input("Label / remark (optional)", key="wl_new_label")
                if st.form_submit_button("💾 Save link", use_container_width=True):
                    if not _wu.strip().lower().startswith(("http://", "https://")):
                        st.warning("Paste the full link, starting with https://")
                    else:
                        wl_add(_wn, _wd, _wu, _wl)
                        st.session_state["notes_msg"] = f"Week {int(_wn)} link saved."
                        st.rerun()
            if _links:
                st.markdown("#### All weeks")
                for wid, wk, wd, wu, wlab in _links:
                    with st.expander(f"Week {wk}  ·  {_fd(wd)}" + (f"  ·  {wlab}" if wlab else ""), expanded=False):
                        st.link_button("📈 Open on TradingView", wu)
                        _k1, _k2 = st.columns(2)
                        _xn = _k1.number_input("Week no.", min_value=1, value=int(wk), step=1, key=f"wl_ed_n_{wid}")
                        _xd = _k2.date_input("Saturday date", value=wd, key=f"wl_ed_d_{wid}", format="DD/MM/YYYY")
                        _xu = st.text_input("Link", value=wu, key=f"wl_ed_u_{wid}")
                        _xl = st.text_input("Label / remark", value=wlab, key=f"wl_ed_l_{wid}")
                        _m1, _m2 = st.columns(2)
                        if _m1.button("💾 Update", key=f"wl_upd_{wid}", use_container_width=True):
                            if _xu.strip().lower().startswith(("http://", "https://")):
                                wl_update(wid, _xn, _xd, _xu, _xl)
                                st.session_state["notes_msg"] = "Link updated."
                                st.rerun()
                            else:
                                st.warning("The link must start with https://")
                        _ws = _m2.checkbox("Yes, delete", key=f"wl_sure_{wid}")
                        if _m2.button("🗑️ Delete", key=f"wl_del_{wid}", disabled=not _ws, use_container_width=True):
                            wl_delete(wid)
                            st.session_state["notes_msg"] = "Link deleted."
                            st.rerun()
