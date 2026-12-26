"""Core data layer and calculations for the A1254 TCSS Ration Distribution Manager.

Pure Python (sqlite3 only) so it can be tested without a GUI.
It reproduces the logic of the original Excel workbook:

  TCSS / ALLOMENT   monthly allotment per shop
  ADVANCE           60 % advance (rounded down, like Excel INT) + advance lifted
  DATA              shop ledger: allotment - invoices = balance
  LORRY             day sheet: totals per date, allotment / liftment / balance / %
  shop data         balance statement per shop
  PACS              Andipatti godown stock and bag counts
"""
import os
import sqlite3
from datetime import date, datetime
from decimal import Decimal, ROUND_FLOOR

# --------------------------------------------------------------------------
# Commodity definitions (same order as the TCSS sheet columns D..R)
# --------------------------------------------------------------------------
COMMODITIES = [
    # key,        full label,              short label, unit
    ("rice",     "Rice (PDS)",             "Rice",      "kg"),
    ("aay_rice", "AAY Rice",               "AAY Rice",  "kg"),
    ("phh_rice", "PHH Rice (Fortified)",   "PHH Rice",  "kg"),
    ("sugar",    "Sugar",                  "Sugar",     "kg"),
    ("aay_sugar", "AAY Sugar",             "AAY Sugar", "kg"),
    ("wheat",    "Wheat",                  "Wheat",     "kg"),
    ("toor",     "Toor Dhall",             "Toor Dhall", "kg"),
    ("palm",     "Palm Oil",               "Palm Oil",  "pkt"),
    ("oap",      "F.Rice OAP",             "OAP",       "kg"),
    ("noap",     "F.Rice NOAP",            "NOAP",      "kg"),
    ("p_rice",   "Police Rice",            "Pol Rice",  "kg"),
    ("p_sugar",  "Police Sugar",           "Pol Sugar", "kg"),
    ("p_wheat",  "Police Wheat",           "Pol Wheat", "kg"),
    ("p_toor",   "Police Toor Dhall",      "Pol Toor",  "kg"),
    ("p_palm",   "Police Palm Oil",        "Pol P.Oil", "pkt"),
]
NCOM = len(COMMODITIES)
QCOLS = ["q%d" % i for i in range(NCOM)]
SHORT = [c[2] for c in COMMODITIES]

# The ADVANCE sheet only works out advance for these first 9 commodities
# (Rice, AAY Rice, PHH Rice, Sugar, AAY Sugar, Wheat, Toor, Palm oil, OAP).
ADVANCE_N = 9

DEFAULT_ADVANCE_PCT = 60

# Andipatti godown (PACS sheet), rows 3..18
GODOWN_ITEMS = [
    ("FRK Raw Rice",         "rawrice"),
    ("FRK Boiled Rice",      "rice"),
    ("FRK AAY Boiled Rice",  "rice"),
    ("FRK PHH Boiled Rice",  "rice"),
    ("Sugar",                "sugar"),
    ("AAY Sugar",            "sugar"),
    ("Wheat",                "wheat"),
    ("Toor Dhall",           "dhal"),
    ("Palm Oil",             "oil"),
    ("OAP",                  "rice"),
    ("NOAP",                 "rice"),
    ("Police Boiled Rice",   "rice"),
    ("Police Sugar",         "sugar"),
    ("Police Wheat",         "wheat"),
    ("Police Toor Dhall",    "dhal"),
    ("Police Palm Oil",      "oil"),
]
BAG_KG = 50
GODOWN_COLS = 4          # entry columns per line (the PACS sheet had 2); their sum is the units
GODOWN_GROUP_TEXT = {
    "rawrice": "R.RICE (Raw rice - alone)",
    "rice": "RICE (Boiled + AAY + PHH + OAP + NOAP + Police)",
    "sugar": "SUGAR (Sugar + AAY Sugar + Police)",
    "wheat": "WHEAT (Wheat + Police)",
    "dhal": "TOOR DHALL (Toor Dhall + Police)",
    "oil": "PALM OIL (Palm Oil + Police) - packets",
}
GODOWN_GROUPS = [("rawrice", "R.Rice bags"), ("rice", "Rice bags"), ("sugar", "Sugar bags"), ("wheat", "Wheat bags"),
                 ("dhal", "Toor Dhall bags"), ("oil", "Palm Oil packets")]


def r3(x):
    """Round away floating point noise (quantities are kg in 0.5 steps)."""
    return round(float(x) + 0.0, 3)


def fnum(x):
    """Number -> display text, no trailing zeros."""
    if x is None or x == "":
        return ""
    x = r3(x)
    if x == int(x):
        return str(int(x))
    return ("%.3f" % x).rstrip("0").rstrip(".")


def parse_num(text):
    """Text -> float, '' -> 0.0. Raises ValueError on junk."""
    if text is None:
        return 0.0
    t = str(text).strip().replace(",", "")
    if t == "":
        return 0.0
    v = float(t)
    if v < 0:
        raise ValueError("negative")
    return v


def parse_sum(text):
    """'2000+1500+500' -> 4000.0 (several lorry/shop values added into one cell). Plain numbers work too."""
    parts = str(text if text is not None else "").replace(",", "").split("+")
    return round(sum(parse_num(p) for p in parts), 3)


def advance_exact(allot, pct):
    """allot * pct% as exact decimal, returned as float."""
    return r3(Decimal(str(allot)) * Decimal(str(pct)) / Decimal(100))


def advance_floor(allot, pct):
    """Excel INT(allot * pct%): rounded down (done in exact decimals)."""
    v = Decimal(str(allot)) * Decimal(str(pct)) / Decimal(100)
    return float(v.to_integral_value(rounding=ROUND_FLOOR))


# --------------------------------------------------------------------------
# Dates
# --------------------------------------------------------------------------
def parse_date(text):
    """Accepts DD-MM-YYYY, DD/MM/YYYY, DD.MM.YYYY, YYYY-MM-DD. Returns ISO str or ''."""
    if text is None:
        return ""
    if isinstance(text, (datetime, date)):
        return text.strftime("%Y-%m-%d")
    t = str(text).strip()
    if not t:
        return ""
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(t, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    raise ValueError("Date must look like 18-12-2026")


def show_date(iso):
    if not iso:
        return ""
    try:
        return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%m-%Y")
    except ValueError:
        return iso


def default_db_path():
    base = os.environ.get("A1254_DATA_DIR")
    if not base:
        docs = os.path.join(os.path.expanduser("~"), "Documents")
        base = os.path.join(docs if os.path.isdir(docs) else os.path.expanduser("~"), "A1254_TCSS_Data")
    os.makedirs(base, exist_ok=True)
    return os.path.join(base, "a1254_tcss.db")


SCHEMA = """
CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS periods(id INTEGER PRIMARY KEY, label TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS shops(
    id INTEGER PRIMARY KEY, code TEXT UNIQUE NOT NULL, name TEXT NOT NULL,
    grp TEXT NOT NULL DEFAULT 'TCSS', sl_no INTEGER, sort INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS allotments(
    period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
    shop_id INTEGER NOT NULL REFERENCES shops(id),
    {q}, PRIMARY KEY(period_id, shop_id));
CREATE TABLE IF NOT EXISTS invoices(
    id INTEGER PRIMARY KEY,
    period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
    shop_id INTEGER NOT NULL REFERENCES shops(id),
    inv_no TEXT NOT NULL DEFAULT '', inv_date TEXT NOT NULL DEFAULT '',
    raw_rice REAL NOT NULL DEFAULT 0,
    {q});
CREATE INDEX IF NOT EXISTS ix_inv ON invoices(period_id, shop_id);
CREATE TABLE IF NOT EXISTS adv_lifted(
    period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
    shop_id INTEGER NOT NULL REFERENCES shops(id),
    {q}, PRIMARY KEY(period_id, shop_id));
CREATE TABLE IF NOT EXISTS lorry_days(
    period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
    day TEXT NOT NULL, loads REAL NOT NULL DEFAULT 0, raw_rice REAL NOT NULL DEFAULT 0,
    PRIMARY KEY(period_id, day));
CREATE TABLE IF NOT EXISTS godown(
    period_id INTEGER NOT NULL REFERENCES periods(id) ON DELETE CASCADE,
    item INTEGER NOT NULL, qty REAL NOT NULL DEFAULT 0, qty2 REAL NOT NULL DEFAULT 0,
    qty3 REAL NOT NULL DEFAULT 0, qty4 REAL NOT NULL DEFAULT 0,
    PRIMARY KEY(period_id, item));
""".format(q=", ".join("%s REAL NOT NULL DEFAULT 0" % c for c in QCOLS))


class Database:
    def __init__(self, path=None):
        self.path = path or default_db_path()
        self.con = sqlite3.connect(self.path)
        self.con.row_factory = sqlite3.Row
        self.con.execute("PRAGMA foreign_keys=ON")
        self.con.executescript(SCHEMA)
        have = {r[1] for r in self.con.execute("PRAGMA table_info(godown)")}
        if "raw_rice" not in {r[1] for r in self.con.execute("PRAGMA table_info(invoices)")}:
            self.con.execute("ALTER TABLE invoices ADD COLUMN raw_rice REAL NOT NULL DEFAULT 0")   # R.Rice per invoice
        for col in ("qty3", "qty4"):          # databases made before 4 entry columns existed
            if col not in have:
                self.con.execute("ALTER TABLE godown ADD COLUMN %s REAL NOT NULL DEFAULT 0" % col)
        self.con.commit()

    def close(self):
        self.con.close()

    # ---- settings -------------------------------------------------------
    def get_meta(self, key, default=None):
        r = self.con.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
        return r[0] if r else default

    def set_meta(self, key, value):
        self.con.execute("INSERT INTO meta(key,value) VALUES(?,?) "
                         "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))
        self.con.commit()

    @property
    def advance_pct(self):
        try:
            return float(self.get_meta("advance_pct", DEFAULT_ADVANCE_PCT))
        except ValueError:
            return float(DEFAULT_ADVANCE_PCT)

    # ---- periods --------------------------------------------------------
    def periods(self):
        return [(r["id"], r["label"]) for r in
                self.con.execute("SELECT id,label FROM periods ORDER BY id")]

    def period_id(self, label, create=True):
        label = label.strip().upper()
        r = self.con.execute("SELECT id FROM periods WHERE label=?", (label,)).fetchone()
        if r:
            return r[0]
        if not create:
            return None
        cur = self.con.execute("INSERT INTO periods(label) VALUES(?)", (label,))
        self.con.commit()
        return cur.lastrowid

    def delete_period(self, pid):
        self.con.execute("DELETE FROM periods WHERE id=?", (pid,))
        self.con.commit()

    def copy_allotment(self, from_pid, to_pid):
        cols = ",".join(QCOLS)
        self.con.execute("DELETE FROM allotments WHERE period_id=?", (to_pid,))
        self.con.execute("INSERT INTO allotments(period_id,shop_id,%s) "
                         "SELECT ?,shop_id,%s FROM allotments WHERE period_id=?" % (cols, cols),
                         (to_pid, from_pid))
        self.con.commit()

    # ---- shops ----------------------------------------------------------
    def shops(self):
        return [dict(r) for r in self.con.execute(
            "SELECT * FROM shops ORDER BY sort, sl_no, code")]

    def shop_by_code(self, code):
        r = self.con.execute("SELECT * FROM shops WHERE code=?", (code.strip().upper(),)).fetchone()
        return dict(r) if r else None

    def save_shop(self, code, name, grp, sl_no=None, shop_id=None, sort=None):
        code = code.strip().upper()
        name, grp = name.strip(), (grp.strip() or "TCSS")
        if not code or not name:
            raise ValueError("Shop code and name are required")
        if shop_id is None:
            if sort is None:
                sort = (self.con.execute("SELECT COALESCE(MAX(sort),0)+1 FROM shops").fetchone()[0])
            cur = self.con.execute(
                "INSERT INTO shops(code,name,grp,sl_no,sort) VALUES(?,?,?,?,?)",
                (code, name, grp, sl_no, sort))
            self.con.commit()
            return cur.lastrowid
        self.con.execute("UPDATE shops SET code=?,name=?,grp=?,sl_no=? WHERE id=?",
                         (code, name, grp, sl_no, shop_id))
        self.con.commit()
        return shop_id

    def delete_shop(self, shop_id):
        n = 0
        for t in ("allotments", "invoices", "adv_lifted"):
            n += self.con.execute("SELECT COUNT(*) FROM %s WHERE shop_id=?" % t, (shop_id,)).fetchone()[0]
        if n:
            raise ValueError("This shop has allotment / invoice data and cannot be deleted.")
        self.con.execute("DELETE FROM shops WHERE id=?", (shop_id,))
        self.con.commit()

    # ---- generic per-shop quantity tables (allotments, adv_lifted) --------
    def _qrows(self, table, pid):
        out = {}
        for r in self.con.execute("SELECT * FROM %s WHERE period_id=?" % table, (pid,)):
            out[r["shop_id"]] = [r[c] for c in QCOLS]
        return out

    def _set_q(self, table, pid, shop_id, idx, value):
        self.con.execute("INSERT OR IGNORE INTO %s(period_id,shop_id) VALUES(?,?)" % table, (pid, shop_id))
        self.con.execute("UPDATE %s SET %s=? WHERE period_id=? AND shop_id=?" % (table, QCOLS[idx]),
                         (float(value), pid, shop_id))
        self.con.commit()

    def _set_qrow(self, table, pid, shop_id, vals):
        vals = [float(v or 0) for v in vals] + [0.0] * (NCOM - len(vals))
        self.con.execute("INSERT OR IGNORE INTO %s(period_id,shop_id) VALUES(?,?)" % table, (pid, shop_id))
        self.con.execute("UPDATE %s SET %s WHERE period_id=? AND shop_id=?" %
                         (table, ",".join(c + "=?" for c in QCOLS)), vals + [pid, shop_id])

    def allotments(self, pid):
        return self._qrows("allotments", pid)

    def set_allotment(self, pid, shop_id, idx, value):
        self._set_q("allotments", pid, shop_id, idx, value)

    def adv_lifted(self, pid):
        return self._qrows("adv_lifted", pid)

    def set_adv_lifted(self, pid, shop_id, idx, value):
        self._set_q("adv_lifted", pid, shop_id, idx, value)

    # ---- invoices -------------------------------------------------------
    def invoices(self, pid, shop_id=None, day=None):
        sql, args = "SELECT * FROM invoices WHERE period_id=?", [pid]
        if shop_id is not None:
            sql += " AND shop_id=?"
            args.append(shop_id)
        if day is not None:
            sql += " AND inv_date=?"
            args.append(day)
        sql += " ORDER BY inv_date, id"
        out = []
        for r in self.con.execute(sql, args):
            d = dict(r)
            d["q"] = [r[c] for c in QCOLS]
            d["raw"] = r["raw_rice"]
            out.append(d)
        return out

    def save_invoice(self, pid, shop_id, inv_no, inv_date, q, invoice_id=None, raw=0.0):
        q = [float(v or 0) for v in q] + [0.0] * (NCOM - len(q))
        if invoice_id is None:
            self.con.execute(
                "INSERT INTO invoices(period_id,shop_id,inv_no,inv_date,raw_rice,%s) VALUES(?,?,?,?,?,%s)"
                % (",".join(QCOLS), ",".join("?" * NCOM)),
                [pid, shop_id, str(inv_no).strip(), inv_date, float(raw or 0)] + q)
        else:
            self.con.execute(
                "UPDATE invoices SET shop_id=?,inv_no=?,inv_date=?,raw_rice=?,%s WHERE id=?"
                % ",".join(c + "=?" for c in QCOLS),
                [shop_id, str(inv_no).strip(), inv_date, float(raw or 0)] + q + [invoice_id])
        self.con.commit()

    def delete_invoice(self, invoice_id):
        self.con.execute("DELETE FROM invoices WHERE id=?", (invoice_id,))
        self.con.commit()

    def invoice_totals(self, pid):
        """shop_id -> list of lifted quantities."""
        tot = {}
        for r in self.con.execute("SELECT * FROM invoices WHERE period_id=?", (pid,)):
            t = tot.setdefault(r["shop_id"], [0.0] * NCOM)
            for i, c in enumerate(QCOLS):
                t[i] += r[c]
            t[0] += r["raw_rice"]            # Rice lifted = R.Rice + B.Rice
        return {k: [r3(x) for x in v] for k, v in tot.items()}

    # ---- lorry days -------------------------------------------------------
    def lorry_meta(self, pid):
        return {r["day"]: (r["loads"], r["raw_rice"]) for r in
                self.con.execute("SELECT * FROM lorry_days WHERE period_id=?", (pid,))}

    def set_lorry(self, pid, day, loads=None, raw_rice=None):
        self.con.execute("INSERT OR IGNORE INTO lorry_days(period_id,day) VALUES(?,?)", (pid, day))
        if loads is not None:
            self.con.execute("UPDATE lorry_days SET loads=? WHERE period_id=? AND day=?", (loads, pid, day))
        if raw_rice is not None:
            self.con.execute("UPDATE lorry_days SET raw_rice=? WHERE period_id=? AND day=?", (raw_rice, pid, day))
        self.con.commit()

    # ---- godown ---------------------------------------------------------
    def godown(self, pid):
        out = [[0.0] * GODOWN_COLS for _ in GODOWN_ITEMS]
        for r in self.con.execute("SELECT * FROM godown WHERE period_id=?", (pid,)):
            if 0 <= r["item"] < len(out):
                out[r["item"]] = [r["qty"], r["qty2"], r["qty3"], r["qty4"]]
        return out

    def set_godown(self, pid, item, col, value):
        self.con.execute("INSERT OR IGNORE INTO godown(period_id,item) VALUES(?,?)", (pid, item))
        self.con.execute("UPDATE godown SET %s=? WHERE period_id=? AND item=?" % ("qty", "qty2", "qty3", "qty4")[col],
                         (float(value), pid, item))
        self.con.commit()

    # ---- bulk load ('package' = dict produced by excel_io.read_workbook) ----------
    def load_package(self, pkg, period_label, replace=True):
        """Write a package into the database for the given period label."""
        pid = self.period_id(period_label)
        code2id = {}
        for i, s in enumerate(pkg["shops"]):
            ex = self.shop_by_code(s["code"])
            if ex:
                self.con.execute("UPDATE shops SET name=?,grp=?,sl_no=? WHERE id=?",
                                 (s["name"], s["grp"], s.get("sl_no"), ex["id"]))
                code2id[s["code"]] = ex["id"]
            else:
                code2id[s["code"]] = self.save_shop(s["code"], s["name"], s["grp"], s.get("sl_no"),
                                                    sort=s.get("sort", i + 1))
        if replace:
            for t in ("allotments", "invoices", "adv_lifted", "lorry_days", "godown"):
                self.con.execute("DELETE FROM %s WHERE period_id=?" % t, (pid,))
        for code, q in pkg.get("allot", {}).items():
            if code in code2id:
                self._set_qrow("allotments", pid, code2id[code], q)
        for code, q in pkg.get("adv_lifted", {}).items():
            if code in code2id and any(q):
                self._set_qrow("adv_lifted", pid, code2id[code], q)
        for inv in pkg.get("invoices", []):
            if inv["code"] in code2id:
                self.con.execute(
                    "INSERT INTO invoices(period_id,shop_id,inv_no,inv_date,%s) VALUES(?,?,?,?,%s)"
                    % (",".join(QCOLS), ",".join("?" * NCOM)),
                    [pid, code2id[inv["code"]], inv.get("inv_no", ""), inv.get("date", "")] +
                    [float(v or 0) for v in inv["q"]])
        for d in pkg.get("lorry", []):
            self.con.execute("INSERT OR REPLACE INTO lorry_days(period_id,day,loads,raw_rice) VALUES(?,?,?,?)",
                             (pid, d["day"], d.get("loads", 0), d.get("raw_rice", 0)))
        for i, vals in enumerate(pkg.get("godown", [])):
            v = (list(vals) + [0.0] * GODOWN_COLS)[:GODOWN_COLS]
            if any(v):
                self.con.execute("INSERT OR REPLACE INTO godown(period_id,item,qty,qty2,qty3,qty4) VALUES(?,?,?,?,?,?)",
                                 [pid, i] + v)
        self.con.commit()
        return pid


# --------------------------------------------------------------------------
# Calculations
# --------------------------------------------------------------------------
def column_totals(rows, n=NCOM):
    t = [0.0] * n
    for r in rows:
        for i in range(n):
            t[i] += r[i]
    return [r3(x) for x in t]


def shop_statement(db, pid):
    """One entry per shop: allotment, lifted (invoices), balance, advance numbers."""
    allot = db.allotments(pid)
    lifted = db.invoice_totals(pid)
    adv_l = db.adv_lifted(pid)
    pct = db.advance_pct
    out = []
    for s in db.shops():
        a = allot.get(s["id"], [0.0] * NCOM)
        l = lifted.get(s["id"], [0.0] * NCOM)
        al = adv_l.get(s["id"], [0.0] * NCOM)
        out.append({
            "shop": s,
            "allot": a,
            "lifted": l,
            "balance": [r3(a[i] - l[i]) for i in range(NCOM)],
            "adv_exact": [advance_exact(a[i], pct) for i in range(ADVANCE_N)],
            "adv": [advance_floor(a[i], pct) for i in range(ADVANCE_N)],
            "adv_lifted": al[:ADVANCE_N],
            "adv_balance": [r3(advance_floor(a[i], pct) - al[i]) for i in range(ADVANCE_N)],
        })
    return out


def grouped(statements):
    """[(group name, [statement, ...]), ...] with groups in order of first appearance."""
    order, bucket = [], {}
    for st in statements:
        g = st["shop"]["grp"]
        if g not in bucket:
            bucket[g] = []
            order.append(g)
        bucket[g].append(st)
    return [(g, bucket[g]) for g in order]


def has_activity(st):
    return any(st["allot"]) or any(st["lifted"]) or any(st["adv_lifted"])


def day_sheet(db, pid):
    """Rows per date + summary (TOTAL / ALLOTMENT / LIFTMENT / BALANCE / %)."""
    meta = db.lorry_meta(pid)
    per_day = {}
    for inv in db.invoices(pid):
        d = per_day.setdefault(inv["inv_date"], {"shops": set(), "q": [0.0] * NCOM, "raw": 0.0})
        d["shops"].add(inv["shop_id"])
        d["raw"] += inv["raw"]
        for i in range(NCOM):
            d["q"][i] += inv["q"][i]
    days = sorted(set(per_day) | set(meta), key=lambda x: (x == "", x))
    rows = []
    for d in days:
        pd = per_day.get(d, {"shops": set(), "q": [0.0] * NCOM, "raw": 0.0})
        loads, extra_raw = meta.get(d, (0.0, 0.0))
        raw = r3(pd["raw"] + extra_raw)            # R.Rice from invoices (+ any typed-in extra)
        q = [r3(x) for x in pd["q"]]
        rows.append({"day": d, "shops": len(pd["shops"]), "loads": loads, "raw_rice": raw,
                     "q": q, "rice_total": r3(q[0] + raw), "total": r3(sum(q) + raw)})
    tot_q = column_totals([r["q"] for r in rows])
    tot_raw = r3(sum(r["raw_rice"] for r in rows))
    allot = column_totals(list(db.allotments(pid).values()))
    lift = list(tot_q)
    lift[0] = r3(lift[0] + tot_raw)       # raw rice counts towards rice liftment (F31 = E28+F28)
    bal = [r3(allot[i] - lift[i]) for i in range(NCOM)]
    pctv = [r3(lift[i] / allot[i] * 100) if allot[i] else 0.0 for i in range(NCOM)]
    return {
        "rows": rows,
        "total_q": tot_q, "total_raw": tot_raw, "total_rice": r3(tot_q[0] + tot_raw),
        "total_shops": sum(r["shops"] for r in rows),
        "total_loads": r3(sum(r["loads"] for r in rows)),
        "total_all": r3(sum(r["total"] for r in rows)),
        "allot": allot, "lift": lift, "balance": bal, "pct": pctv,
        "allot_sum": r3(sum(allot)), "lift_sum": r3(sum(lift)), "bal_sum": r3(sum(bal)),
    }


def shop_to_godown_rows(vals):
    """A shop's 15 commodity values (a row) -> the 16 godown lines (a column).
    Godown line 0 is raw rice (no allotment column), lines 1..15 follow the commodity order."""
    v = [float(x or 0) for x in vals] + [0.0] * NCOM
    return [0.0] + [r3(x) for x in v[:NCOM]]


def parse_clipboard_values(text):
    """Numbers copied from Excel / the app (tab, space or line separated) -> 16 godown lines."""
    import re
    nums = [float(x.replace(",", "")) for x in re.findall(r"-?\d[\d,]*\.?\d*|-?\.\d+", str(text))]
    if len(nums) == NCOM:
        return shop_to_godown_rows(nums)
    if len(nums) == len(GODOWN_ITEMS):
        return [r3(x) for x in nums]
    raise ValueError("Expected %d numbers (one shop's row) but found %d." % (NCOM, len(nums)))


def bags_kg(units):
    """510 -> (10, 10): whole 50 kg bags and the loose kilograms left over."""
    b = int(units // BAG_KG + 1e-9)
    return b, r3(units - b * BAG_KG)


def bk_text(units):
    b, k = bags_kg(units)
    return "%s bags" % b + (" %s kg" % fnum(k) if k else "")


def godown_summary(items):
    """items: [[qty, qty2], ...] -> per-row units, bag groups, grand total (PACS sheet)."""
    units = [r3(sum(v)) for v in items]
    groups = {}
    for (name, grp), u in zip(GODOWN_ITEMS, units):
        groups[grp] = groups.get(grp, 0.0) + u
    bags = {}
    for grp, _label in GODOWN_GROUPS:
        v = groups.get(grp, 0.0)
        bags[grp] = r3(v) if grp == "oil" else r3(v / BAG_KG)
    bag_total = r3(sum(v for g, v in bags.items() if g != "oil"))      # rice + sugar + wheat + toor dhall bags
    weight_units = r3(sum(u for (n, g), u in zip(GODOWN_ITEMS, units) if g != "oil"))
    col_totals = [r3(sum(v[i] for v in items)) for i in range(GODOWN_COLS)]
    return {"units": units, "units_total": r3(sum(units)), "col_totals": col_totals, "bags": bags, "bags_total": bag_total,
            "oil_packets": bags.get("oil", 0.0), "group_units": {g: r3(v) for g, v in groups.items()},
            "item_bk": [None if g == "oil" else bags_kg(u) for (n, g), u in zip(GODOWN_ITEMS, units)],
            "weight_units": weight_units, "weight_bk": bags_kg(weight_units)}
