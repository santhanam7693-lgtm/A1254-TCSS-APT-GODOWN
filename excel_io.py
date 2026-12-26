"""Excel import / export for the A1254 TCSS app (needs openpyxl)."""
import re
from datetime import datetime, date

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import core
from core import NCOM, SHORT, COMMODITIES, GODOWN_ITEMS, GODOWN_GROUPS, BAG_KG

# Group header texts in the STORE sheet are in an old Tamil font encoding.
GROUP_NAMES = {
    "tcss": "TCSS",
    "flkiyf;fz;l paccs": "Kadamalaikundu PACCS",
    "kapyhlk;ghiw paccs": "Mayiladumparai PACCS",
    "turehl paccs": "Varusanadu PACCS",
}
WOMEN_GROUP = "Women Shops"


def _num(v):
    if isinstance(v, bool) or v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def _is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def _iso(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    try:
        return core.parse_date(v)
    except ValueError:
        return ""


def guess_period_label(path):
    """JAN_2027_DAY_SHEET.xlsx -> 'JAN 2027'."""
    m = re.search(r"(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*[ _\-]*((?:19|20)\d\d)",
                  path.upper())
    return "%s %s" % (m.group(1), m.group(2)) if m else ""


def _tcss_row_ref(formula):
    m = re.match(r"=\s*'?TCSS'?!\$?[A-Z]+\$?(\d+)$", str(formula).strip(), re.I)
    return int(m.group(1)) if m else None


def read_allotment_sheet(ws):
    """TCSS-format sheet: row 1 header, col A sl.no, B code, C name, D..R quantities."""
    shops, allot, rowmap = [], {}, {}
    for r in range(2, ws.max_row + 1):
        code = ws.cell(r, 2).value
        if code is None or not str(code).strip():
            continue
        code = str(code).strip().upper()
        name = str(ws.cell(r, 3).value or code).strip()
        sl = ws.cell(r, 1).value
        sl = int(sl) if isinstance(sl, (int, float)) else None
        shops.append({"code": code, "name": name, "grp": "TCSS", "sl_no": sl, "sort": len(shops) + 1})
        allot[code] = [_num(ws.cell(r, 4 + i).value) for i in range(NCOM)]
        rowmap[r] = code
    return shops, allot, rowmap


def read_workbook(path):
    """Read the original Excel day sheet into a package dict for Database.load_package."""
    wb = openpyxl.load_workbook(path)           # formulas, so we can follow TCSS!Dn references
    names = {n.strip().upper(): n for n in wb.sheetnames}
    if "TCSS" not in names:
        raise ValueError("This file has no 'TCSS' sheet, so it is not the day-sheet format.")
    shops, allot, rowmap = read_allotment_sheet(wb[names["TCSS"]])
    pkg = {"shops": shops, "allot": allot, "adv_lifted": {}, "invoices": [], "lorry": [], "godown": []}

    # groups from STORE
    if "STORE" in names:
        ws = wb[names["STORE"]]
        grp, g = "TCSS", {}
        for r in range(1, ws.max_row + 1):
            a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
            if isinstance(a, str) and not b:
                key = " ".join(a.lower().split())
                grp = GROUP_NAMES.get(key, " ".join(a.split()))
            elif b:
                g[str(b).strip().upper()] = grp
        for s in shops:
            s["grp"] = g.get(s["code"]) or (WOMEN_GROUP if s["code"].startswith("23CO") else "TCSS")
    else:
        for s in shops:
            if s["code"].startswith("23CO"):
                s["grp"] = WOMEN_GROUP

    # ledger invoices from DATA
    if "DATA" in names:
        ws = wb[names["DATA"]]
        r, last = 1, ws.max_row
        while r <= last:
            if str(ws.cell(r, 4).value or "").strip().upper() == "ALLOT" and ws.cell(r, 2).value:
                ref = _tcss_row_ref(ws.cell(r, 6).value)
                code = rowmap.get(ref) or str(ws.cell(r, 2).value).strip().upper()
                k = r + 1
                while k <= last and str(ws.cell(k, 4).value or "").strip().upper() != "BALANCE":
                    q = [ws.cell(k, 6 + i).value for i in range(NCOM)]
                    if any(isinstance(v, (int, float)) and not isinstance(v, bool) and v for v in q):
                        pkg["invoices"].append({
                            "code": code, "inv_no": str(ws.cell(k, 4).value or "").strip(),
                            "date": _iso(ws.cell(k, 5).value), "q": [_num(v) for v in q]})
                    k += 1
                r = k
            r += 1

    # advance lifted (manual line, 3 rows below the ALLOT line) from ADVANCE
    if "ADVANCE" in names:
        ws = wb[names["ADVANCE"]]
        for r in range(1, ws.max_row + 1):
            if str(ws.cell(r, 3).value or "").strip().upper() == "ALLOT":
                ref = _tcss_row_ref(ws.cell(r, 4).value)
                code = rowmap.get(ref)
                if not code:
                    continue
                vals = [ws.cell(r + 3, 4 + i).value for i in range(NCOM)]
                vals = [0.0 if _is_formula(v) else _num(v) for v in vals]
                if any(vals):
                    pkg["adv_lifted"][code] = vals

    # lorry loads and raw rice
    if "LORRY" in names:
        ws = wb[names["LORRY"]]
        for r in range(5, 28):
            d = _iso(ws.cell(r, 2).value)
            if d:
                pkg["lorry"].append({"day": d, "loads": _num(ws.cell(r, 4).value),
                                     "raw_rice": _num(ws.cell(r, 5).value)})

    # godown stock
    if "PACS" in names:
        ws = wb[names["PACS"]]
        for i in range(len(GODOWN_ITEMS)):
            a, b = ws.cell(3 + i, 7).value, ws.cell(3 + i, 8).value
            pkg["godown"].append([0.0 if _is_formula(a) else _num(a), 0.0 if _is_formula(b) else _num(b)])
    return pkg


# --------------------------------------------------------------------------
# Export
# --------------------------------------------------------------------------
THIN = Side(style="thin", color="444444")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
GROUP_FILL = PatternFill("solid", fgColor="E2EFDA")
BOLD = Font(bold=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _style_range(ws, r1, r2, c1, c2, fill=None, bold=False):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            cell.border = BORDER
            cell.font = Font(size=12, bold=bool(bold))
            if fill:
                cell.fill = fill
            if c > 3 and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.##"


def _header(ws, row, labels, start=1):
    for i, t in enumerate(labels):
        c = ws.cell(row, start + i, t)
        c.font, c.fill, c.alignment, c.border = Font(bold=True, size=12), HEAD_FILL, CENTER, BORDER
    ws.row_dimensions[row].height = 38


def _title(ws, text, sub=None):
    ws.cell(1, 1, text).font = Font(bold=True, size=17)
    if sub:
        ws.cell(2, 1, sub).font = Font(italic=True, size=12)


def _finish(ws, widths, freeze, landscape=True):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = round(w * 1.2, 1)
    for r in range(5, ws.max_row + 1):
        ws.row_dimensions[r].height = 21
    ws.freeze_panes = freeze
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def export_workbook(db, pid, label, path):
    pct = db.advance_pct
    org = db.get_meta("org_name", "A1254 TCSS")
    stm = core.shop_statement(db, pid)
    wb = openpyxl.Workbook()

    # --- TCSS (allotment) ---
    ws = wb.active
    ws.title = "TCSS"
    _title(ws, "%s - Allotment" % org, "Period: %s" % label)
    _header(ws, 4, ["Sl.No", "FPS Code", "FPS Name", "Group"] + SHORT + ["Total"])
    r = 5
    for s in stm:
        if not any(s["allot"]):
            continue
        sh = s["shop"]
        ws.append([sh["sl_no"], sh["code"], sh["name"], sh["grp"]] + s["allot"] + [core.r3(sum(s["allot"]))])
        r += 1
    tot = core.column_totals([s["allot"] for s in stm])
    ws.append(["", "", "TOTAL", ""] + tot + [core.r3(sum(tot))])
    _style_range(ws, 5, r, 1, 5 + NCOM)
    _style_range(ws, r, r, 1, 5 + NCOM, TOTAL_FILL, True)
    _finish(ws, [7, 12, 22, 22] + [10] * NCOM + [12], "E5")

    # --- ADVANCE DATA ---
    ws = wb.create_sheet("ADVANCE")
    _title(ws, "%s - Advance lifting (%s%% of allotment, rounded down)" % (org, core.fnum(pct)),
           "Period: %s" % label)
    heads = SHORT[:core.ADVANCE_N]
    _header(ws, 4, ["Sl.No", "FPS Code", "FPS Name"] + ["%s allot" % h for h in heads] + ["Total allot"] +
            ["%s adv" % h for h in heads] + ["Total adv"] + ["%s lifted" % h for h in heads] + ["Total lifted"] +
            ["%s bal" % h for h in heads] + ["Total adv bal"])
    r = 4
    sums = None
    for s in stm:
        if not any(s["allot"]):
            continue
        sh = s["shop"]
        a = s["allot"][:core.ADVANCE_N]
        row = [sh["sl_no"], sh["code"], sh["name"]] + a + [core.r3(sum(a))] + s["adv"] + [sum(s["adv"])] \
            + s["adv_lifted"] + [core.r3(sum(s["adv_lifted"]))] + s["adv_balance"] + [core.r3(sum(s["adv_balance"]))]
        ws.append(row)
        r += 1
        sums = [x + (y if isinstance(y, (int, float)) else 0) for x, y in zip(sums or [0] * (len(row) - 3), row[3:])]
    if sums:
        ws.append(["", "", "TOTAL"] + [core.r3(x) for x in sums])
        r += 1
    _style_range(ws, 5, r, 1, 3 + 4 * (core.ADVANCE_N + 1))
    if sums:
        _style_range(ws, r, r, 1, 3 + 4 * (core.ADVANCE_N + 1), TOTAL_FILL, True)
    _finish(ws, [7, 12, 22] + [9] * (4 * (core.ADVANCE_N + 1)), "D5")

    # --- DATA (shop ledger) ---
    ws = wb.create_sheet("DATA")
    _title(ws, "%s - Shop wise ledger" % org, "Period: %s" % label)
    _header(ws, 4, ["Sl.No", "FPS Code", "FPS Name", "Invoice No", "Date", "R.Rice", "B.Rice", "Rice Total"] + SHORT[1:] + ["Total"])
    r = 5
    for s in stm:
        if not (any(s["allot"]) or any(s["lifted"])):
            continue
        sh = s["shop"]
        ws.append([sh["sl_no"], sh["code"], sh["name"], "ALLOT", "", "", s["allot"][0], s["allot"][0]] + s["allot"][1:] +
                  [core.r3(sum(s["allot"]))])
        _style_range(ws, r, r, 1, 8 + NCOM, GROUP_FILL, True)
        r += 1
        for inv in db.invoices(pid, shop_id=sh["id"]):
            ws.append(["", "", "", inv["inv_no"], core.show_date(inv["inv_date"]), inv["raw"], inv["q"][0],
                       core.r3(inv["raw"] + inv["q"][0])] + inv["q"][1:] + [core.r3(inv["raw"] + sum(inv["q"]))])
            _style_range(ws, r, r, 1, 8 + NCOM)
            r += 1
        invs = db.invoices(pid, shop_id=sh["id"])
        raw_t = core.r3(sum(v["raw"] for v in invs))
        b_t = core.r3(sum(v["q"][0] for v in invs))
        ws.append(["", "", "", "LIFTED", "", raw_t, b_t, core.r3(raw_t + b_t)] + s["lifted"][1:] + [core.r3(sum(s["lifted"]))])
        _style_range(ws, r, r, 1, 8 + NCOM, HEAD_FILL, True)
        r += 1
        ws.append(["", "", "", "BALANCE", "", "", s["balance"][0], s["balance"][0]] + s["balance"][1:] + [core.r3(sum(s["balance"]))])
        _style_range(ws, r, r, 1, 8 + NCOM, TOTAL_FILL, True)
        r += 1
    _finish(ws, [7, 12, 22, 12, 12, 9, 9, 11] + [9] * (NCOM - 1) + [11], "F5")

    # --- LORRY (day sheet) ---
    ws = wb.create_sheet("LORRY")
    _title(ws, "%s - Day sheet (lorry loads)" % org, "Period: %s" % label)
    ds = core.day_sheet(db, pid)
    _header(ws, 4, ["Sl.No", "Date", "Shops", "Loads", "R.Rice", "B.Rice", "Rice Total"] + SHORT[1:] + ["Total"])
    r = 4
    for i, d in enumerate(ds["rows"], 1):
        ws.append([i, core.show_date(d["day"]), d["shops"], d["loads"], d["raw_rice"], d["q"][0], d["rice_total"]] +
                  d["q"][1:] + [d["total"]])
        r += 1
    _style_range(ws, 5, r, 1, 8 + NCOM)
    ws.append(["", "TOTAL", ds["total_shops"], ds["total_loads"], ds["total_raw"], ds["total_q"][0],
               ds["total_rice"]] + ds["total_q"][1:] + [ds["total_all"]])
    r += 1
    _style_range(ws, r, r, 1, 8 + NCOM, TOTAL_FILL, True)
    for lab, vals, tot in (("ALLOTMENT", ds["allot"], ds["allot_sum"]), ("LIFTMENT", ds["lift"], ds["lift_sum"]),
                           ("BALANCE", ds["balance"], ds["bal_sum"])):
        rb = [ds["total_raw"], ds["total_q"][0]] if lab == "LIFTMENT" else ["", vals[0]]
        ws.append(["", lab, "", ""] + rb + [vals[0]] + vals[1:] + [tot])
        r += 1
        _style_range(ws, r, r, 1, 8 + NCOM, None, True)
    ws.append(["", "PERCENTAGE", "", "", "", "", ds["pct"][0]] + ds["pct"][1:] + [""])
    r += 1
    _style_range(ws, r, r, 1, 8 + NCOM, None, True)
    _finish(ws, [7, 13, 8, 8, 9, 9, 11] + [9] * (NCOM - 1) + [11], "H5")

    # --- SHOP DATA (balance statement) ---
    ws = wb.create_sheet("SHOP BALANCE")
    _title(ws, "%s - Balance to be lifted (allotment - invoices)" % org, "Period: %s" % label)
    _header(ws, 4, ["Sl.No", "FPS Code", "FPS Name"] + SHORT + ["Net Wt/Nos"])
    r = 4
    for grp, items in core.grouped([s for s in stm if any(s["allot"])]):
        r += 1
        ws.cell(r, 1, grp)
        _style_range(ws, r, r, 1, 4 + NCOM, GROUP_FILL, True)
        for s in items:
            sh = s["shop"]
            ws.append([sh["sl_no"], sh["code"], sh["name"]] + s["balance"] + [core.r3(sum(s["balance"]))])
            r += 1
            _style_range(ws, r, r, 1, 4 + NCOM)
    tb = core.column_totals([s["balance"] for s in stm])
    ws.append(["", "", "TOTAL"] + tb + [core.r3(sum(tb))])
    r += 1
    _style_range(ws, r, r, 1, 4 + NCOM, TOTAL_FILL, True)
    _finish(ws, [7, 12, 22] + [10] * NCOM + [12], "D5")

    # --- PACS (godown) ---
    ws = wb.create_sheet("PACS")
    _title(ws, "Andipatti Godown - stock / dispatch", "Period: %s" % label)
    items = db.godown(pid)
    gs = core.godown_summary(items)
    _header(ws, 4, ["Item", "Qty 1", "Qty 2", "Qty 3", "Qty 4", "Total units", "Bags (50 kg)", "Kgs"])
    r = 4
    for (name, _g), vals, u, bk in zip(GODOWN_ITEMS, items, gs["units"], gs["item_bk"]):
        ws.append([name] + list(vals) + [u] + (list(bk) if bk else ["pkts", ""]))
        r += 1
    _style_range(ws, 5, r, 1, 8)
    ws.append(["SINGLE LINE TOTALS", "", "", "", "", "Total units", "Bags (50 kg)", "Kgs"])
    r += 1
    _style_range(ws, r, r, 1, 8, HEAD_FILL, True)
    for grp, _lab in GODOWN_GROUPS:
        u = gs["group_units"].get(grp, 0.0)
        bg, kg = core.bags_kg(u)
        ws.append([core.GODOWN_GROUP_TEXT[grp], "", "", "", "", u, "pkts" if grp == "oil" else bg, "" if grp == "oil" else kg])
        r += 1
        _style_range(ws, r, r, 1, 8, GROUP_FILL, True)
    ws.append(["TOTAL"] + gs["col_totals"] + [gs["units_total"], gs["weight_bk"][0], gs["weight_bk"][1]])
    r += 1
    _style_range(ws, r, r, 1, 8, TOTAL_FILL, True)
    ws.cell(4, 10, "Overall").font = BOLD
    rr = 5
    for grp, lab in (("rawrice", "R.Rice"), ("rice", "Rice (others)"), ("sugar", "Sugar"), ("wheat", "Wheat"), ("dhal", "Toor Dhall")):
        ws.cell(rr, 10, lab + " bags")
        ws.cell(rr, 11, core.bk_text(gs["group_units"].get(grp, 0)))
        rr += 1
    ws.cell(rr, 10, "TOTAL BAGS").font = BOLD
    ws.cell(rr, 11, core.bk_text(gs["weight_units"])).font = BOLD
    rr += 1
    ws.cell(rr, 10, "Palm Oil packets")
    ws.cell(rr, 11, gs["oil_packets"])
    ws.cell(rr + 1, 10, "1 bag = %d kg" % BAG_KG).font = Font(italic=True)
    _finish(ws, [52, 10, 10, 10, 10, 13, 13, 8, 3, 22, 18], "A5", landscape=True)
    wb.save(path)
    return path
