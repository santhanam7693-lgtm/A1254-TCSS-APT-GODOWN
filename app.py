"""A1254 TCSS - Ration Distribution Manager  (Windows desktop app, Python + Tkinter).

Replaces the Excel day-sheet workbook: allotment, 60 % advance, shop ledger with
invoices, daily lorry sheet, shop balance statement and Andipatti godown stock.
"""
import os
import html
import sqlite3
import sys
import tempfile
import webbrowser
import tkinter as tk
import tkinter.font as tkfont
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

import core
import excel_io
import seed_data
from core import NCOM, SHORT, fnum

APP_TITLE = "A1254 TCSS - Ration Distribution Manager"
FONT = "A1254Font"          # named fonts: resized live by the A- / A+ buttons
BOLD = "A1254Bold"
DEFAULT_SIZE = 12
SCALE = [1.2]               # column width factor (font size / 10)
GRIDS = []                  # every Grid, so they can be resized together
NAVY, BLUE, BG, CARD, LINE = "#1F3A5F", "#2F6FDE", "#EEF2F7", "#FFFFFF", "#D5DCE6"


# ==========================================================================
# Reusable grid (Treeview with in-place cell editing)
# ==========================================================================
class Grid(ttk.Frame):
    def __init__(self, master, columns, widths, height=16, on_edit=None, is_editable=None,
                 on_double=None, on_select=None, anchors=None):
        super().__init__(master)
        self.cols = [c[0] for c in columns]
        self.base_widths = list(widths)
        GRIDS.append(self)
        self.on_edit, self.is_editable = on_edit, is_editable
        self.on_double, self.on_select = on_double, on_select
        self._ed = None
        self.tree = ttk.Treeview(self, columns=self.cols, show="headings", height=height,
                                 selectmode="browse")
        for i, (cid, head) in enumerate(columns):
            self.tree.heading(cid, text=head)
            anchor = (anchors[i] if anchors else ("w" if i < 3 else "e"))
            self.tree.column(cid, width=int(widths[i] * SCALE[0]), minwidth=40, anchor=anchor, stretch=False)
        vs = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        bold = BOLD
        self.tree.tag_configure("total", background="#FFF1C2", font=bold)
        self.tree.tag_configure("group", background="#D9EFE0", font=bold)
        self.tree.tag_configure("head", background="#E1ECF9", font=bold)
        self.tree.tag_configure("odd", background="#F5F8FC")
        self.tree.tag_configure("warn", foreground="#C00000")
        self.tree.bind("<Double-1>", self._dbl)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.on_select and self.on_select(self.selected()))
        self.tree.bind("<MouseWheel>", lambda e: self.close_editor(True))

    def rescale(self):
        for cid, w in zip(self.cols, self.base_widths):
            self.tree.column(cid, width=int(w * SCALE[0]))

    # ---- content -----------------------------------------------------------
    def load(self, rows):
        """rows: list of (iid, values, tags). Updates in place when the rows are unchanged."""
        self.close_editor(False)
        old = list(self.tree.get_children())
        if old == [r[0] for r in rows]:
            for iid, vals, tags in rows:
                self.tree.item(iid, values=vals, tags=tags)
            return
        sel = self.selected()
        self.tree.delete(*old)
        for iid, vals, tags in rows:
            self.tree.insert("", "end", iid=iid, values=vals, tags=tags)
        if sel and self.tree.exists(sel):
            self.tree.selection_set(sel)

    def selected(self):
        s = self.tree.selection()
        return s[0] if s else None

    # ---- editing -----------------------------------------------------------
    def _dbl(self, ev):
        if self.tree.identify_region(ev.x, ev.y) != "cell":
            return
        iid = self.tree.identify_row(ev.y)
        col = int(self.tree.identify_column(ev.x)[1:]) - 1
        if not iid:
            return
        if self.on_edit and self.is_editable and self.is_editable(iid, col):
            self.edit_cell(iid, col)
        elif self.on_double:
            self.on_double(iid)

    def edit_cell(self, iid, col):
        self.close_editor(True)
        self.tree.see(iid)
        self.tree.update_idletasks()
        box = self.tree.bbox(iid, "#%d" % (col + 1))
        if not box:
            return
        x, y, w, h = box
        self.tree.selection_set(iid)
        e = ttk.Entry(self.tree, justify="right")
        e.insert(0, self.tree.set(iid, self.cols[col]))
        e.place(x=x, y=y, width=w, height=h)
        e.focus_set()
        e.select_range(0, "end")
        self._ed = (e, iid, col)
        e.bind("<Return>", lambda ev: self._finish(True, "down"))
        e.bind("<Down>", lambda ev: self._finish(True, "down"))
        e.bind("<Up>", lambda ev: self._finish(True, "up"))
        e.bind("<Tab>", lambda ev: self._finish(True, "right") or "break")
        e.bind("<Escape>", lambda ev: self._finish(False, None))
        e.bind("<FocusOut>", lambda ev: self._finish(True, None))

    def close_editor(self, commit):
        self._finish(commit, None)

    def _finish(self, commit, move):
        if not self._ed:
            return
        e, iid, col = self._ed
        self._ed = None
        text = e.get()
        e.destroy()
        old = self.tree.set(iid, self.cols[col]) if self.tree.exists(iid) else None
        ok = True
        if commit and old is not None and text.strip() != old.strip():
            ok = self.on_edit(iid, col, text)
        if not ok or not move:
            return
        target = iid
        if move == "down":
            target = self.tree.next(iid)
        elif move == "up":
            target = self.tree.prev(iid)
        ncol = col
        if move == "right":
            ncol = col + 1
        if target and self.tree.exists(target) and ncol < len(self.cols) and self.is_editable(target, ncol):
            self.after(10, lambda: self.edit_cell(target, ncol))


# ==========================================================================
# Invoice dialog
# ==========================================================================
class InvoiceDialog(tk.Toplevel):
    def __init__(self, app, shop_id=None, invoice=None, day=None):
        super().__init__(app)
        self.configure(bg=BG)
        self.app, self.db, self.pid = app, app.db, app.pid
        self.invoice = invoice
        self.title("Edit invoice" if invoice else "New invoice (lorry delivery to a shop)")
        self.transient(app)
        self.resizable(False, False)
        self.shops = self.db.shops()
        self.labels = ["%s - %s" % (s["code"], s["name"]) for s in self.shops]
        self.allot = self.db.allotments(self.pid)
        self.lifted = self.db.invoice_totals(self.pid)
        f = ttk.Frame(self, padding=10)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Shop").grid(row=0, column=0, sticky="w")
        self.shop_var = tk.StringVar()
        self.cb = ttk.Combobox(f, textvariable=self.shop_var, values=self.labels, width=44, state="readonly")
        self.cb.grid(row=0, column=1, columnspan=4, sticky="w", padx=4, pady=2)
        ttk.Label(f, text="Date (dd-mm-yyyy)").grid(row=1, column=0, sticky="w")
        self.date_var = tk.StringVar(value=core.show_date(day) if day else
                                     datetime.now().strftime("%d-%m-%Y"))
        ttk.Entry(f, textvariable=self.date_var, width=14).grid(row=1, column=1, sticky="w", padx=4, pady=2)
        ttk.Label(f, text="Invoice no.").grid(row=1, column=2, sticky="e")
        self.no_var = tk.StringVar()
        ttk.Entry(f, textvariable=self.no_var, width=16).grid(row=1, column=3, sticky="w", padx=4)

        box = ttk.LabelFrame(f, text="Quantities (kg / packets)", padding=6)
        box.grid(row=2, column=0, columnspan=5, sticky="ew", pady=8)
        self.vars, self.ents, self.bal_labels = [], [], []
        per_row = 4
        # entry 0 = R.Rice (raw), entry k = commodity k-1 (entry 1 = B.Rice / boiled)
        self.labels_e = ["R.Rice (Raw)", "B.Rice (Boiled)"] + [core.COMMODITIES[i][1] for i in range(1, NCOM)]
        for i in range(NCOM + 1):
            r, c = (i // per_row) * 3, i % per_row
            ttk.Label(box, text=self.labels_e[i]).grid(row=r, column=c, sticky="w", padx=4)
            v = tk.StringVar()
            e = ttk.Entry(box, textvariable=v, width=11, justify="right")
            e.grid(row=r + 1, column=c, padx=4)
            v.trace_add("write", lambda *a: self._update_total())
            bl = ttk.Label(box, text="", foreground="#555555")
            bl.grid(row=r + 2, column=c, sticky="w", padx=4, pady=(0, 4))
            self.vars.append(v)
            self.ents.append(e)
            self.bal_labels.append(bl)
        self.total_lbl = ttk.Label(f, text="Rice total (R+B): 0     Invoice total: 0", font=BOLD)
        self.total_lbl.grid(row=3, column=0, columnspan=2, sticky="w")
        bt = ttk.Frame(f)
        bt.grid(row=3, column=2, columnspan=3, sticky="e")
        ttk.Button(bt, text="Save", style="Accent.TButton", command=self.save).pack(side="left", padx=4)
        ttk.Button(bt, text="Save && add next", command=lambda: self.save(again=True)).pack(side="left", padx=4)
        ttk.Button(bt, text="Cancel", command=self.destroy).pack(side="left")

        if invoice:
            sid = invoice["shop_id"]
            self.no_var.set(invoice["inv_no"])
            self.date_var.set(core.show_date(invoice["inv_date"]))
            self.vars[0].set(fnum(invoice["raw"]) if invoice["raw"] else "")
            for i in range(NCOM):
                self.vars[i + 1].set(fnum(invoice["q"][i]) if invoice["q"][i] else "")
        else:
            sid = shop_id
        if sid is not None:
            for k, s in enumerate(self.shops):
                if s["id"] == sid:
                    self.cb.current(k)
        self.cb.bind("<<ComboboxSelected>>", lambda e: self._update_balance())
        self._update_balance()
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        (self.cb if sid is None else self.ents[0]).focus_set()

    def _shop(self):
        i = self.cb.current()
        return self.shops[i] if i >= 0 else None

    def _before(self, shop):
        """allotment and lifted (excluding this invoice when editing) for the shop."""
        a = self.allot.get(shop["id"], [0.0] * NCOM)
        l = list(self.lifted.get(shop["id"], [0.0] * NCOM))
        if self.invoice and self.invoice["shop_id"] == shop["id"]:
            l = [core.r3(l[i] - self.invoice["q"][i]) for i in range(NCOM)]
            l[0] = core.r3(l[0] - self.invoice["raw"])          # rice lifted counts R.Rice + B.Rice
        return a, l

    def _update_balance(self):
        s = self._shop()
        for k in range(NCOM + 1):
            i = max(k - 1, 0)
            if s and k != 0:
                a, l = self._before(s)
                txt = "bal %s / %s" % (fnum(a[i] - l[i]), fnum(a[i]))
                self.bal_labels[k].config(text=("rice " + txt) if k == 1 else txt)
            else:
                self.bal_labels[k].config(text="")

    def _read(self):
        """-> (raw rice, [15 commodity quantities])."""
        vals = []
        for i, v in enumerate(self.vars):
            try:
                vals.append(core.parse_sum(v.get()))
            except ValueError:
                raise ValueError("%s: enter a number (0 or more)" % self.labels_e[i])
        return vals[0], vals[1:]

    def _update_total(self):
        try:
            raw, q = self._read()
            self.total_lbl.config(text="Rice total (R+B): %s     Invoice total: %s" % (fnum(raw + q[0]), fnum(raw + sum(q))))
        except ValueError:
            self.total_lbl.config(text="Rice total (R+B): ?     Invoice total: ?")

    def save(self, again=False):
        try:
            shop = self._shop()
            if not shop:
                raise ValueError("Choose a shop")
            day = core.parse_date(self.date_var.get())
            if not day:
                raise ValueError("Enter the invoice date")
            raw, q = self._read()
            if not any(q) and not raw:
                raise ValueError("Enter at least one quantity")
        except ValueError as e:
            messagebox.showerror("Check entry", str(e), parent=self)
            return
        a, l = self._before(shop)
        add = [raw + q[0]] + q[1:]
        over = [(core.COMMODITIES[i][1], core.r3(l[i] + add[i] - a[i])) for i in range(NCOM) if l[i] + add[i] > a[i] + 1e-9]
        if over:
            txt = "\n".join("%s: %s more than the allotment" % (n, fnum(x)) for n, x in over)
            if not messagebox.askyesno("More than allotment", txt + "\n\nSave anyway?", parent=self):
                return
        self.db.save_invoice(self.pid, shop["id"], self.no_var.get(), day, q,
                             self.invoice["id"] if self.invoice else None, raw=raw)
        self.app.refresh_all()
        if again and not self.invoice:
            self.lifted = self.db.invoice_totals(self.pid)
            for v in self.vars:
                v.set("")
            self.no_var.set("")
            self._update_balance()
            self.cb.focus_set()
        else:
            self.destroy()


class ShopDialog(tk.Toplevel):
    def __init__(self, app, shop=None):
        super().__init__(app)
        self.configure(bg=BG)
        self.app, self.shop = app, shop
        self.title("Edit shop" if shop else "Add shop")
        self.transient(app)
        self.resizable(False, False)
        f = ttk.Frame(self, padding=10)
        f.pack()
        self.v = {k: tk.StringVar(value=str(shop[k] if shop and shop[k] is not None else ""))
                  for k in ("sl_no", "code", "name", "grp")}
        if not shop:
            self.v["grp"].set("TCSS")
        for r, (k, lab) in enumerate((("sl_no", "Sl. No"), ("code", "FPS code"), ("name", "Shop name"),
                                      ("grp", "Group (TCSS / PACCS name)"))):
            ttk.Label(f, text=lab).grid(row=r, column=0, sticky="w", pady=2)
            ttk.Entry(f, textvariable=self.v[k], width=32).grid(row=r, column=1, padx=6)
        bt = ttk.Frame(f)
        bt.grid(row=4, column=0, columnspan=2, sticky="e", pady=(8, 0))
        ttk.Button(bt, text="Save", style="Accent.TButton", command=self.save).pack(side="left", padx=4)
        ttk.Button(bt, text="Cancel", command=self.destroy).pack(side="left")
        self.grab_set()

    def save(self):
        try:
            sl = self.v["sl_no"].get().strip()
            self.app.db.save_shop(self.v["code"].get(), self.v["name"].get(), self.v["grp"].get(),
                                  int(sl) if sl else None, self.shop["id"] if self.shop else None)
        except (ValueError, sqlite3.IntegrityError) as e:
            messagebox.showerror("Cannot save", "That shop code already exists." if isinstance(e, sqlite3.IntegrityError)
                                 else str(e), parent=self)
            return
        self.app.refresh_all()
        self.destroy()


# ==========================================================================
# Tabs
# ==========================================================================
def grid_to_html(title, subtitle, grid, notes=()):
    """Printable A4-landscape page from a Grid (what you see on screen)."""
    tree = grid.tree
    esc = html.escape
    heads = [tree.heading(c, "text") for c in grid.cols]
    aligns = [tree.column(c, "anchor") for c in grid.cols]
    out = ["<!DOCTYPE html><html><head><meta charset='utf-8'><title>%s</title><style>" % esc(title),
           "@page{size:A4 landscape;margin:10mm}body{font-family:Segoe UI,Arial,sans-serif;font-size:%dpt}" % (9 if len(grid.cols) > 14 else 11),
           "h1{font-size:16pt;margin:0}p{margin:2px 0 8px;color:#333}",
           "table{border-collapse:collapse;width:100%}th,td{border:1px solid #333;padding:4px 6px;white-space:nowrap}",
           "th{background:#DDEBF7}thead{display:table-header-group}tr{page-break-inside:avoid}",
           ".total td{background:#FFF2CC;font-weight:bold}.group td{background:#E2EFDA;font-weight:bold}",
           ".head td{background:#DDEBF7;font-weight:bold}.warn td{color:#C00000}",
           ".r{text-align:right}.l{text-align:left}@media screen{.hint{color:#777}}@media print{.hint{display:none}}",
           "</style></head><body onload='setTimeout(function(){window.print()},300)'>",
           "<h1>%s</h1><p>%s &nbsp;|&nbsp; Printed %s</p>" % (esc(title), esc(subtitle), datetime.now().strftime("%d-%m-%Y %H:%M")),
           "<p class='hint'>The print window opens automatically. Choose your printer (or Save as PDF).</p><table><thead><tr>"]
    out += ["<th>%s</th>" % esc(h) for h in heads]
    out.append("</tr></thead><tbody>")
    for iid in tree.get_children():
        tags = tree.item(iid, "tags")
        cls = next((t for t in ("total", "group", "head", "warn") if t in tags), "")
        cells = tree.item(iid, "values")
        out.append("<tr class='%s'>" % cls)
        for v, al in zip(cells, aligns):
            out.append("<td class='%s'>%s</td>" % ("r" if al == "e" else "l", esc(str(v))))
        out.append("</tr>")
    out.append("</tbody></table>")
    for n in notes:
        out.append("<p>%s</p>" % esc(n))
    out.append("</body></html>")
    return "\n".join(out)


def num_cells(vals):
    return [fnum(v) for v in vals]


class Tab(ttk.Frame):
    print_title = "Report"

    def __init__(self, app):
        super().__init__(app.nb, padding=10)
        self.app = app

    def print_grid(self):
        return self.grid

    def print_heading(self):
        return self.print_title

    def print_notes(self):
        return ()

    @property
    def db(self):
        return self.app.db

    @property
    def pid(self):
        return self.app.pid

    def bar(self):
        b = ttk.Frame(self)
        b.pack(fill="x", pady=(0, 6))
        return b


class AllotmentTab(Tab):
    """TCSS / ALLOMENT sheet: monthly quantities allotted to every shop."""
    print_title = "Allotment"

    def __init__(self, app):
        super().__init__(app)
        b = self.bar()
        ttk.Label(b, text="Search shop:").pack(side="left")
        self.q = tk.StringVar()
        self.q.trace_add("write", lambda *a: self.refresh())
        ttk.Entry(b, textvariable=self.q, width=22).pack(side="left", padx=6)
        ttk.Button(b, text="Import allotment from Excel...", command=self.import_sheet).pack(side="left", padx=8)
        ttk.Label(b, text="Double-click a quantity to edit; Enter moves to the next shop.",
                  foreground="#555555").pack(side="left", padx=8)
        cols = [("sl", "Sl"), ("code", "FPS Code"), ("name", "FPS Name"), ("grp", "Group")] + \
               [("c%d" % i, SHORT[i]) for i in range(NCOM)] + [("tot", "Total")]
        self.grid = Grid(self, cols, [40, 90, 150, 130] + [75] * NCOM + [90], on_edit=self.on_edit,
                         is_editable=lambda iid, c: iid.startswith("s") and 4 <= c < 4 + NCOM, height=22,
                         anchors=["e", "w", "w", "w"] + ["e"] * (NCOM + 1))
        self.grid.pack(fill="both", expand=True)

    def refresh(self):
        allot = self.db.allotments(self.pid)
        flt = self.q.get().strip().lower()
        rows = []
        for n, s in enumerate(self.db.shops()):
            if flt and flt not in (s["code"] + " " + s["name"] + " " + s["grp"]).lower():
                continue
            a = allot.get(s["id"], [0.0] * NCOM)
            rows.append(("s%d" % s["id"], [s["sl_no"] or "", s["code"], s["name"], s["grp"]] +
                         num_cells(a) + [fnum(sum(a))], ("odd",) if n % 2 else ()))
        tot = core.column_totals(list(allot.values()))
        rows.append(("total", ["", "", "TOTAL", ""] + num_cells(tot) + [fnum(sum(tot))], ("total",)))
        self.grid.load(rows)

    def on_edit(self, iid, col, text):
        try:
            v = core.parse_num(text)
        except ValueError:
            messagebox.showerror("Check entry", "Enter a number (0 or more).")
            return False
        self.db.set_allotment(self.pid, int(iid[1:]), col - 4, v)
        self.app.refresh_all()
        return True

    def import_sheet(self):
        path = filedialog.askopenfilename(title="Excel file with an allotment sheet (TCSS format)",
                                          filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, data_only=True)
            name = next((n for n in wb.sheetnames if n.strip().upper() == "TCSS"), wb.sheetnames[0])
            shops, allot, _ = excel_io.read_allotment_sheet(wb[name])
            if not shops:
                raise ValueError("No shop rows found (column B = FPS code).")
            known = {s["code"]: s for s in self.db.shops()}
            new = [s for s in shops if s["code"] not in known]
            if not messagebox.askyesno("Import allotment", "Replace the allotment of %s for %d shops from sheet '%s'?%s" % (
                    self.app.period, len(shops), name, ("\n\n%d new shop(s) will be added." % len(new)) if new else "")):
                return
            for s in new:
                self.db.save_shop(s["code"], s["name"], s["grp"], s["sl_no"])
            known = {s["code"]: s for s in self.db.shops()}
            for code, q in allot.items():
                self.db._set_qrow("allotments", self.pid, known[code]["id"], q)
            self.db.con.commit()
            self.app.refresh_all()
        except Exception as e:      # noqa: BLE001 - show any problem to the user
            messagebox.showerror("Import failed", str(e))


class AdvanceTab(Tab):
    """ADVANCE / ADVANCE DATA sheets."""
    print_title = "Advance"

    VIEWS = [("adv", "Advance quantity (rounded down)"), ("exact", "Exact %"),
             ("lifted", "Advance lifted (edit here)"), ("bal", "Advance balance"), ("allot", "Allotment")]

    def __init__(self, app):
        super().__init__(app)
        b = self.bar()
        ttk.Label(b, text="Advance %:").pack(side="left")
        self.pct = tk.StringVar()
        self.pct_entry = ttk.Entry(b, textvariable=self.pct, width=6)
        self.pct_entry.pack(side="left", padx=4)
        ttk.Button(b, text="Apply", command=self.apply_pct).pack(side="left")
        ttk.Label(b, text="   Show:").pack(side="left")
        self.view = tk.StringVar(value="adv")
        for k, lab in self.VIEWS:
            ttk.Radiobutton(b, text=lab, value=k, variable=self.view, command=self.refresh).pack(side="left", padx=4)
        cols = [("sl", "Sl"), ("code", "FPS Code"), ("name", "FPS Name")] + \
               [("c%d" % i, SHORT[i]) for i in range(core.ADVANCE_N)] + [("tot", "Total")]
        self.grid = Grid(self, cols, [40, 90, 150] + [80] * core.ADVANCE_N + [90], on_edit=self.on_edit,
                         is_editable=lambda iid, c: self.view.get() == "lifted" and iid.startswith("s") and 3 <= c < 3 + core.ADVANCE_N,
                         height=22, anchors=["e", "w", "w"] + ["e"] * (core.ADVANCE_N + 1))
        self.grid.pack(fill="both", expand=True)

    def print_heading(self):
        lab = dict(self.VIEWS)[self.view.get()]
        return "Advance (%s%%) - %s" % (fnum(self.db.advance_pct), lab)

    def apply_pct(self):
        try:
            p = float(self.pct.get())
            if not 0 < p <= 100:
                raise ValueError
        except ValueError:
            messagebox.showerror("Advance %", "Enter a percentage between 1 and 100.")
            return
        self.db.set_meta("advance_pct", p)
        self.app.refresh_all()

    def refresh(self):
        pct = self.db.advance_pct
        try:
            typing = self.focus_get() is self.pct_entry
        except KeyError:            # Tk quirk while a drop-down is open
            typing = False
        if not typing:
            self.pct.set(fnum(pct))
        key = {"adv": "adv", "exact": "adv_exact", "lifted": "adv_lifted", "bal": "adv_balance"}.get(self.view.get())
        rows, sums = [], [0.0] * core.ADVANCE_N
        for n, st in enumerate(core.shop_statement(self.db, self.pid)):
            if not core.has_activity(st):
                continue
            vals = st["allot"][:core.ADVANCE_N] if key is None else st[key]
            sums = [sums[i] + vals[i] for i in range(core.ADVANCE_N)]
            s = st["shop"]
            rows.append(("s%d" % s["id"], [s["sl_no"] or "", s["code"], s["name"]] + num_cells(vals) +
                         [fnum(sum(vals))], ("odd",) if n % 2 else ()))
        rows.append(("total", ["", "", "TOTAL"] + num_cells(sums) + [fnum(sum(sums))], ("total",)))
        self.grid.load(rows)

    def on_edit(self, iid, col, text):
        try:
            v = core.parse_num(text)
        except ValueError:
            messagebox.showerror("Check entry", "Enter a number (0 or more).")
            return False
        self.db.set_adv_lifted(self.pid, int(iid[1:]), col - 3, v)
        self.app.refresh_all()
        return True


class LedgerTab(Tab):
    """DATA sheet: for one shop - allotment, each invoice, balance."""
    print_title = "Shop Ledger"

    def __init__(self, app):
        super().__init__(app)
        pw = ttk.PanedWindow(self, orient="horizontal")
        pw.pack(fill="both", expand=True)
        left = ttk.Frame(pw)
        right = ttk.Frame(pw)
        pw.add(left, weight=0)
        pw.add(right, weight=1)
        self.q = tk.StringVar()
        self.q.trace_add("write", lambda *a: self.refresh_shops())
        ttk.Label(left, text="Search shop:").pack(anchor="w")
        ttk.Entry(left, textvariable=self.q).pack(fill="x", pady=(0, 4))
        self.shops = Grid(left, [("code", "Code"), ("name", "Shop"), ("bal", "Balance")], [85, 140, 70],
                          on_select=lambda iid: self.refresh_ledger(), height=22, anchors=["w", "w", "e"])
        self.shops.pack(fill="both", expand=True)
        b = ttk.Frame(right)
        b.pack(fill="x", pady=(0, 6))
        self.title = ttk.Label(b, text="", font=("Segoe UI", 11, "bold"))
        self.title.pack(side="left")
        ttk.Button(b, text="Delete", command=self.delete).pack(side="right", padx=2)
        ttk.Button(b, text="Edit", command=self.edit).pack(side="right", padx=2)
        ttk.Button(b, text="+ Add invoice", style="Accent.TButton", command=self.add).pack(side="right", padx=2)
        cols = [("date", "Date"), ("no", "Invoice No"), ("x", ""), ("raw", "R.Rice"), ("b", "B.Rice"),
                ("rt", "Rice Total")] + [("c%d" % i, SHORT[i]) for i in range(1, NCOM)] + [("tot", "Total")]
        self.grid = Grid(right, cols, [90, 90, 4, 75, 75, 90] + [75] * (NCOM - 1) + [90],
                         on_double=lambda iid: self.edit(), height=22)
        self.grid.pack(fill="both", expand=True)
        self.statement = {}

    def refresh(self):
        self.statement = {st["shop"]["id"]: st for st in core.shop_statement(self.db, self.pid)}
        self.refresh_shops()

    def refresh_shops(self):
        flt = self.q.get().strip().lower()
        rows = []
        for n, s in enumerate(self.db.shops()):
            st = self.statement.get(s["id"])
            if flt and flt not in (s["code"] + " " + s["name"]).lower():
                continue
            rows.append(("s%d" % s["id"], [s["code"], s["name"], fnum(sum(st["balance"])) if st else ""],
                         ("odd",) if n % 2 else ()))
        self.shops.load(rows)
        if not self.shops.selected() and rows:
            self.shops.tree.selection_set(rows[0][0])
        self.refresh_ledger()

    def print_heading(self):
        return "Shop Ledger - %s" % self.title.cget("text")

    def current_shop(self):
        iid = self.shops.selected()
        return int(iid[1:]) if iid else None

    def refresh_ledger(self):
        sid = self.current_shop()
        if sid is None:
            self.title.config(text="")
            self.grid.load([])
            return
        st = self.statement[sid]
        s = st["shop"]
        self.title.config(text="%s - %s (%s)" % (s["code"], s["name"], s["grp"]))
        # every row keeps Rice Total = R.Rice + B.Rice (allotment and balance are shown under B.Rice)
        rows = [("allot", ["ALLOT", "", "", "", fnum(st["allot"][0]), fnum(st["allot"][0])] + num_cells(st["allot"][1:]) +
                 [fnum(sum(st["allot"]))], ("group",))]
        invs = self.db.invoices(self.pid, shop_id=sid)
        for inv in invs:
            rows.append(("i%d" % inv["id"], [core.show_date(inv["inv_date"]), inv["inv_no"], "", fnum(inv["raw"]),
                                             fnum(inv["q"][0]), fnum(inv["raw"] + inv["q"][0])] + num_cells(inv["q"][1:]) +
                         [fnum(inv["raw"] + sum(inv["q"]))], ()))
        raw_t = core.r3(sum(v["raw"] for v in invs))
        b_t = core.r3(sum(v["q"][0] for v in invs))
        lifted = st["lifted"]
        rows.append(("lifted", ["LIFTED", "", "", fnum(raw_t), fnum(b_t), fnum(raw_t + b_t)] + num_cells(lifted[1:]) +
                     [fnum(sum(lifted))], ("head",)))
        neg = any(v < 0 for v in st["balance"])
        rows.append(("bal", ["BALANCE", "", "", "", fnum(st["balance"][0]), fnum(st["balance"][0])] +
                     num_cells(st["balance"][1:]) + [fnum(sum(st["balance"]))],
                     ("total", "warn") if neg else ("total",)))
        self.grid.load(rows)

    def add(self):
        sid = self.current_shop()
        if sid is None:
            messagebox.showinfo("Add invoice", "Select a shop first.")
            return
        InvoiceDialog(self.app, shop_id=sid)

    def selected_invoice(self):
        iid = self.grid.selected()
        if not iid or not iid.startswith("i"):
            return None
        want = int(iid[1:])
        return next((i for i in self.db.invoices(self.pid) if i["id"] == want), None)

    def edit(self):
        inv = self.selected_invoice()
        if inv is None:
            messagebox.showinfo("Edit invoice", "Click an invoice line first.")
            return
        InvoiceDialog(self.app, invoice=inv)

    def delete(self):
        inv = self.selected_invoice()
        if inv is None:
            messagebox.showinfo("Delete invoice", "Click an invoice line first.")
            return
        if messagebox.askyesno("Delete invoice", "Delete invoice %s dated %s?" % (inv["inv_no"] or "(no number)",
                                                                                   core.show_date(inv["inv_date"]))):
            self.db.delete_invoice(inv["id"])
            self.app.refresh_all()


class DayTab(Tab):
    """LORRY sheet: one line per date, with allotment / liftment / balance / percentage."""
    print_title = "Day Sheet (Lorry)"

    def __init__(self, app):
        super().__init__(app)
        pw = ttk.PanedWindow(self, orient="vertical")
        pw.pack(fill="both", expand=True)
        top, bottom = ttk.Frame(pw), ttk.Frame(pw)
        pw.add(top, weight=3)
        pw.add(bottom, weight=2)
        ttk.Label(top, text="Totals come from the invoices you enter. Rice Total = R.Rice + B.Rice. Double-click Loads to type it in.",
                  foreground="#555555").pack(anchor="w", pady=(0, 4))
        cols = [("sl", "Sl"), ("date", "Date"), ("shops", "Shops"), ("loads", "Loads"), ("raw", "R.Rice"),
                ("b", "B.Rice"), ("rt", "Rice Total")] + \
               [("c%d" % i, SHORT[i]) for i in range(1, NCOM)] + [("tot", "Total")]
        self.grid = Grid(top, cols, [40, 90, 55, 55, 70, 70, 85] + [72] * (NCOM - 1) + [90], height=12,
                         on_edit=self.on_edit,
                         is_editable=lambda iid, c: iid.startswith("d") and c in (3, 4),
                         on_select=lambda iid: self.refresh_invoices(), anchors=["e", "w"] + ["e"] * (NCOM + 5))
        self.grid.pack(fill="both", expand=True)
        b = ttk.Frame(bottom)
        b.pack(fill="x", pady=4)
        self.lbl = ttk.Label(b, text="Invoices on selected date", font=BOLD)
        self.lbl.pack(side="left")
        ttk.Button(b, text="Delete", command=self.delete).pack(side="right", padx=2)
        ttk.Button(b, text="Edit", command=self.edit).pack(side="right", padx=2)
        ttk.Button(b, text="+ Add invoice", style="Accent.TButton", command=self.add).pack(side="right", padx=2)
        cols2 = [("code", "FPS Code"), ("name", "FPS Name"), ("no", "Invoice No"), ("raw", "R.Rice"), ("b", "B.Rice"),
                 ("rt", "Rice Total")] + [("c%d" % i, SHORT[i]) for i in range(1, NCOM)] + [("tot", "Total")]
        self.inv = Grid(bottom, cols2, [90, 150, 90, 70, 70, 85] + [72] * (NCOM - 1) + [90], height=6,
                        on_double=lambda iid: self.edit(), anchors=["w", "w", "w"] + ["e"] * (NCOM + 3))
        self.inv.pack(fill="both", expand=True)
        self.ds = None

    def refresh(self):
        ds = self.ds = core.day_sheet(self.db, self.pid)
        rows = []
        for n, d in enumerate(ds["rows"], 1):
            rows.append(("d" + d["day"], [n, core.show_date(d["day"]) or "(no date)", d["shops"], fnum(d["loads"]),
                                          fnum(d["raw_rice"]), fnum(d["q"][0]), fnum(d["rice_total"])] +
                         num_cells(d["q"][1:]) + [fnum(d["total"])], ("odd",) if n % 2 == 0 else ()))
        rows.append(("total", ["", "TOTAL", ds["total_shops"], fnum(ds["total_loads"]), fnum(ds["total_raw"]),
                               fnum(ds["total_q"][0]), fnum(ds["total_rice"])] + num_cells(ds["total_q"][1:]) +
                     [fnum(ds["total_all"])], ("total",)))
        for key, lab, tot in (("allot", "ALLOTMENT", ds["allot_sum"]), ("lift", "LIFTMENT", ds["lift_sum"]),
                              ("balance", "BALANCE", ds["bal_sum"])):
            v = ds[key]
            if key == "lift":       # R.Rice + B.Rice = Rice Total
                rb = [fnum(ds["total_raw"]), fnum(ds["total_q"][0])]
            else:                   # allotment / balance are not split: shown under B.Rice
                rb = ["", fnum(v[0])]
            rows.append((key if key != "balance" else "bal", ["", lab, "", ""] + rb + [fnum(v[0])] + num_cells(v[1:]) +
                         [fnum(tot)], ("head",)))
        p = ["%s%%" % fnum(round(x, 2)) for x in ds["pct"]]
        rows.append(("pct", ["", "PERCENTAGE", "", "", "", "", p[0]] + p[1:] + [""], ("head",)))
        self.grid.load(rows)
        self.refresh_invoices()

    def selected_day(self):
        iid = self.grid.selected()
        return iid[1:] if iid and iid.startswith("d") else None

    def refresh_invoices(self):
        day = self.selected_day()
        if day is None:
            self.lbl.config(text="Select a date above to see its invoices")
            self.inv.load([])
            return
        names = {s["id"]: s for s in self.db.shops()}
        self.lbl.config(text="Invoices on %s" % (core.show_date(day) or "(no date)"))
        rows = []
        for i in self.db.invoices(self.pid, day=day):
            s = names[i["shop_id"]]
            rows.append(("i%d" % i["id"], [s["code"], s["name"], i["inv_no"], fnum(i["raw"]), fnum(i["q"][0]),
                                           fnum(i["raw"] + i["q"][0])] + num_cells(i["q"][1:]) +
                         [fnum(i["raw"] + sum(i["q"]))], ()))
        self.inv.load(rows)

    def on_edit(self, iid, col, text):
        try:
            v = core.parse_num(text)
        except ValueError:
            messagebox.showerror("Check entry", "Enter a number (0 or more).")
            return False
        day = iid[1:]
        if col == 3:
            self.db.set_lorry(self.pid, day, loads=v)
        else:       # R.Rice is the sum of the invoices; a typed total adds the difference as an extra
            inv_raw = sum(i["raw"] for i in self.db.invoices(self.pid, day=day))
            self.db.set_lorry(self.pid, day, raw_rice=max(0.0, core.r3(v - inv_raw)))
        self.app.refresh_all()
        return True

    def add(self):
        InvoiceDialog(self.app, day=self.selected_day())

    def selected_invoice(self):
        iid = self.inv.selected()
        if not iid:
            return None
        want = int(iid[1:])
        return next((i for i in self.db.invoices(self.pid) if i["id"] == want), None)

    def edit(self):
        inv = self.selected_invoice()
        if inv is None:
            messagebox.showinfo("Edit invoice", "Click an invoice line first.")
            return
        InvoiceDialog(self.app, invoice=inv)

    def delete(self):
        inv = self.selected_invoice()
        if inv is None:
            messagebox.showinfo("Delete invoice", "Click an invoice line first.")
            return
        if messagebox.askyesno("Delete invoice", "Delete this invoice (%s)?" % (inv["inv_no"] or "no number")):
            self.db.delete_invoice(inv["id"])
            self.app.refresh_all()


class BalanceTab(Tab):
    """shop data / ALLOMENT sheets: what each shop still has to lift."""
    def print_heading(self):
        return "Shop Balance - %s" % {"balance": "balance to lift", "lifted": "lifted so far",
                                      "allot": "allotment"}[self.view.get()]

    print_title = "Shop Balance"

    def __init__(self, app):
        super().__init__(app)
        b = self.bar()
        ttk.Label(b, text="Show:").pack(side="left")
        self.view = tk.StringVar(value="balance")
        for k, lab in (("balance", "Balance to lift"), ("lifted", "Lifted so far"), ("allot", "Allotment")):
            ttk.Radiobutton(b, text=lab, value=k, variable=self.view, command=self.refresh).pack(side="left", padx=6)
        ttk.Button(b, text="Copy selected shop", style="Accent.TButton", command=self.copy_shop).pack(side="left", padx=(24, 6))
        ttk.Label(b, text="then open Godown > Paste", foreground="#555555").pack(side="left")
        cols = [("sl", "Sl"), ("code", "FPS Code"), ("name", "FPS Name")] + \
               [("c%d" % i, SHORT[i]) for i in range(NCOM)] + [("tot", "Net Wt/Nos")]
        self.grid = Grid(self, cols, [40, 90, 150] + [75] * NCOM + [95], height=22,
                         anchors=["e", "w", "w"] + ["e"] * (NCOM + 1))
        self.grid.pack(fill="both", expand=True)

    def refresh(self):
        key = self.view.get()
        rows, tot = [], [0.0] * NCOM
        stms = [st for st in core.shop_statement(self.db, self.pid) if any(st["allot"]) or any(st["lifted"])]
        for grp, items in core.grouped(stms):
            rows.append(("g" + grp, ["", "", grp] + [""] * (NCOM + 1), ("group",)))
            for st in items:
                s, v = st["shop"], st[key]
                tot = [tot[i] + v[i] for i in range(NCOM)]
                rows.append(("s%d" % s["id"], [s["sl_no"] or "", s["code"], s["name"]] + num_cells(v) + [fnum(sum(v))],
                             ("warn",) if any(x < 0 for x in v) else ()))
        rows.append(("total", ["", "", "TOTAL"] + num_cells(tot) + [fnum(sum(tot))], ("total",)))
        self.grid.load(rows)


def _copy_shop_balance(self_tab):
    iid = self_tab.grid.selected()
    if not iid or not iid.startswith("s"):
        messagebox.showinfo("Copy shop", "Click a shop row first.")
        return
    sid = int(iid[1:])
    st = next(s for s in core.shop_statement(self_tab.db, self_tab.pid) if s["shop"]["id"] == sid)
    shop = st["shop"]
    self_tab.app.copied = {"code": shop["code"], "name": shop["name"], "vals": list(st["balance"])}
    text = "\t".join(fnum(v) for v in st["balance"])      # one row, usable in Excel too
    self_tab.clipboard_clear()
    self_tab.clipboard_append(text)
    self_tab.app.status.set("Copied balance of %s - %s. Open the Godown tab and press Paste." % (shop["code"], shop["name"]))


BalanceTab.copy_shop = _copy_shop_balance


class GodownTab(Tab):
    """PACS sheet: Andipatti godown stock and bag counts."""
    print_title = "Andipatti Godown (PACS)"

    # Overall list: rice .. toor dhall bags, their total, then palm oil packets last
    LAYOUT = [("rawrice", "R.Rice bags"), ("rice", "Rice bags (others)"), ("sugar", "Sugar bags"), ("wheat", "Wheat bags"),
              ("dhal", "Toor Dhall bags"), ("total", "TOTAL BAGS"), ("oil", "Palm Oil packets")]

    def __init__(self, app):
        super().__init__(app)
        ttk.Label(self, text="Andipatti Godown - enter up to 4 values per line in Qty 1-4 (two or four shops / lots); their sum shows in Total units. You can also type 2000+1500 in one cell. Bags and Kgs split the units: 510 = 10 bags + 10 kg (1 bag = %d kg)." % core.BAG_KG,
                  foreground="#555555").pack(anchor="w", pady=(0, 6))
        tb = ttk.Frame(self)
        tb.pack(fill="x", pady=(0, 6))
        ttk.Label(tb, text="Paste a copied shop balance into").pack(side="left")
        self.col_var = tk.StringVar(value="Qty 1")
        ttk.Combobox(tb, textvariable=self.col_var, values=["Qty %d" % i for i in range(1, core.GODOWN_COLS + 1)],
                     state="readonly", width=7).pack(side="left", padx=6)
        self.add_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(tb, text="add to existing", variable=self.add_var).pack(side="left", padx=6)
        ttk.Button(tb, text="Paste shop (columns -> rows)", style="Accent.TButton", command=self.paste_shop).pack(side="left", padx=6)
        ttk.Button(tb, text="Clear this Qty column", command=self.clear_col).pack(side="left", padx=6)
        self.src_lbl = ttk.Label(tb, text="", foreground="#555555")
        self.src_lbl.pack(side="left", padx=10)
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)
        cols = [("item", "Item")] + [("q%d" % i, "Qty %d" % i) for i in range(1, core.GODOWN_COLS + 1)] + \
               [("tot", "Total units"), ("bags", "Bags (50 kg)"), ("kgs", "Kgs")]
        self.grid = Grid(body, cols, [330] + [75] * core.GODOWN_COLS + [100, 100, 70], height=18, on_edit=self.on_edit,
                         is_editable=lambda iid, c: iid[1:].isdigit() and iid[0] == "g" and 1 <= c <= core.GODOWN_COLS,
                         anchors=["w"] + ["e"] * (core.GODOWN_COLS + 3))
        self.grid.pack(side="left", fill="both", expand=True)
        box = ttk.LabelFrame(body, text="Overall (1 bag = %d kg)" % core.BAG_KG, padding=10)
        box.pack(side="left", fill="y", padx=(12, 0))
        self.out = {}
        for r, (g, lab) in enumerate(self.LAYOUT):
            ttk.Label(box, text=lab, font=BOLD if g == "total" else FONT).grid(row=r, column=0, sticky="w", pady=3)
            v = ttk.Label(box, text="0", font=BOLD if g == "total" else FONT)
            v.grid(row=r, column=1, sticky="e", padx=(24, 0))
            self.out[g] = v

    def refresh(self):
        items = self.db.godown(self.pid)
        gs = core.godown_summary(items)
        rows = []
        pad = [""] * core.GODOWN_COLS
        for i, ((name, _g), vals, u) in enumerate(zip(core.GODOWN_ITEMS, items, gs["units"])):
            bk = gs["item_bk"][i]
            rows.append(("g%d" % i, [name] + [fnum(v) for v in vals] + [fnum(u), fnum(bk[0]) if bk else "pkts",
                                                                           fnum(bk[1]) if bk else ""],
                         ("odd",) if i % 2 else ()))
        rows.append(("ghead", ["SINGLE LINE TOTALS (items added together)"] + pad + ["Total units", "Bags (50 kg)", "Kgs"], ("head",)))
        for grp, _lab in core.GODOWN_GROUPS:
            u = gs["group_units"].get(grp, 0.0)
            b, k = core.bags_kg(u)
            rows.append(("gr_" + grp, [core.GODOWN_GROUP_TEXT[grp]] + pad + [fnum(u),
                                       "pkts" if grp == "oil" else fnum(b), "" if grp == "oil" else fnum(k)], ("group",)))
        wb = gs["weight_bk"]
        rows.append(("total", ["TOTAL"] + [fnum(v) for v in gs["col_totals"]] +
                     [fnum(gs["units_total"]), fnum(wb[0]), fnum(wb[1])], ("total",)))
        self.grid.load(rows)
        for g, _l in core.GODOWN_GROUPS:
            self.out[g].config(text=("%s pkts" % fnum(gs["bags"][g])) if g == "oil" else core.bk_text(gs["group_units"].get(g, 0)))
        self.out["total"].config(text=core.bk_text(gs["weight_units"]))
        names = ["Qty %d: %s" % (c + 1, self.db.get_meta("gd_label_%s_%d" % (self.pid, c), ""))
                 for c in range(core.GODOWN_COLS) if self.db.get_meta("gd_label_%s_%d" % (self.pid, c), "")]
        self.src_lbl.config(text="   |   ".join(names))

    def _col(self):
        return int(self.col_var.get().split()[1]) - 1

    def paste_shop(self):
        """Shop balance row (15 columns) -> godown column (16 lines)."""
        src = getattr(self.app, "copied", None)
        label = None
        if src:
            lines, label = core.shop_to_godown_rows(src["vals"]), "%s - %s" % (src["code"], src["name"])
        else:
            try:
                lines = core.parse_clipboard_values(self.clipboard_get())
            except (tk.TclError, ValueError) as e:
                messagebox.showinfo("Paste shop", "Copy a shop first (Shop Balance tab > Copy selected shop).\n\n%s" % e)
                return
            label = "pasted"
        col = self._col()
        cur = self.db.godown(self.pid)
        if not self.add_var.get() and any(r[col] for r in cur):
            if not messagebox.askyesno("Paste shop", "Qty %d already has values. Replace them?" % (col + 1)):
                return
        for i, v in enumerate(lines):
            val = core.r3(cur[i][col] + v) if self.add_var.get() else v
            self.db.set_godown(self.pid, i, col, val)
        old = self.db.get_meta("gd_label_%s_%d" % (self.pid, col), "")
        self.db.set_meta("gd_label_%s_%d" % (self.pid, col),
                         (old + " + " if old and self.add_var.get() else "") + label)
        self.refresh()

    def clear_col(self):
        col = self._col()
        for i in range(len(core.GODOWN_ITEMS)):
            self.db.set_godown(self.pid, i, col, 0)
        self.db.set_meta("gd_label_%s_%d" % (self.pid, col), "")
        self.refresh()

    def print_notes(self):
        return ["Overall (bags of %d kg): " % core.BAG_KG + ",  ".join(
            "%s %s" % (lab, self.out[g].cget("text")) for g, lab in self.LAYOUT)]

    def on_edit(self, iid, col, text):
        try:
            v = core.parse_sum(text)
        except ValueError:
            messagebox.showerror("Check entry", "Enter a number (0 or more).")
            return False
        self.db.set_godown(self.pid, int(iid[1:]), col - 1, v)
        self.refresh()
        return True


class ShopsTab(Tab):
    print_title = "Shop List"

    def __init__(self, app):
        super().__init__(app)
        b = self.bar()
        ttk.Button(b, text="+ Add shop", style="Accent.TButton", command=lambda: ShopDialog(app)).pack(side="left")
        ttk.Button(b, text="Edit", command=self.edit).pack(side="left", padx=6)
        ttk.Button(b, text="Delete", command=self.delete).pack(side="left")
        ttk.Label(b, text="Shops are shared by all months. Names are in English.", foreground="#555555").pack(side="left", padx=12)
        self.grid = Grid(self, [("sl", "Sl"), ("code", "FPS Code"), ("name", "FPS Name"), ("grp", "Group")],
                         [50, 110, 220, 200], height=22, on_double=lambda iid: self.edit(),
                         anchors=["e", "w", "w", "w"])
        self.grid.pack(fill="both", expand=True)

    def refresh(self):
        self.grid.load([("s%d" % s["id"], [s["sl_no"] or "", s["code"], s["name"], s["grp"]], ("odd",) if n % 2 else ())
                        for n, s in enumerate(self.db.shops())])

    def _shop(self):
        iid = self.grid.selected()
        return next((s for s in self.db.shops() if "s%d" % s["id"] == iid), None)

    def edit(self):
        s = self._shop()
        if s:
            ShopDialog(self.app, s)

    def delete(self):
        s = self._shop()
        if not s:
            return
        if messagebox.askyesno("Delete shop", "Delete %s - %s?" % (s["code"], s["name"])):
            try:
                self.db.delete_shop(s["id"])
            except ValueError as e:
                messagebox.showerror("Cannot delete", str(e))
                return
            self.app.refresh_all()


# ==========================================================================
# Main window
# ==========================================================================
class App(tk.Tk):
    def __init__(self, db_path=None):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1280x720")
        self.minsize(960, 520)
        self.db = core.Database(db_path)
        try:
            self.font_size = max(9, min(22, int(self.db.get_meta("font_size", DEFAULT_SIZE))))
        except ValueError:
            self.font_size = DEFAULT_SIZE
        SCALE[0] = self.font_size / 10.0
        GRIDS.clear()
        self._fonts = [tkfont.Font(name=FONT, family="Segoe UI", size=self.font_size),      # keep references alive
                       tkfont.Font(name=BOLD, family="Segoe UI", size=self.font_size, weight="bold")]
        if not self.db.periods():
            self.db.load_package(seed_data.PACKAGE, seed_data.PERIOD)
            self.db.set_meta("org_name", "A1254 TCSS")
            self.db.set_meta("last_period", seed_data.PERIOD)
        self._style()
        self._menu()

        top = tk.Frame(self, bg=NAVY, padx=14, pady=10)
        top.pack(fill="x")
        tk.Label(top, text=self.db.get_meta("org_name", "A1254 TCSS"), bg=NAVY, fg="white",
                 font=("Segoe UI", 15, "bold")).pack(side="left")
        tk.Label(top, text="Ration Distribution Manager", bg=NAVY, fg="#A9BEDD",
                 font=("Segoe UI", 10)).pack(side="left", padx=(10, 0), pady=(5, 0))
        tk.Label(top, text="Month", bg=NAVY, fg="white", font=BOLD).pack(side="left", padx=(30, 6))
        self.period_var = tk.StringVar()
        self.cb = ttk.Combobox(top, textvariable=self.period_var, state="readonly", width=12)
        self.cb.pack(side="left")
        self.cb.bind("<<ComboboxSelected>>", lambda e: self._period_changed())
        ttk.Button(top, text="+ New month", style="Header.TButton", command=self.new_period).pack(side="left", padx=8)
        ttk.Button(top, text="Print", style="Accent.TButton", command=self.print_current).pack(side="right")
        ttk.Button(top, text="A+", style="Header.TButton", width=3, command=lambda: self.zoom(1)).pack(side="right", padx=(0, 8))
        ttk.Button(top, text="A-", style="Header.TButton", width=3, command=lambda: self.zoom(-1)).pack(side="right", padx=(0, 2))
        ttk.Button(top, text="Export to Excel", style="Header.TButton", command=self.export_excel).pack(side="right", padx=8)
        ttk.Button(top, text="Import Excel", style="Header.TButton", command=self.import_excel).pack(side="right")

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=12, pady=(8, 4))
        self.tabs = []
        for cls, label in ((AllotmentTab, "Allotment"), (AdvanceTab, "Advance"), (LedgerTab, "Shop Ledger"),
                           (DayTab, "Day Sheet"), (BalanceTab, "Shop Balance"), (GodownTab, "Godown (PACS)"),
                           (ShopsTab, "Shops")):
            t = cls(self)
            self.nb.add(t, text="  %s  " % label)
            self.tabs.append(t)
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.refresh_all())
        self.status = tk.StringVar(value="Data file: %s" % self.db.path)
        ttk.Label(self, textvariable=self.status, foreground="#6B7A90", padding=(14, 4)).pack(fill="x")
        self.period = ""
        self.pid = None
        self._load_periods(self.db.get_meta("last_period"))
        self.bind("<Control-p>", lambda e: self.print_current())
        for k in ("<Control-plus>", "<Control-equal>", "<Control-KP_Add>"):
            self.bind(k, lambda e: self.zoom(1))
        for k in ("<Control-minus>", "<Control-KP_Subtract>"):
            self.bind(k, lambda e: self.zoom(-1))
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    # ---- setup ----------------------------------------------------------------
    def _style(self):
        st = ttk.Style(self)
        st.theme_use("clam" if "clam" in st.theme_names() else st.theme_use())
        self.configure(bg=BG)
        self.option_add("*Font", FONT)
        st.configure(".", background=BG, foreground="#1B2433", font=FONT, bordercolor=LINE, focuscolor=BG)
        st.configure("TFrame", background=BG)
        st.configure("TLabel", background=BG)
        st.configure("TLabelframe", background=BG, bordercolor=LINE)
        st.configure("TLabelframe.Label", background=BG, font=BOLD)
        st.configure("TRadiobutton", background=BG)
        st.map("TRadiobutton", background=[("active", BG)])
        st.configure("TEntry", fieldbackground=CARD, padding=4)
        st.configure("TCombobox", fieldbackground=CARD, padding=4)
        st.configure("TButton", background=CARD, padding=(12, 5), borderwidth=1, relief="flat")
        st.map("TButton", background=[("active", "#E4ECF8"), ("pressed", "#D3E0F4")])
        st.configure("Accent.TButton", background=BLUE, foreground="white", font=BOLD)
        st.map("Accent.TButton", background=[("active", "#2559B5"), ("pressed", "#1E4A99")])
        st.configure("Header.TButton", background="#2D4D7C", foreground="white", bordercolor="#2D4D7C")
        st.map("Header.TButton", background=[("active", "#3C629C"), ("pressed", "#27456F")])
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 4, 0, 0))
        st.configure("TNotebook.Tab", padding=(14, 7), background="#DCE4EF", foreground="#40526B", borderwidth=0)
        st.map("TNotebook.Tab", background=[("selected", CARD)], foreground=[("selected", BLUE)],
               font=[("selected", BOLD)])
        st.configure("Treeview", rowheight=int(self.font_size * 2.7), font=FONT, background=CARD, fieldbackground=CARD,
                     bordercolor=LINE, borderwidth=1)
        st.map("Treeview", background=[("selected", BLUE)], foreground=[("selected", "white")])
        st.configure("Treeview.Heading", font=BOLD, background="#E6EDF7", foreground=NAVY, padding=(4, 6),
                     relief="flat", bordercolor=LINE)
        st.map("Treeview.Heading", background=[("active", "#D6E2F3")])
        st.configure("TScrollbar", background="#C5D0E0", troughcolor=BG, bordercolor=BG, arrowcolor=NAVY)
        st.configure("TPanedwindow", background=BG)

    def _menu(self):
        m = tk.Menu(self)
        f = tk.Menu(m, tearoff=0)
        f.add_command(label="Import Excel day sheet...", command=self.import_excel)
        f.add_command(label="Export to Excel...", command=self.export_excel)
        f.add_command(label="Print current tab...    Ctrl+P", command=self.print_current)
        f.add_separator()
        f.add_command(label="Back up data file...", command=self.backup)
        f.add_command(label="Open data folder", command=self.open_folder)
        f.add_separator()
        f.add_command(label="Exit", command=self.destroy)
        m.add_cascade(label="File", menu=f)
        p = tk.Menu(m, tearoff=0)
        p.add_command(label="New month...", command=self.new_period)
        p.add_command(label="Delete this month...", command=self.delete_period)
        m.add_cascade(label="Month", menu=p)
        h = tk.Menu(m, tearoff=0)
        h.add_command(label="How it works", command=self.about)
        m.add_cascade(label="Help", menu=h)
        self.config(menu=m)

    # ---- periods ----------------------------------------------------------------
    def _load_periods(self, want=None):
        ps = self.db.periods()
        self.cb["values"] = [l for _i, l in ps]
        labels = [l for _i, l in ps]
        self.period_var.set(want if want in labels else labels[-1])
        self._period_changed()

    def _period_changed(self):
        self.period = self.period_var.get()
        self.pid = self.db.period_id(self.period, create=False)
        self.db.set_meta("last_period", self.period)
        self.refresh_all()

    def new_period(self):
        label = simpledialog.askstring("New month", "Month name (for example FEB 2027):", parent=self)
        if not label or not label.strip():
            return
        label = label.strip().upper()
        if self.db.period_id(label, create=False):
            messagebox.showinfo("New month", "%s already exists." % label)
            self._load_periods(label)
            return
        new = self.db.period_id(label)
        if messagebox.askyesno("New month", "Copy the allotment of %s as a starting point?\n"
                                            "(You can then change the quantities.)" % self.period):
            self.db.copy_allotment(self.pid, new)
        self._load_periods(label)

    def delete_period(self):
        if len(self.db.periods()) < 2:
            messagebox.showinfo("Delete month", "You cannot delete the only month.")
            return
        if messagebox.askyesno("Delete month", "Delete ALL data for %s (allotment, invoices, advance, godown)?\n\n"
                                               "This cannot be undone. Make a backup first if unsure." % self.period,
                               icon="warning"):
            self.db.delete_period(self.pid)
            self._load_periods()

    # ---- excel ----------------------------------------------------------------------
    def import_excel(self):
        path = filedialog.askopenfilename(title="Open the Excel day sheet",
                                          filetypes=[("Excel", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if not path:
            return
        try:
            pkg = excel_io.read_workbook(path)
        except Exception as e:      # noqa: BLE001
            messagebox.showerror("Import failed", str(e))
            return
        label = simpledialog.askstring("Month", "Which month is this file for?",
                                       initialvalue=excel_io.guess_period_label(path) or self.period, parent=self)
        if not label or not label.strip():
            return
        label = label.strip().upper()
        existing = self.db.period_id(label, create=False)
        msg = "%d shops, %d invoices will be loaded into %s." % (len(pkg["shops"]), len(pkg["invoices"]), label)
        if existing:
            msg += "\n\nEverything already saved for %s will be REPLACED." % label
        if not messagebox.askyesno("Import Excel day sheet", msg + "\n\nContinue?", icon="warning" if existing else "question"):
            return
        self.db.load_package(pkg, label)
        self._load_periods(label)
        messagebox.showinfo("Import finished", "Loaded %s." % label)

    def export_excel(self):
        default = "A1254_%s_DAY_SHEET.xlsx" % self.period.replace(" ", "_")
        path = filedialog.asksaveasfilename(title="Save Excel file", defaultextension=".xlsx", initialfile=default,
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            excel_io.export_workbook(self.db, self.pid, self.period, path)
        except Exception as e:      # noqa: BLE001
            messagebox.showerror("Export failed", str(e))
            return
        if messagebox.askyesno("Export finished", "Saved:\n%s\n\nOpen it now?" % path):
            self._open(path)

    def zoom(self, step):
        """Make all text and tables bigger / smaller (A+ / A-, Ctrl +/-). Remembered for next time."""
        size = max(9, min(22, self.font_size + step))
        if size == self.font_size:
            return
        self.font_size = size
        SCALE[0] = size / 10.0
        for f in self._fonts:
            f.configure(size=size)
        ttk.Style(self).configure("Treeview", rowheight=int(size * 2.7))
        for g in GRIDS:
            try:
                g.rescale()
            except tk.TclError:
                pass
        self.db.set_meta("font_size", size)
        self.status.set("Text size %d  (A+ / A- or Ctrl + / Ctrl -)" % size)

    # ---- printing ---------------------------------------------------------------------
    def print_current(self):
        """Opens a print-ready page of the current tab in the browser and starts the print dialog."""
        tab = self.tabs[self.nb.index(self.nb.select())]
        for t in self.tabs:
            if isinstance(t, (DayTab, LedgerTab)):
                pass
        page = grid_to_html("%s - %s" % (self.db.get_meta("org_name", "A1254 TCSS"), tab.print_heading()),
                            "Month: %s" % self.period, tab.print_grid(), tab.print_notes())
        path = os.path.join(tempfile.gettempdir(), "a1254_print_%s.html" % datetime.now().strftime("%H%M%S"))
        with open(path, "w", encoding="utf-8") as f:
            f.write(page)
        self.print_path = path
        webbrowser.open("file:///" + path.replace("\\", "/").lstrip("/"))
        self.status.set("Print page opened: %s" % path)

    # ---- files ----------------------------------------------------------------------
    @staticmethod
    def _open(path):
        try:
            if hasattr(os, "startfile"):
                os.startfile(path)      # Windows
            else:
                import subprocess
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])
        except Exception as e:      # noqa: BLE001
            messagebox.showinfo("Open", "Could not open it automatically (%s)." % e)

    def open_folder(self):
        self._open(os.path.dirname(self.db.path))

    def backup(self):
        default = "a1254_backup_%s.db" % datetime.now().strftime("%Y%m%d_%H%M")
        path = filedialog.asksaveasfilename(title="Back up data file", defaultextension=".db", initialfile=default,
                                            filetypes=[("Database", "*.db")])
        if not path:
            return
        dst = sqlite3.connect(path)
        with dst:
            self.db.con.backup(dst)
        dst.close()
        messagebox.showinfo("Backup", "Backup saved:\n%s" % path)

    def about(self):
        messagebox.showinfo("How it works", (
            "Same logic as the Excel day sheet:\n\n"
            "Allotment - monthly quantity for every shop (TCSS sheet).\n"
            "Advance - %s%% of allotment, rounded down (Excel INT), then the advance lifted you enter.\n"
            "Shop Ledger - allotment minus each invoice = balance (DATA sheet).\n"
            "Day Sheet - totals per date from the invoices, plus allotment / liftment / balance / %% (LORRY sheet).\n"
            "Shop Balance - what each shop still has to lift.\n"
            "Godown - Andipatti stock and bag counts (PACS sheet).\n\n"
            "Enter each lorry delivery as an invoice. Everything else is calculated.\n"
            "Use Export to Excel to get the sheets back as a workbook.") % fnum(self.db.advance_pct))

    # ---- refresh ----------------------------------------------------------------------
    def refresh_all(self):
        if self.pid is None:
            return
        current = self.nb.select()
        for t in self.tabs:
            if str(t) == str(current) or True:
                t.refresh()
        self.status.set("Month: %s    |    Data file: %s" % (self.period, self.db.path))


def main():
    db_path = None
    if "--db" in sys.argv:
        db_path = sys.argv[sys.argv.index("--db") + 1]
    App(db_path).mainloop()


if __name__ == "__main__":
    main()
