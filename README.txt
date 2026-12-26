A1254 TCSS - Ration Distribution Manager  (Windows desktop app)
===============================================================

This replaces the Excel file "JAN_2027_DAY_SHEET.xlsx". It is already loaded with the
data from that file (45 shops, JAN 2027 allotment, the 7 invoices of 18-19 Dec,
advance lifted, lorry loads, godown stock).

HOW TO START  (full steps for the .exe: HOW_TO_MAKE_EXE.txt)
  Option A - quick:   double-click run_app.bat   (needs Python 3.9+ from python.org)
  Option B - program: double-click build_exe.bat, wait 1-2 minutes, then use
                      dist\A1254_TCSS_Manager.exe  (copy it anywhere, no Python needed after that)

WHERE IS MY DATA?
  Documents\A1254_TCSS_Data\a1254_tcss.db   (File > Open data folder)
  Use File > Back up data file... regularly.

DAILY USE
  1. Shop Ledger or Day Sheet tab > "+ Add invoice": pick the shop, date, invoice number and
     the quantities delivered. The app warns if a shop would go above its allotment.
  2. Each invoice has R.Rice (raw) and B.Rice (boiled); Rice Total = R.Rice + B.Rice and it is counted
     against the shop's rice allotment. Day Sheet fills itself (shops, totals, liftment, balance, percentage). Type the number of
     Loads (lorries) by double-clicking the Loads cell.
  3. Shop Balance > click a shop > "Copy selected shop"; then Godown > choose Qty 1-4 > "Paste shop".
     The shop's columns become rows in that Qty column (you can paste several shops, one per Qty column).
     Shop Balance shows what each shop still has to lift.
  4. Print... (or Ctrl+P) prints the tab you are on - choose the printer or Save as PDF.
  5. Export to Excel gives you the sheets (TCSS, ADVANCE, DATA, LORRY, SHOP BALANCE, PACS).

TEXT SIZE
  A+ / A- buttons (or Ctrl + / Ctrl -) make all tables bigger or smaller; the size is remembered.
  Printed pages and Excel exports also use larger text with darker cell lines.

NEW MONTH
  "New month..." > type FEB 2027 > the previous allotment can be copied, then edit quantities
  (or "Import allotment from Excel..." with a file that has a TCSS-format sheet).

SAME LOGIC AS THE WORKBOOK
  Advance      = allotment x 60 %, rounded down (Excel INT). Percentage can be changed.
  Ledger       = allotment - invoices = balance, per commodity.
  Day sheet    = totals of invoices by date; liftment / balance / % against total allotment.
  Godown       = quantity + extra; bags = units / 50. Overall list: Rice, Sugar, Wheat, Toor Dhall bags, TOTAL BAGS,
               then Palm Oil packets last (packets are not added into the bag total).

SMALL DIFFERENCES FROM THE EXCEL FILE (on purpose)
  * Shop names are English (taken from the TCSS sheet); the old-font Tamil names are not used.
  * Advance is worked out for the 9 commodities Rice .. OAP, as in the ADVANCE DATA sheet.
  * Godown rice bags: the Excel formula J4 pointed at an empty cell (K6); the app adds all rice
    items (raw, boiled, AAY, PHH, OAP, NOAP, police). Result is identical for today's stock.
  * A few ledger blocks in the Excel file summed only 3 or 4 invoice lines; the app always
    counts every invoice of the shop.

TESTS (for developers)
  python tests\verify_against_workbook.py "JAN_2027_DAY_SHEET.xlsx"   -> compares 2,088 values with Excel's own
  python tests\gui_smoke.py                                           -> drives every screen (needs a display)
