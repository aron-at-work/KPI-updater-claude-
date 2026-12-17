from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HDR = PatternFill("solid", fgColor="1F3864")
WHITE = Font(bold=True, color="FFFFFF")


def _header(ws, row, titles):
    for i, t in enumerate(titles, 1):
        c = ws.cell(row, i, t)
        c.fill, c.font = HDR, WHITE
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build_report(path, report_date, prev_date, results, log, files):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Damac Bay 2 - KPI update: changes and warnings"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "Report date: %s    Previous report: %s    Warnings: %d" % (
        report_date.strftime("%d-%b-%Y"), prev_date.strftime("%d-%b-%Y") if prev_date else "-", len(log.warnings))
    _header(ws, 4, ["File", "Scope", "Zone", "Planned % (prev)", "Planned %", "Actual % (prev)", "Actual %",
                    "Actual change (pts)", "Variance", "SPI (prev)", "SPI"])
    r = 5
    for fname, res in results:
        for key, v in res["kpi"].items():
            scope, zone = key if isinstance(key, tuple) else ("", key)
            b = v.get("before") or {}
            row = [fname, scope, zone, b.get("planned"), v["planned"], b.get("actual"), v["actual"],
                   (v["actual"] - b["actual"]) if b.get("actual") is not None else None, v["actual"] - v["planned"],
                   b.get("spi"), v["spi"]]
            for i, x in enumerate(row, 1):
                c = ws.cell(r, i, x)
                if i in (4, 5, 6, 7, 8, 9):
                    c.number_format = "0.0%"
                if i in (10, 11):
                    c.number_format = "0.00"
            r += 1
    _widths(ws, [14, 10, 12, 14, 12, 14, 12, 16, 11, 11, 9])
    ws.freeze_panes = "A5"
    # --- progress this week
    ws2 = wb.create_sheet("Progress this week")
    _header(ws2, 1, ["File", "Scope", "Activity ID", "Activity name", "Zone", "Status (prev)", "Status (now)", "Progress (prev)", "Progress (now)", "Unit"])
    r = 2
    for fname, res in results:
        for ch in res["changes"]:
            if "old_pct" in ch:
                vals = [ch["file"], ch["scope"], ch["id"], ch["name"], ch["zone"], ch["old_status"], ch["new_status"], ch["old_pct"], ch["new_pct"], "% complete"]
                fmt = "0.0%"
            else:
                vals = [ch["file"], ch["scope"], ch["id"], ch["name"], ch["zone"], ch["old_status"], ch["new_status"], ch["old_qty"], ch["new_qty"], "m3" if ch["file"] == "Concrete" else "kg"]
                fmt = "#,##0.0"
            for i, x in enumerate(vals, 1):
                c = ws2.cell(r, i, x)
                if i in (8, 9):
                    c.number_format = fmt
            r += 1
    _widths(ws2, [10, 10, 26, 46, 12, 12, 12, 14, 14, 11])
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = "A1:J%d" % max(r - 1, 2)
    # --- warnings
    ws3 = wb.create_sheet("Warnings")
    _header(ws3, 1, ["File", "Message"])
    r = 2
    if not log.warnings:
        ws3.cell(2, 1, "-")
        ws3.cell(2, 2, "No warnings.")
    for scope, msg in log.warnings:
        ws3.cell(r, 1, scope)
        c = ws3.cell(r, 2, msg)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    r += 1
    ws3.cell(r, 1, "Info").font = Font(bold=True)
    for scope, msg in log.info:
        r += 1
        ws3.cell(r, 1, scope)
        ws3.cell(r, 2, msg).alignment = Alignment(wrap_text=True, vertical="top")
    _widths(ws3, [12, 120])
    # --- history roll-forward
    ws4 = wb.create_sheet("History rows added")
    _header(ws4, 1, ["File", "Activity ID", "Qty rolled into Actual History", "Date counted"])
    r = 2
    for fname, res in results:
        for aid, q, d in res.get("new_history", []):
            ws4.cell(r, 1, fname)
            ws4.cell(r, 2, aid)
            ws4.cell(r, 3, q).number_format = "#,##0.0"
            ws4.cell(r, 4, d).number_format = "dd-mmm-yy"
            r += 1
    _widths(ws4, [12, 28, 30, 14])
    wb.save(path)
