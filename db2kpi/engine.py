import os, re, shutil, tempfile, zipfile, datetime as dt
from . import mep, cr
from .common import Log, last_monday, new_filename
from .report import build_report
from .xer import Xer
from .xlsxpatch import Book, from_serial

KINDS = [("MEP", "mep"), ("Rebar", "rebar"), ("Concrete", "concrete")]


def find_inputs(folder_or_zip):
    tmp = None
    if os.path.isfile(folder_or_zip) and folder_or_zip.lower().endswith(".zip"):
        tmp = tempfile.mkdtemp(prefix="db2kpi_")
        zipfile.ZipFile(folder_or_zip).extractall(tmp)
        folder = tmp
    else:
        folder = folder_or_zip
    found = {}
    for root, _, files in os.walk(folder):
        for f in sorted(files):
            if not f.lower().endswith(".xlsx") or f.startswith("~$") or "bay 2 kpis" in f.lower():
                continue
            for kind, key in KINDS:
                if key in f.lower() and kind not in found:
                    found[kind] = os.path.join(root, f)
    return found, tmp


def run(xer_path, prev_folder, out_dir, report_date=None, progress=lambda m: None):
    log = Log()
    progress("Reading P6 export (this takes a few seconds)...")
    xer = Xer(xer_path)
    if not xer.data_date:
        raise ValueError("Could not read the data date from the XER file.")
    if report_date is None:
        report_date = last_monday(xer.data_date)
    report_date = dt.datetime(report_date.year, report_date.month, report_date.day)
    if xer.data_date.date() != report_date.date():
        log.warn("General", "XER data date is %s but the report date is %s. Check that you exported the right P6 update." % (
            xer.data_date.date(), report_date.date()))
    if report_date.weekday() != 0:
        log.warn("General", "Report date %s is not a Monday." % report_date.date())
    progress("P6: %s | data date %s | %d activities" % (xer.project_name, xer.data_date.date(), len(xer.tasks)))
    inputs, tmp = find_inputs(prev_folder)
    missing = [k for k, _ in KINDS if k not in inputs]
    if missing:
        raise ValueError("Last week's file not found for: %s (looking for file names containing MEP / Rebar / Concrete)." % ", ".join(missing))
    os.makedirs(out_dir, exist_ok=True)
    results, outputs, prev_date = [], [], None
    try:
        for kind, _ in KINDS:
            src = inputs[kind]
            progress("Updating %s ..." % os.path.basename(src))
            book = Book(src)
            ks = book.sheet("KPI Summary")
            old_dd = from_serial(ks.value(mep.find_data_date_ref(ks) if kind == "MEP" else book.defined["DataDate"].split("!")[1].replace("$", "")))
            prev_date = prev_date or old_dd
            if report_date <= old_dd:
                raise ValueError("%s: report date %s is not after last week's date %s." % (kind, report_date.date(), old_dd.date()))
            if (report_date - old_dd).days != 7:
                log.warn(kind, "Last week's file is dated %s - %d days before this report." % (old_dd.date(), (report_date - old_dd).days))
            res = mep.update(book, xer, report_date, log) if kind == "MEP" else cr.update(book, xer, report_date, kind, log)
            out = os.path.join(out_dir, new_filename(os.path.basename(src), report_date))
            book.save(out)
            outputs.append(out)
            results.append((kind, res))
    finally:
        if tmp:
            shutil.rmtree(tmp, ignore_errors=True)
    rep = os.path.join(out_dir, "Changes_and_Warnings_%s.xlsx" % report_date.strftime("%d%b%y"))
    build_report(rep, report_date, prev_date, results, log, outputs)
    outputs.append(rep)
    progress("Done. %d warning(s)." % len(log.warnings))
    return outputs, log
