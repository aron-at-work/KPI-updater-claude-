"""Concrete and Rebar KPI workbook updater (formula-driven workbooks)."""
import re, datetime as dt
from collections import Counter, defaultdict
from .common import header_columns, current_column, move_highlight
from .xer import parse_dt
from .xlsxpatch import col_letters, extend_history_ranges, from_serial, to_serial, split_ref

ZONES = ["Overall", "Tower A", "Tower B", "Non-Tower"]

CONFIG = {
    "Concrete": dict(sheet="Concrete Activities", resource="Concrete", wk="Conc-Wk", mth="Conc-Mth",
                     in_scope=lambda x, t: "SUPER STRUCTURE FOR TYPICAL FLOORS" in x.wbs_path(t["wbs_id"]).upper()),
    "Rebar": dict(sheet="Rebar Activities", resource="Steel Reinforcement", wk="Rebar-Wk", mth="Rebar-Mth",
                  in_scope=lambda x, t: True),
}


def update(book, xer, data_date, kind, log):
    cfg = CONFIG[kind]
    L = kind
    act = book.sheet(cfg["sheet"])
    hist = book.sheet("Actual History")
    dd_ref = book.defined["DataDate"].split("!")[1].replace("$", "")
    ks = book.sheet("KPI Summary")
    old_dd = from_serial(ks.value(dd_ref))
    # ---- last week's KPI (cached values from the file as delivered)
    kpi_before = {}
    for r in range(1, 20):
        z = ks.value("B%d" % r)
        if z in ZONES and isinstance(ks.value("E%d" % r), float):
            kpi_before.setdefault(z, dict(planned=ks.value("E%d" % r), actual=ks.value("F%d" % r), spi=ks.value("H%d" % r)))
    if not kpi_before:      # file saved without cached values -> recompute last week's KPI from its own data
        old_rows = []
        for r in range(2, act.max_row + 1):
            if act.value("A%d" % r):
                j, g = act.value("J%d" % r), act.value("G%d" % r)
                old_rows.append(dict(id=act.value("A%d" % r), zone=act.value("C%d" % r), qty=act.value("E%d" % r) or 0.0,
                                     k=act.value("K%d" % r) or 0.0, status=act.value("H%d" % r),
                                     afd=from_serial(j) if isinstance(j, float) else None,
                                     bl_finish=from_serial(g) if isinstance(g, float) else None))
        kpi_before = compute_kpi(old_rows, hist, old_dd)
    # ---- 1. roll last week's "new this update" into Actual History (history stays locked)
    hist_sum = defaultdict(float)
    last_hist = 1
    for r in range(2, hist.max_row + 1):
        if hist.value("A%d" % r):
            hist_sum[hist.value("A%d" % r)] += hist.value("C%d" % r) or 0.0
            last_hist = r
    label = old_dd.strftime("%d-%b-%y")
    new_rows = []
    for r in range(2, act.max_row + 1):
        aid = act.value("A%d" % r)
        if not aid:
            continue
        k_old = act.value("K%d" % r) or 0.0
        diff = k_old - hist_sum.get(aid, 0.0)
        if diff > 1e-6:
            lval, jval = act.value("L%d" % r), act.value("J%d" % r)
            if isinstance(lval, float):          # "Actual date used" as it stood in last week's file
                counted = from_serial(lval)
            elif act.value("H%d" % r) == "Complete" and isinstance(jval, float):
                counted = from_serial(jval)
            else:
                counted = old_dd
            new_rows.append((aid, diff, counted))
    new_last = last_hist + len(new_rows)
    fB, fF = hist.formula("B%d" % last_hist), hist.formula("F%d" % last_hist)
    for i, (aid, q, counted) in enumerate(new_rows):
        n = last_hist + 1 + i
        hist.append_row_like(last_hist, n)
        hist.set("A%d" % n, aid)
        hist.set_formula("B%d" % n, re.sub(r"\bA%d\b" % last_hist, "A%d" % n, fB))
        hist.set("C%d" % n, q)
        hist.set("D%d" % n, counted)
        hist.set("E%d" % n, label)
        hist.set_formula("F%d" % n, re.sub(r"\bA%d\b" % last_hist, "A%d" % n, fF))
        hist_sum[aid] += q
    if new_rows:
        extend_history_ranges(book, last_hist, new_last)
    hist.update_dimension()
    # ---- 2. refresh activity rows from P6
    date_styles = {}
    for col in "IJM":
        cnt = Counter(act.style("%s%d" % (col, r)) for r in range(2, min(act.max_row, 300) + 1)
                      if book.styles.is_date(act.style("%s%d" % (col, r))))
        date_styles[col] = cnt.most_common(1)[0][0] if cnt else None
    rows, changes, ids = [], [], set()
    tower_map = {"TA": "Tower A", "TB": "Tower B"}
    for r in range(2, act.max_row + 1):
        aid = act.value("A%d" % r)
        if not aid:
            continue
        ids.add(aid)
        t = xer.by_code.get(aid)
        zone = act.value("C%d" % r)
        qty, k_new, status = act.value("E%d" % r) or 0.0, act.value("K%d" % r) or 0.0, act.value("H%d" % r)
        afd = from_serial(act.value("J%d" % r)) if isinstance(act.value("J%d" % r), float) else None
        bl_finish = act.value("G%d" % r)
        if t is None:
            log.warn(L, "Activity %s is in last week's file but no longer exists in the XER (kept as last week)." % aid)
        else:
            res = xer.res[t["task_id"]].get(cfg["resource"])
            if res is None:
                log.warn(L, "Activity %s has no '%s' resource in P6 (kept as last week)." % (aid, cfg["resource"]))
            else:
                old_status, old_k = status, k_new
                qty, k_new = float(res["target_qty"] or 0), float(res["act_reg_qty"] or 0)
                status = xer.status(t)
                asd, afd = parse_dt(t["act_start_date"]), parse_dt(t["act_end_date"])
                fc = parse_dt(t["reend_date"])
                act.set("E%d" % r, qty)
                act.set("H%d" % r, status)
                act.set("I%d" % r, asd, style=date_styles["I"] if asd and date_styles["I"] is not None else None)
                act.set("J%d" % r, afd, style=date_styles["J"] if afd and date_styles["J"] is not None else None)
                act.set("K%d" % r, k_new)
                act.set("M%d" % r, fc, style=date_styles["M"] if fc and date_styles["M"] is not None else None)
                fl = xer.code(t, "DB2-03")[1]
                if fl and fl != act.value("P%d" % r):
                    act.set("P%d" % r, fl)
                tw = tower_map.get(xer.code(t, "DB2-12")[0])
                cur_r = act.value("R%d" % r)
                if tw and not str(cur_r or "").startswith(tw):
                    act.set("R%d" % r, tw)
                if status != old_status or abs(k_new - old_k) > 1e-9:
                    changes.append(dict(file=kind, scope=kind, id=aid, name=act.value("B%d" % r), zone=zone,
                                        old_status=old_status, new_status=status, old_qty=old_k, new_qty=k_new, qty=qty))
                if status == "Complete" and not afd:
                    log.warn(L, "%s is Complete in P6 but has no actual finish date." % aid)
                if status == "Complete" and afd and afd.date() > data_date.date():
                    log.warn(L, "%s has an actual finish (%s) after the data date." % (aid, afd.date()))
        rows.append(dict(id=aid, zone=zone, qty=qty, k=k_new, status=status, afd=afd,
                         bl_finish=from_serial(bl_finish) if isinstance(bl_finish, float) else None))
    act.dirty = True
    restore_formulas(act, rows, data_date, log, L)
    # new activities in P6 that are not in the sheet
    x_ids = {t["task_code"] for t in xer.tasks if cfg["resource"] in xer.res.get(t["task_id"], {}) and cfg["in_scope"](xer, t)}
    missing = sorted(x_ids - ids)
    if missing:
        log.warn(L, "%d new activities in P6 are NOT in last week's file and were not added: %s%s" % (
            len(missing), ", ".join(missing[:8]), " ..." if len(missing) > 8 else ""))
    # ---- 3. data date, highlight moves
    ks.set(dd_ref, data_date)
    for name in book.sheet_names:
        monthly = name.startswith(cfg["mth"])
        if not (name.startswith(cfg["wk"]) or monthly):
            continue
        sh = book.sheet(name)
        headers = header_columns(sh)
        col = current_column(headers, data_date, monthly)
        if col is None:
            log.warn(L, "Sheet '%s': no %s column for %s." % (name, "month" if monthly else "week", data_date.date()))
            continue
        move_highlight(sh, headers, col, 38, 45)
        sh.dirty = True
    # ---- 4. recompute KPI (same logic as the workbook formulas) for the report
    kpi_after = compute_kpi(rows, hist, data_date)
    for z, v in kpi_after.items():
        v["before"] = kpi_before.get(z)
    return dict(kpi=kpi_after, changes=changes, new_history=new_rows)


def compute_kpi(rows, hist, data_date):
    zone_of = {r["id"]: r["zone"] for r in rows}
    S = defaultdict(float)
    hz = []
    for r in range(2, hist.max_row + 1):
        aid = hist.value("A%d" % r)
        if aid:
            q, d = hist.value("C%d" % r) or 0.0, hist.value("D%d" % r)
            S[aid] += q
            hz.append((zone_of.get(aid, "Non-Tower"), q, from_serial(d) if isinstance(d, float) else None))
    out = {}
    for z in ZONES:
        sel = [r for r in rows if z == "Overall" or r["zone"] == z]
        tot = sum(r["qty"] for r in sel)
        planned = sum(r["qty"] for r in sel if r["bl_finish"] and r["bl_finish"] <= data_date)
        actual = 0.0
        for r in sel:
            counted_date = r["afd"] if r["status"] == "Complete" else data_date if r["status"] == "Active" else None
            if counted_date and counted_date.date() == data_date.date():
                counted_date = dt.datetime(counted_date.year, counted_date.month, counted_date.day)   # cutoff-day rule
            if counted_date and counted_date <= data_date:
                actual += r["k"] - S.get(r["id"], 0.0)
        actual += sum(q for hzn, q, d in hz if (z == "Overall" or hzn == z) and d and d <= data_date)
        pl, ac = (planned / tot if tot else 0.0), (actual / tot if tot else 0.0)
        out[z] = dict(planned=pl, actual=ac, spi=(ac / pl if pl else 0.0), total=tot)
    return out


_REL = re.compile(r"\b([A-Z]{1,2})2\b")


def restore_formulas(act, rows, data_date, log, L):
    """Columns L, N, S, T of the Activities sheet must be formulas. Hard-typed overrides are
    replaced by the formula, except an actual finish on the cutoff day (time after 00:00),
    which the date test '<=DataDate' would otherwise skip - that one is counted at midnight."""
    tmpl = {c: act.formula("%s2" % c) for c in "LNST"}
    if not all(tmpl.values()):
        log.warn(L, "Could not read formula templates from row 2 of the Activities sheet; formulas not restored.")
        return
    by_id = {r["id"]: r for r in rows}
    for r in range(2, act.max_row + 1):
        aid = act.value("A%d" % r)
        if not aid:
            continue
        for c in "LNST":
            want = _REL.sub(lambda m: "%s%d" % (m.group(1), r), tmpl[c])
            if act.formula("%s%d" % (c, r)) != want:
                act.set_formula("%s%d" % (c, r), want)
                if c in "LST":
                    log.note(L, "%s%d (%s): hard-typed value replaced by the standard formula." % (c, r, aid))
        info = by_id[aid]
        afd = info["afd"]
        if info["status"] == "Complete" and afd and afd.date() == data_date.date() and (afd.hour or afd.minute):
            act.set("L%d" % r, dt.datetime(afd.year, afd.month, afd.day))
            log.note(L, "%s finished on the cutoff day (%s): counted on %s." % (aid, afd.strftime("%d-%b %H:%M"), afd.strftime("%d-%b-%y")))
