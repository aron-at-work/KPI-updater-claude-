"""MEP 1st/2nd Fix KPI workbook updater (values-only workbook)."""
import re
from collections import Counter, defaultdict
from .common import header_columns, current_column, move_highlight
from .xlsxpatch import col_letters, from_serial

ZONES = ["Overall", "Tower A", "Tower B", "Non-Tower"]
SCOPES = [("1st", "1F Activities", "1st Fix"), ("2nd", "2F Activities", "2nd Fix")]
FILTER_TYPE_OF_WORK = "DB2-11"      # DB2-08 Type of Work = MEP Works
MEP_ACCESS = {"1st": "02", "2nd": "03"}   # DB2-11 MEP Access: 02 First Fix, 03 Second Fix


def find_data_date_ref(sh):
    for r in range(1, 6):
        for c in range(1, 30):
            if sh.value("%s%d" % (col_letters(c), r)) == "Data Date":
                return "%s%d" % (col_letters(c + 1), r)
    raise ValueError("Data Date cell not found on KPI Summary")


def sheet_kind(name):
    scope = "1st" if name.startswith("1st") else "2nd" if name.startswith("2nd") else None
    if scope is None:
        return None
    kind = "Mth" if "Mth" in name else "Wk" if "Wk" in name else None
    zone = next((z for z in ZONES if name.endswith(z)), None)
    return (scope, kind, zone) if kind and zone else None


def update(book, xer, data_date, log):
    L = "MEP"
    kpi_before, activity_changes = {}, []
    tower_map = {"TA": "Tower A", "TB": "Tower B"}
    sums = {}  # (scope, zone) -> [weight, earned]
    # ---- 1. activity sheets
    for key, sname, label in SCOPES:
        sh = book.sheet(sname)
        date_styles = {}
        for col in "KL":
            cnt = Counter(sh.style("%s%d" % (col, r)) for r in range(2, min(sh.max_row, 400) + 1)
                          if book.styles.is_date(sh.style("%s%d" % (col, r))))
            date_styles[col] = cnt.most_common(1)[0][0] if cnt else None
        ids_in_sheet = set()
        tot = defaultdict(lambda: [0.0, 0.0])
        for r in range(2, sh.max_row + 1):
            aid = sh.value("A%d" % r)
            if not aid:
                continue
            ids_in_sheet.add(aid)
            zone = sh.value("C%d" % r)
            weight = sh.value("F%d" % r) or 0.0
            t = xer.by_code.get(aid)
            if t is None:
                log.warn(L, "%s: activity %s is in last week's sheet but no longer exists in the XER (kept as last week)." % (label, aid))
                p, earned = sh.value("M%d" % r) or 0.0, sh.value("N%d" % r) or 0.0
            else:
                old_status, old_p = sh.value("J%d" % r), sh.value("M%d" % r) or 0.0
                status = xer.status(t)
                p = xer.duration_pct(t)
                earned = weight * p
                from .xer import parse_dt
                asd, afd = parse_dt(t["act_start_date"]), parse_dt(t["act_end_date"])
                sh.set("J%d" % r, status)
                sh.set("K%d" % r, asd, style=date_styles["K"] if asd and date_styles["K"] is not None else None)
                sh.set("L%d" % r, afd, style=date_styles["L"] if afd and date_styles["L"] is not None else None)
                sh.set("M%d" % r, p)
                sh.set("N%d" % r, earned)
                if abs(p - old_p) > 1e-9 or status != old_status:
                    activity_changes.append(dict(file="MEP", scope=label, id=aid, name=sh.value("B%d" % r), zone=zone,
                                                 old_status=old_status, new_status=status, old_pct=old_p, new_pct=p, weight=weight))
                if code_out_of_filter(xer, t, key):
                    log.warn(L, "%s: activity %s no longer matches the P6 filter (Type of Work / MEP Access code changed) - still counted as in last week's file." % (label, aid))
                if status != "NotStart" and asd and asd > data_date.replace(hour=23, minute=59):
                    log.warn(L, "%s: %s has an actual start after the data date (%s)." % (label, aid, asd.date()))
                if status == "Complete" and not afd:
                    log.warn(L, "%s: %s is Complete in P6 but has no actual finish date." % (label, aid))
            for z in (zone, "Overall"):
                tot[z][0] += weight
                tot[z][1] += earned
        sh.dirty = True
        # activities present in the P6 filter but missing from the sheet
        new = [t for t in xer.tasks if xer.code(t, "DB2-08")[0] == FILTER_TYPE_OF_WORK
               and xer.code(t, "DB2-11")[0] == MEP_ACCESS[key] and t["task_code"] not in ids_in_sheet]
        if new:
            log.warn(L, "%s: %d new activities in P6 are NOT in last week's file and were not added (their AED weights are unknown): %s%s" % (
                label, len(new), ", ".join(t["task_code"] for t in new[:8]), " ..." if len(new) > 8 else ""))
        for z in ZONES:
            sums[(key, z)] = tot[z]
    # ---- 2. weekly / monthly sheets
    results = {}
    for name in book.sheet_names:
        k = sheet_kind(name)
        if not k:
            continue
        scope, kind, zone = k
        sh = book.sheet(name)
        headers = header_columns(sh)
        col = current_column(headers, data_date, monthly=(kind == "Mth"))
        if col is None:
            log.warn(L, "Sheet '%s': no %s column for %s - sheet not updated." % (name, "month" if kind == "Mth" else "week", data_date.date()))
            continue
        w, e = sums[(scope, zone)]
        cum = e / w if w else 0.0
        c = col_letters(col)
        prev = sh.value("%s43" % col_letters(col - 1)) if col > 2 else 0.0
        prev = prev if isinstance(prev, float) else 0.0
        planned_cum = sh.value("%s41" % c) or 0.0
        sh.set("%s42" % c, cum - prev)
        sh.set("%s43" % c, cum)
        sh.set("%s44" % c, cum - planned_cum)
        move_highlight(sh, headers, col, 38, 44)
        sh.dirty = True
        if kind == "Wk":
            results[(scope, zone)] = dict(planned=planned_cum, actual=cum, prev_actual=prev, weight=w)
    # ---- 3. KPI summary
    ks = book.sheet("KPI Summary")
    ddref = find_data_date_ref(ks)
    ks.set(ddref, data_date)
    for r in range(1, ks.max_row + 1):
        a, b = ks.value("A%d" % r), ks.value("B%d" % r)
        key = {"1st Fix": "1st", "2nd Fix": "2nd"}.get(a)
        if key and b in ZONES and (key, b) in results:
            res = results[(key, b)]
            kpi_before[(key, b)] = dict(planned=ks.value("E%d" % r), actual=ks.value("F%d" % r), spi=ks.value("H%d" % r))
            old_w = ks.value("C%d" % r)
            if isinstance(old_w, float) and abs(old_w - res["weight"]) > 1.0:
                log.warn(L, "%s %s: total weight changed from %.0f to %.0f AED." % (a, b, old_w, res["weight"]))
                ks.set("C%d" % r, res["weight"])
            ks.set("E%d" % r, res["planned"])
            ks.set("F%d" % r, res["actual"])
            ks.set("H%d" % r, res["actual"] / res["planned"] if res["planned"] else 0.0)
            res["spi"] = res["actual"] / res["planned"] if res["planned"] else 0.0
            res["before"] = kpi_before[(key, b)]
    return dict(kpi=results, changes=activity_changes)


def code_out_of_filter(xer, t, key):
    return not (xer.code(t, "DB2-08")[0] == FILTER_TYPE_OF_WORK and xer.code(t, "DB2-11")[0] == MEP_ACCESS[key])
