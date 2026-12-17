"""Minimal Primavera P6 XER reader (tab separated %T/%F/%R tables)."""
import gzip, io, os, zipfile, datetime as dt
from collections import defaultdict


def _open_text(path):
    low = path.lower()
    if low.endswith(".gz"):
        return io.TextIOWrapper(gzip.open(path, "rb"), encoding="cp1252", errors="replace", newline="")
    if low.endswith(".zip"):
        z = zipfile.ZipFile(path)
        name = [n for n in z.namelist() if n.lower().endswith(".xer")][0]
        return io.TextIOWrapper(z.open(name), encoding="cp1252", errors="replace", newline="")
    return open(path, encoding="cp1252", errors="replace", newline="")


def parse_tables(path):
    tables, cur = {}, None
    with _open_text(path) as f:
        for line in f:
            line = line.rstrip("\r\n")
            if line.startswith("%T\t"):
                cur = line[3:]
                tables[cur] = {"f": [], "r": []}
            elif line.startswith("%F\t"):
                tables[cur]["f"] = line[3:].split("\t")
            elif line.startswith("%R\t"):
                tables[cur]["r"].append(line[3:].split("\t"))
    return tables


def parse_dt(s):
    if not s:
        return None
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


class Xer:
    def __init__(self, path):
        self.path = path
        T = parse_tables(path)
        self.T = T
        self.proj = self._rows("PROJECT")[0] if T.get("PROJECT") else {}
        self.data_date = parse_dt(self.proj.get("last_recalc_date", ""))
        self.project_name = self.proj.get("proj_short_name", "")
        self.tasks = self._rows("TASK")
        self.by_code = {t["task_code"]: t for t in self.tasks}
        self.by_id = {t["task_id"]: t for t in self.tasks}
        self.wbs = {r["wbs_id"]: r for r in self._rows("PROJWBS")}
        rs = {r["rsrc_id"]: r["rsrc_name"] for r in self._rows("RSRC")}
        self.res = defaultdict(dict)  # task_id -> {resource name: row}
        for r in self._rows("TASKRSRC"):
            self.res[r["task_id"]][rs.get(r["rsrc_id"], "?")] = r
        types = {r["actv_code_type_id"]: r["actv_code_type"].split(" ")[0].strip() for r in self._rows("ACTVTYPE")}
        codes = {r["actv_code_id"]: r for r in self._rows("ACTVCODE")}
        self.codes = defaultdict(dict)  # task_id -> {"DB2-12": ("TA","TOWER A")}
        for r in self._rows("TASKACTV"):
            c = codes.get(r["actv_code_id"])
            if c:
                self.codes[r["task_id"]][types.get(r["actv_code_type_id"], "?")] = (c["short_name"], c["actv_code_name"])
        self._path_cache = {}

    def _rows(self, name):
        t = self.T.get(name)
        if not t:
            return []
        f = t["f"]
        return [dict(zip(f, r)) for r in t["r"]]

    def code(self, task, type_prefix):
        """Return (short_name, name) of an activity code or (None, None)."""
        return self.codes.get(task["task_id"], {}).get(type_prefix, (None, None))

    def wbs_path(self, wbs_id):
        if wbs_id in self._path_cache:
            return self._path_cache[wbs_id]
        parts, w = [], wbs_id
        while w in self.wbs and self.wbs[w]["parent_wbs_id"]:
            parts.append(self.wbs[w]["wbs_name"])
            w = self.wbs[w]["parent_wbs_id"]
        p = " > ".join(reversed(parts))
        self._path_cache[wbs_id] = p
        return p

    @staticmethod
    def status(task):
        return {"TK_Complete": "Complete", "TK_Active": "Active", "TK_NotStart": "NotStart"}.get(task["status_code"], task["status_code"])

    @staticmethod
    def duration_pct(task):
        """P6 duration % complete: 1 - remaining/original; 100% complete, 0% not started."""
        s = task["status_code"]
        if s == "TK_Complete":
            return 1.0
        if s == "TK_NotStart":
            return 0.0
        tg = float(task["target_drtn_hr_cnt"] or 0)
        rm = float(task["remain_drtn_hr_cnt"] or 0)
        return max(0.0, min(1.0, 1 - rm / tg)) if tg else 0.0
