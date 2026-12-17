"""Surgical .xlsx editing: patches the sheet XML in place so that charts, styles,
conditional formats, hidden sheets, etc. are preserved byte for byte."""
import re, zipfile, datetime as dt
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
Q = lambda t: "{%s}%s" % (NS, t)
EPOCH = dt.datetime(1899, 12, 30)


def col_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(i):
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


_ref = re.compile(r"([A-Z]+)(\d+)$")


def split_ref(ref):
    m = _ref.match(ref)
    return m.group(1), int(m.group(2))


def to_serial(d):
    if isinstance(d, dt.datetime):
        return (d - EPOCH).total_seconds() / 86400.0
    return float((dt.datetime(d.year, d.month, d.day) - EPOCH).days)


def from_serial(x):
    return EPOCH + dt.timedelta(days=float(x))


class Styles:
    def __init__(self, xml):
        r = etree.fromstring(xml)
        self.fills = []
        for f in r.find(Q("fills")).iter(Q("fill")):
            fg = f.find(".//" + Q("fgColor"))
            self.fills.append(fg.get("rgb") if fg is not None and f.find(Q("patternFill")) is not None
                              and f.find(Q("patternFill")).get("patternType") not in (None, "none") else None)
        self.numfmts = {int(n.get("numFmtId")): n.get("formatCode") for n in r.iter(Q("numFmt"))}
        cx = r.find(Q("cellXfs"))
        self.xfs = [(int(x.get("fillId", 0)), int(x.get("numFmtId", 0))) for x in cx]

    def fill(self, s):
        return self.fills[self.xfs[s][0]] if s < len(self.xfs) else None

    def is_date(self, s):
        if s >= len(self.xfs):
            return False
        nid = self.xfs[s][1]
        if 14 <= nid <= 22 or 45 <= nid <= 47:
            return True
        code = self.numfmts.get(nid, "")
        code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", code)
        return bool(re.search(r"[dmy]", code.lower())) and not re.search(r"[#0]", code)


class Sheet:
    def __init__(self, book, name, path, root):
        self.book, self.name, self.path, self.root = book, name, path, root
        self.sd = root.find(Q("sheetData"))
        self.rows = {int(r.get("r")): r for r in self.sd}
        self.cells = {}
        for r in self.sd:
            for c in r:
                self.cells[c.get("r")] = c
        self.dirty = False

    # ---- reading
    def _cell(self, ref):
        return self.cells.get(ref)

    def value(self, ref):
        c = self._cell(ref)
        if c is None:
            return None
        t = c.get("t")
        if t == "inlineStr":
            return "".join(c.find(Q("is")).itertext())
        v = c.find(Q("v"))
        if v is None or v.text is None:
            return None
        if t == "s":
            return self.book.shared[int(v.text)]
        if t in ("str", "e"):
            return v.text
        if t == "b":
            return v.text == "1"
        return float(v.text)

    def formula(self, ref):
        c = self._cell(ref)
        f = c.find(Q("f")) if c is not None else None
        return f.text if f is not None else None

    def style(self, ref):
        c = self._cell(ref)
        return int(c.get("s", 0)) if c is not None else 0

    @property
    def max_row(self):
        return max(self.rows) if self.rows else 0

    # ---- writing
    def _row(self, r):
        row = self.rows.get(r)
        if row is None:
            row = etree.Element(Q("row"))
            row.set("r", str(r))
            later = [k for k in self.rows if k > r]
            if later:
                self.rows[min(later)].addprevious(row)
            else:
                self.sd.append(row)
            self.rows[r] = row
        return row

    def _get_or_create(self, ref):
        c = self.cells.get(ref)
        if c is not None:
            return c
        col, r = split_ref(ref)
        row = self._row(r)
        c = etree.Element(Q("c"))
        c.set("r", ref)
        ci = col_idx(col)
        placed = False
        for ex in row:
            if col_idx(split_ref(ex.get("r"))[0]) > ci:
                ex.addprevious(c)
                placed = True
                break
        if not placed:
            row.append(c)
        self.cells[ref] = c
        return c

    def set_style(self, ref, s):
        c = self._get_or_create(ref)
        if s:
            c.set("s", str(s))
        elif "s" in c.attrib:
            del c.attrib["s"]
        self.dirty = True

    def set(self, ref, val, style=None):
        c = self._get_or_create(ref)
        for ch in list(c):
            c.remove(ch)
        if "t" in c.attrib:
            del c.attrib["t"]
        if style is not None:
            self.set_style(ref, style)
        if val is None or val == "":
            pass
        elif isinstance(val, (dt.datetime, dt.date)):
            v = etree.SubElement(c, Q("v"))
            v.text = repr(to_serial(val))
        elif isinstance(val, bool):
            c.set("t", "b")
            etree.SubElement(c, Q("v")).text = "1" if val else "0"
        elif isinstance(val, (int, float)):
            etree.SubElement(c, Q("v")).text = repr(float(val)) if isinstance(val, float) else str(val)
        else:
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, Q("is"))
            t = etree.SubElement(is_, Q("t"))
            t.text = str(val)
            if str(val) != str(val).strip():
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        self.dirty = True

    def set_formula(self, ref, text, style=None):
        self.set(ref, None, style)
        c = self.cells[ref]
        f = etree.SubElement(c, Q("f"))
        f.text = text
        self.dirty = True

    def append_row_like(self, like_row, new_row):
        """Create new_row copying the cells (styles only) of like_row."""
        src = self.rows[like_row]
        row = self._row(new_row)
        for k, v in src.attrib.items():
            if k != "r":
                row.set(k, v)
        for c in src:
            col = split_ref(c.get("r"))[0]
            if c.get("s"):
                self.set_style("%s%d" % (col, new_row), int(c.get("s")))
            else:
                self._get_or_create("%s%d" % (col, new_row))
        return row

    def update_dimension(self):
        d = self.root.find(Q("dimension"))
        if d is not None and self.rows:
            ref = d.get("ref")
            if ":" in ref:
                a, b = ref.split(":")
                col, _ = split_ref(b)
                d.set("ref", "%s:%s%d" % (a, col, self.max_row))
        self.dirty = True


class Book:
    def __init__(self, path):
        self.path = path
        with zipfile.ZipFile(path) as z:
            self.names = z.namelist()
            self.parts = {n: z.read(n) for n in self.names}
        wb = etree.fromstring(self.parts["xl/workbook.xml"])
        rels = etree.fromstring(self.parts["xl/_rels/workbook.xml.rels"])
        rmap = {r.get("Id"): r.get("Target") for r in rels}
        self.sheet_paths = {}
        for s in wb.find(Q("sheets")):
            tgt = rmap[s.get("{%s}id" % RNS)]
            tgt = tgt.lstrip("/")
            self.sheet_paths[s.get("name")] = tgt if tgt.startswith("xl/") else "xl/" + tgt
        self.sheet_names = list(self.sheet_paths)
        self.shared = []
        if "xl/sharedStrings.xml" in self.parts:
            sst = etree.fromstring(self.parts["xl/sharedStrings.xml"])
            for si in sst:
                self.shared.append("".join(t.text or "" for t in si.iter(Q("t")) if t.getparent().tag != Q("rPh")))
        self.styles = Styles(self.parts["xl/styles.xml"])
        self._sheets = {}
        self.defined = {}
        dn = wb.find(Q("definedNames"))
        if dn is not None:
            for d in dn:
                if d.get("localSheetId") is None:
                    self.defined[d.get("name")] = d.text

    def sheet(self, name):
        if name not in self._sheets:
            p = self.sheet_paths[name]
            self._sheets[name] = Sheet(self, name, p, etree.fromstring(self.parts[p]))
        return self._sheets[name]

    def save(self, out, strip_cache=True):
        parts = dict(self.parts)
        for name, p in self.sheet_paths.items():
            sh = self._sheets.get(name)
            if sh is None:
                if strip_cache and b"<f" in parts[p]:
                    sh = self.sheet(name)
                    sh.dirty = True
                else:
                    continue
            if strip_cache:
                for c in sh.root.iter(Q("c")):
                    if c.find(Q("f")) is not None:
                        v = c.find(Q("v"))
                        if v is not None:
                            c.remove(v)
                        if c.get("t") in ("str", "e", "b", "n"):
                            del c.attrib["t"]
            if sh.dirty:
                parts[p] = etree.tostring(sh.root, xml_declaration=True, encoding="UTF-8", standalone=True)
        wb = self.parts["xl/workbook.xml"].decode("utf8")
        if "<calcPr" in wb:
            if "fullCalcOnLoad" not in wb:
                wb = wb.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1)
        else:
            wb = wb.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
        parts["xl/workbook.xml"] = wb.encode("utf8")
        # drop calcChain (Excel rebuilds it) so that stale entries can never trigger a repair prompt
        if "xl/calcChain.xml" in parts:
            del parts["xl/calcChain.xml"]
            rels = parts["xl/_rels/workbook.xml.rels"].decode("utf8")
            rels = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", rels)
            parts["xl/_rels/workbook.xml.rels"] = rels.encode("utf8")
            ct = parts["[Content_Types].xml"].decode("utf8")
            ct = re.sub(r'<Override [^>]*calcChain[^>]*/>', "", ct)
            parts["[Content_Types].xml"] = ct.encode("utf8")
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            order = [n for n in self.names if n in parts]
            for n in order:
                z.writestr(n, parts[n])


_hist_range = re.compile(r"('Actual History'!\$[A-Z]+\$\d+:\$[A-Z]+\$)(\d+)")


def extend_history_ranges(book, old_last, new_last):
    """'Actual History'!$C$2:$C$297 -> $C$305 in every formula of the workbook."""
    n = 0
    for name in book.sheet_names:
        if b"Actual History" not in book.parts[book.sheet_paths[name]]:
            continue
        sh = book.sheet(name)
        for f in sh.root.iter(Q("f")):
            if f.text and "Actual History" in f.text:
                new = _hist_range.sub(lambda m: m.group(1) + (str(new_last) if int(m.group(2)) == old_last else m.group(2)), f.text)
                if new != f.text:
                    f.text = new
                    n += 1
        sh.dirty = True
    return n
