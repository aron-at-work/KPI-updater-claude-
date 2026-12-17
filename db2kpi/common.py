import re, datetime as dt
from collections import Counter
from .xlsxpatch import col_idx, col_letters, from_serial, split_ref

HL = "FFFFF2CC"   # the "current period" highlight colour used in the weekly/monthly sheets


class Log:
    def __init__(self):
        self.warnings, self.info = [], []

    def warn(self, scope, msg):
        self.warnings.append((scope, msg))

    def note(self, scope, msg):
        self.info.append((scope, msg))


def new_filename(old_name, date):
    """Replace the trailing 07Dec26-style date token of a file name."""
    tok = date.strftime("%d%b%y")
    if re.search(r"\d{2}[A-Za-z]{3}\d{2}(?=\.xlsx$)", old_name):
        return re.sub(r"\d{2}[A-Za-z]{3}\d{2}(?=\.xlsx$)", tok, old_name)
    return re.sub(r"\.xlsx$", "_%s.xlsx" % tok, old_name)


def last_monday(d):
    d = dt.datetime(d.year, d.month, d.day)
    return d - dt.timedelta(days=d.weekday())


def header_columns(sh, row=38, first_col=2):
    """{col index: datetime} for header cells in row 38 that hold dates."""
    out = {}
    c = first_col
    blanks = 0
    while blanks < 3 and c < 200:
        v = sh.value("%s%d" % (col_letters(c), row))
        if isinstance(v, float) and v > 30000:
            out[c] = from_serial(v)
            blanks = 0
        else:
            blanks += 1
        c += 1
    return out


def current_column(headers, data_date, monthly):
    for c, d in headers.items():
        if monthly:
            if d.year == data_date.year and d.month == data_date.month:
                return c
        elif d.date() == data_date.date():
            return c
    return None


def move_highlight(sh, headers, new_col, first_row=38, last_row=None):
    """Move the yellow 'current period' highlight to new_col (rows first_row..last_row)."""
    last_row = last_row or sh.max_row
    st = sh.book.styles
    cols = sorted(headers)
    for r in range(first_row, last_row + 1):
        styles = {c: sh.style("%s%d" % (col_letters(c), r)) for c in cols}
        hl = [s for s in styles.values() if st.fill(s) == HL]
        if not hl:
            continue
        H = Counter(hl).most_common(1)[0][0]
        others = [s for s in styles.values() if st.fill(s) != HL]
        if not others:
            continue
        N = Counter(others).most_common(1)[0][0]
        for c in cols:
            ref = "%s%d" % (col_letters(c), r)
            if c == new_col and styles[c] != H:
                sh.set_style(ref, H)
            elif c != new_col and styles[c] == H:
                sh.set_style(ref, N)
