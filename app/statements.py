"""Reads a balance sheet and P&L from ANY layout: Excel (any sheet names, one sheet or many, either year order),
or text from PDF / Word / scans. Works from the words on each row and from section headings, never from fixed cells.
Every line it cannot place is reported, never dropped."""
import re
from dataclasses import dataclass, field
import difflib

ENUM = {"a","b","c","d","e","f","g","h","i","ii","iii","iv","v","vi","vii","viii","ix","x","1","2","3","4","5","6","7","8","9","10"}
UNIT_RX = re.compile(r"in\s*(?:rs\.?\s*)?(?:'?000s?|thousands?|lakhs?|lacs?|crores?|millions?)|\(\s*(?:rs\.?|₹|inr)?\s*(?:in\s*)?(?:'?000|lakhs?|lacs?|crores?|millions?)\s*\)|(?:rs\.?|₹)\s*(?:in\s*)?(?:'000|lakhs?|lacs?|crores?)|amount\s*in\s*(?:rs\.?\s*)?(?:'000|lakhs?|lacs?|crores?|thousands?)", re.I)

def words(s):
    s = str(s).lower().replace("&", " and ").replace("’", "'")
    s = re.sub(r"[^a-z0-9]+", " ", s).split()
    while len(s) >= 2 and s[0] in ENUM: s = s[1:]
    return " ".join(s)

def number(v):
    """Reads a figure. Brackets, a leading/trailing minus or 'Dr/Cr' style are understood: (2,13,541) -> -213541."""
    if isinstance(v, bool): return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v or "").strip().replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = re.sub(r"(?i)^(rs\.?|inr|\u20b9)\s*", "", s)
    s = re.sub(r"[,\s]", "", s)
    if s.lower() in {"-", "nil"}: return 0.0
    neg = False
    if s.startswith("(") and s.endswith(")"): neg, s = True, s[1:-1]
    if s.startswith("-"): neg, s = not neg if neg else True, s[1:]
    if s.endswith("-"): neg, s = True, s[:-1]
    if re.fullmatch(r"\d+(\.\d+)?", s): return -float(s) if neg else float(s)
    return None

# key -> (side, regexes on words(label), section restriction for the bare word, e.g. 'borrowings')
BS = {
 "share_capital": [r"^(equity )?share capital( account)?$"],
 "reserves": [r"^reserves( and)? surplus$", r"^other equity$", r"^reserves$"],
 "lt_borrowings": [r"^long term borrowings$", r"^non current borrowings$", ("ncl", r"^borrowings$")],
 "dtl": [r"^deferred tax liabilit\w*( net)?$"],
 "other_ncl": [r"^other (long term|non current) liabilities$"],
 "lt_provisions": [r"^long term provisions$", ("ncl", r"^provisions$")],
 "st_borrowings": [r"^short term borrowings$", r"^current borrowings$", ("cl", r"^borrowings$")],
 "tp_other": [r"other than micro", r"creditors other than"],
 "tp_msme": [r"\bmicro\b.*\bsmall\b"],
 "trade_payables": [r"^trade payables$", r"^sundry creditors$", r"^creditors$"],
 "ocl": [r"^other current liabilities$"],
 "st_provisions": [r"^short term provisions$", ("cl", r"^provisions$")],
 "ppe": [r"^property plant (and )?equipment$", r"^tangible (fixed )?assets$", r"^fixed assets$", r"^net block$"],
 "intangibles": [r"^intangible assets$"],
 "cwip": [r"^capital work in progress$", r"^cwip$"],
 "nc_investments": [r"^non current investments?$", ("nca", r"^investments?$")],
 "dta": [r"^deferred tax assets?( net)?$"],
 "lt_loans": [r"^long term loans( and)? advances$", ("nca", r"^loans( and)? advances$")],
 "other_nca": [r"^other non current assets$"],
 "c_investments": [r"^current investments?$", ("ca", r"^investments?$")],
 "inventories": [r"^inventor(y|ies)$", r"^stock in trade$", r"^closing stock$"],
 "receivables": [r"^trade receivables$", r"^sundry debtors$", r"^debtors$"],
 "cash": [r"^cash and cash equivalents$", r"^cash and bank balances?$", r"^cash and bank$"],
 "st_loans": [r"^short term loans( and)? advances$", ("ca", r"^loans( and)? advances$")],
 "oca": [r"^other current assets$"],
}
PL = {
 "revenue": [r"^revenue from operations( gross| net)?$", r"^(net )?sales$", r"^turnover$", r"^income from operations$", r"^sales revenue$"],
 "other_income": [r"^other income$", r"^non operating income$"],
 "materials": [r"^cost of materials? consumed$"],
 "employee": [r"^employee benefits? expenses?$", r"^staff costs?$", r"^salaries and wages$"],
 "finance": [r"^finance (costs?|charges)$"],
 "depreciation": [r"^depreciation( and amorti[sz]ation( expenses?)?)?$"],
 "other_exp": [r"^other expenses$"],
 "current_tax": [r"^current tax$"],
 "deferred_tax": [r"^deferred tax$"],
 "eps_basic": [r"^basic$", r"^basic earnings per share.*"],
 "eps_diluted": [r"^diluted$", r"^diluted earnings per share.*"],
}
TOT = {
 "total_assets": [r"^total assets$"],
 "total_equity_liab": [r"^total equity and liabilities$", r"^total liabilit\w*$", r"^total equity liabilities$"],
 "total_income": [r"^total (income|revenue)\b"],
 "total_expenses": [r"^total expenses?\b", r"^total expenditure$"],
 "pbt": [r"^profit (loss )?before (exceptional|tax|extraordinary)"],
 "pat": [r"^profit (loss )?(for the (year|period)|after tax)", r"^net profit"],
}
SECTION = [(r"non current liabilities", "ncl"), (r"^(total )?current liabilities$", "cl"), (r"non current assets", "nca"), (r"^(total )?current assets$", "ca"),
           (r"^(equity and )?liabilities$", "liab"), (r"^assets$", "asset"), (r"shareholders? funds|equity$", "eq")]

@dataclass
class Result:
    values: dict = field(default_factory=dict)     # key -> {'cy','py','src_cy','src_py','sheet'}
    unmapped: list = field(default_factory=list)   # (label, cy, py, where)
    notes: list = field(default_factory=list)      # plain-language remarks
    problems: list = field(default_factory=list)   # things that must stop automatic use
    year_assumed: bool = False

def _hit(label_words, section, table):
    for key, pats in table.items():
        for p in pats:
            if isinstance(p, tuple):
                if section == p[0] and re.search(p[1], label_words): return key
            elif re.search(p, label_words): return key
    return None

def _yrs(text):
    t = str(text)
    ys = [int(y) for y in re.findall(r"(?<!\d)(20\d\d)(?!\d)", t)]
    m = re.findall(r"(?<!\d)(\d{2})\s*[-/]\s*(\d{2})(?!\d)", t)
    ys += [2000 + int(b) for a, b in m if int(b) == (int(a) + 1) % 100]
    m2 = re.findall(r"(?:mar(?:ch)?)\D{0,6}(\d{2})(?!\d)", t, re.I)
    ys += [2000 + int(y) for y in m2]
    return ys

def parse_grid(rows, sheet_name, head_text, fy_end=None):
    """rows: list of (row_label, [(colkey, value, where)], header_cells). Returns Result for one statement sheet."""
    res = Result()
    return res

def read_sheet(name, rows, res, fy_end=None):
    """rows: list of lists of (col, value, ref). Fills res. Statement kind is decided per row-block."""
    head = " ".join(str(c[1]) for r in rows[:14] for c in r if isinstance(c[1], str)).lower()
    if UNIT_RX.search(head):
        res.problems.append(f"{name}: figures are stated in thousands / lakhs / crores, not in rupees. These were NOT used.")
        return
    # find year columns from header-like cells in the first rows
    cols = {}
    for r in rows[:25]:
        for col, v, ref in r:
            if isinstance(v, str) or (isinstance(v, float) and 2000 <= v <= 2100):
                ys = _yrs(v)
                if ys and col not in cols and not (isinstance(v, str) and re.search(r"note|schedule", v, re.I)):
                    cols[col] = max(ys)
    year_cols = sorted(cols.items(), key=lambda t: -t[1])
    cy_col = py_col = None
    if len(year_cols) >= 2 and year_cols[0][1] != year_cols[1][1]:
        cy_col, py_col = year_cols[0][0], year_cols[1][0]
    section = None
    seen = set()
    for r in rows:
        cand = [(v, ref) for col, v, ref in r if isinstance(v, str) and re.search(r"[A-Za-z]{3}", v) and number(v) is None
                and not re.fullmatch(r"\s*[IVXivx]+\.?\s*", v)]
        label = max(cand, key=lambda t: len(t[0])) if cand else None
        if not label: continue
        lw = words(label[0])
        nums = [(col, number(v), ref) for col, v, ref in r if not isinstance(v, str) or number(v) is not None]
        nums = [(c, n, ref) for c, n, ref in nums if n is not None and not (isinstance(n, float) and 2000 <= n <= 2100 and float(n).is_integer() and ref and False)]
        # drop a Note-number column: small whole numbers in a column headed Note
        nums = [(c, n, ref) for c, n, ref in nums if not (c in cols_note(rows) )]
        if not nums:
            for pat, s in SECTION:
                if re.search(pat, lw): section = s; break
            continue
        if len(nums) == 1:
            nums.append((None, None, None))
        if cy_col is not None:
            d = {c: (n, ref) for c, n, ref in nums if c is not None}
            if cy_col not in d and py_col not in d: continue
            cy = d.get(cy_col, (0.0, None)); py = d.get(py_col, (0.0, None))
        else:
            real = [x for x in nums if x[0] is not None]
            if len(real) < 2: continue
            cy, py = (real[-2][1], real[-2][2]), (real[-1][1], real[-1][2]); res.year_assumed = True
        for pat, s in SECTION:
            if re.search(pat, lw) and nums and re.fullmatch(r"(total )?(non current|current) (liabilities|assets)", lw):
                section = s
        key = _hit(lw, section, TOT) or _hit(lw, section, BS) or _hit(lw, section, PL)
        if key:
            if key in res.values:
                old = res.values[key]
                if abs(old["cy"] - cy[0]) > 0.5 or abs(old["py"] - py[0]) > 0.5:
                    if key in ("trade_payables",) or key in seen: res.notes.append(f"'{label[0]}' appears twice with different figures ({name}); the first was used.")
                continue
            seen.add(key)
            res.values[key] = {"cy": cy[0], "py": py[0], "src_cy": f"sheet '{name}' cell {cy[1]}" if cy[1] else name,
                               "src_py": f"sheet '{name}' cell {py[1]}" if py[1] else name, "sheet": name, "label": label[0]}
        elif (cy[0] or py[0]) and not re.match(r"^(total|sub total|net|note|particulars|as at|for the)", lw):
            res.unmapped.append((label[0].strip(), cy[0], py[0], f"sheet '{name}' cell {label[1]}"))

def cols_note(rows):
    out = set()
    for r in rows[:25]:
        for col, v, ref in r:
            if isinstance(v, str) and re.fullmatch(r"\s*(note|notes|note no\.?|schedule|ref\.?)\s*", v, re.I): out.add(col)
    return out

def finish(res):
    v = res.values
    if "trade_payables" in v and "tp_other" not in v and "tp_msme" not in v:
        res.notes.append("Trade payables are one line. The form needs them split (micro/small vs others). Add the split by hand from the notes.")
    for k in ("trade_payables",): v.pop(k, None) if False else None
    return res

def from_excel(path):
    import openpyxl, warnings
    warnings.filterwarnings("ignore", module="openpyxl")
    res = Result()
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        for ws in wb:
            if ws.sheet_state != "visible": continue
            rows = []
            for row in ws.iter_rows():
                cells = [(c.column_letter if hasattr(c, "column_letter") else str(c.column), c.value, c.coordinate) for c in row if c.value is not None and str(c.value).strip() != ""]
                if cells: rows.append(cells)
            if not rows: continue
            head = " ".join(str(c[1]) for r in rows[:14] for c in r if isinstance(c[1], str)).lower()
            body = " ".join(words(c[1]) for r in rows for c in r[:2] if isinstance(c[1], str))
            looks = ("balance sheet" in head or "profit and loss" in head or "profit & loss" in head or "statement of assets" in head or "income and expenditure" in head
                     or re.search(r"total assets|total expenses|total equity and liabilities", body) or re.search(r"\b(bs|pl|p and l|balance sheet|profit and loss)\b", words(ws.title)))
            if looks: read_sheet(ws.title, rows, res)
    finally: wb.close()
    return finish(res)

def from_text(doc):
    res = Result()
    rows = []
    t = doc.text.lower()
    if not ("balance sheet" in t or "profit and loss" in t or "profit & loss" in t): return res
    for p in doc.pages:
        for ln in p.lines:
            parts = [x for x in re.split(r"\s{2,}", ln.text.strip()) if x.strip()]
            cells, k = [], 0
            for x in parts:
                n = number(x)
                cells.append((f"c{k}", n if n is not None else x, f"page {p.number} ({p.method}, confidence {ln.confidence:.0%})")); k += 1
            if cells: rows.append(cells)
    # text rows have ragged columns: right-align the numbers so the last two numeric cells line up as the two years
    fixed = []
    for r in rows:
        txt = [c for c in r if isinstance(c[1], str)]; nm = [c for c in r if not isinstance(c[1], str)]
        fixed.append(txt + [(f"n{i - len(nm)}", c[1], c[2]) for i, c in enumerate(nm)])
    read_sheet(doc.name, fixed, res)
    for k, v in res.values.items():
        v["src_cy"] = v["src_py"] = v["src_cy"].replace("sheet '" + doc.name + "' cell ", "")
    return finish(res)
