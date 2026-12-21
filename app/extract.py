"""Finds figures and report text in the source documents and proposes values for MCA cells.
Every proposal carries its source. Nothing here writes to a form."""
import re, warnings, datetime
from dataclasses import dataclass, asdict
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
warnings.filterwarnings("ignore", module="openpyxl")

@dataclass
class Proposal:
    form: str
    cell: str
    field: str
    current: object
    proposed: object
    source: str
    confidence: str
    status: str = "Pending"      # Pending / Accepted / Rejected / Already correct
    note: str = ""
    reason: str = ""             # reason for change (previous-year figures)

def norm(s):
    return re.sub(r"[^a-z]", "", str(s).lower())

def money(v, places=0):
    q = Decimal(str(v)).quantize(Decimal(1) if places == 0 else Decimal("0.01"), rounding=ROUND_HALF_UP)
    return int(q) if places == 0 else float(q)

def number(v):
    import statements
    return statements.number(v)

# key, AOC-4 row, label shown, patterns matched against the normalised line label, decimals
BS = [
 ("share_capital",204,"Share capital",["sharecapital"],0),
 ("reserves",205,"Reserves and surplus",["reservesandsurplus","reservessurplus"],0),
 ("lt_borrowings",212,"Long term borrowings",["longtermborrowings"],0),
 ("dtl",213,"Deferred tax liabilities (net)",["deferredtaxliabilitesnet","deferredtaxliabilitiesnet"],0),
 ("other_ncl",214,"Other long-term liabilities",["othernoncurrentliabilities","otherlongtermliabilities"],0),
 ("lt_provisions",215,"Long term provisions",["longtermprovisions"],0),
 ("st_borrowings",218,"Short term borrowings",["shorttermborrowings"],0),
 ("tp_msme",220,"Trade payables - micro and small",["duesofmicroandsmallenterprises","totaloutstandingduesofmicroenterprisesandsmallenterprises"],0),
 ("tp_other",221,"Trade payables - others",["duesofcreditorsotherthanmicroandsmallenterprises"],0),
 ("ocl",222,"Other current liabilities",["othercurrentliabilities"],0),
 ("st_provisions",223,"Short term provisions",["shorttermprovisions"],0),
 ("ppe",229,"Property, plant and equipment",["propertyplantandequipment","tangibleassets"],0),
 ("intangibles",231,"Intangible assets",["intangibleassets"],0),
 ("cwip",232,"Capital work-in-progress",["capitalworkinprogress"],0),
 ("nc_investments",234,"Non-current investments",["noncurrentinvestments"],0),
 ("dta",235,"Deferred tax assets (net)",["deferredtaxassetsnet"],0),
 ("lt_loans",236,"Long term loans and advances",["longtermloansadvances","longtermloansandadvances"],0),
 ("other_nca",237,"Other non-current assets",["othernoncurrentassets"],0),
 ("c_investments",239,"Current investments",["currentinvestments"],0),
 ("inventories",240,"Inventories",["inventories"],0),
 ("receivables",241,"Trade receivables",["tradereceivables"],0),
 ("cash",242,"Cash and cash equivalents",["cashandcashequivalents"],0),
 ("st_loans",243,"Short term loans and advances",["shorttermloansandadvances"],0),
 ("oca",244,"Other current assets",["othercurrentassets"],0),
]
PL = [
 ("revenue",None,"Revenue from operations",["revenuefromoperations"],0),
 ("other_income",460,"Other non-operating income",["otherincome"],0),
 ("materials",463,"Cost of materials consumed",["costofmaterialconsumed","costofmaterialsconsumed"],0),
 ("employee",468,"Employee benefit expenses",["employeebenefitsexpenses","employeebenefitexpenses","employeebenefitexpense","employeebenefitsexpense"],0),
 ("finance",473,"Finance cost",["financecharges","financecosts","financecost"],0),
 ("depreciation",474,"Depreciation and amortisation",["depreciationandamortizationexpenses","depreciationandamortisationexpense","depreciationandamortizationexpense"],0),
 ("other_exp",475,"Other expenses",["otherexpenses"],0),
 ("current_tax",483,"Current tax",["currenttax"],0),
 ("deferred_tax",484,"Deferred tax",["deferredtax"],0),
 ("eps_basic",491,"EPS before extraordinary items - basic",["basic"],2),
 ("eps_diluted",492,"EPS before extraordinary items - diluted",["diluted"],2),
]
TOTALS = {"total_income":["totalincomei","totalincome"], "total_expenses":["totalexpensesii","totalexpenses"],
          "pbt":["profitbeforetaxviiviii","profitbeforetax"], "pat":["profitlossfortheperiod","profitaftertax"],
          "total_equity_liab":["totalliabilites","totalliabilities","totalequityandliabilities"], "total_assets":["totalassets"]}

def _match(label, patterns):
    n = norm(label)
    n = re.sub(r"^(iii|ii|iv|i|a|b|c|d|e)(?=(share|reserv|long|def|other|short|dues|prop|intang|cap|non|inven|trade|cash))", "", n)
    return n in patterns

def statements_from_excel(path):
    """Returns {key: {'cy','py','src_cy','src_py'}} from sheets that look like a balance sheet / P&L."""
    wb = openpyxl.load_workbook(path, data_only=True)
    out, units = {}, ""
    for ws in wb:
        if ws.sheet_state != "visible": continue
        head = " ".join(str(v) for r in ws.iter_rows(max_row=8, values_only=True) for v in r if v).lower()
        if "balance sheet" in head: specs = BS
        elif "profit and loss" in head or "profit & loss" in head: specs = PL
        else: continue
        if re.search(r"'000|in thousands|in lakhs|in lacs|in crores", head): units = f"{ws.title}: figures are not in absolute rupees"
        cols = None
        for row in ws.iter_rows():
            yrs = [(c.column, int(y[-1])) for c in row if isinstance(c.value, str) and (y := re.findall(r"20\d\d", c.value)) and ("as at" in c.value.lower() or "ended" in c.value.lower())]
            if len(yrs) >= 2:
                yrs.sort(key=lambda t: -t[1]); cols = (yrs[0][0], yrs[1][0]); break
        if not cols: continue
        for row in ws.iter_rows():
            label = next((c.value for c in row[:4] if isinstance(c.value, str) and len(norm(c.value)) > 3), None)
            if not label: continue
            keys = [(s[0], s[3]) for s in specs] + list(TOTALS.items())
            for key, pats in keys:
                if key not in out and _match(label, pats):
                    a, b = ws.cell(row[0].row, cols[0]), ws.cell(row[0].row, cols[1])
                    out[key] = {"cy": number(a.value) or 0.0, "py": number(b.value) or 0.0,
                                "src_cy": f"sheet '{ws.title}' cell {a.coordinate}", "src_py": f"sheet '{ws.title}' cell {b.coordinate}"}
    wb.close()
    return out, units

def statements_from_text(doc):
    """Lower-confidence figures from PDF / Word / scans. Returns ({key: ...}, units_problem)."""
    out = {}
    t = doc.text.lower()
    units = "figures are stated in thousands / lakhs / crores" if re.search(r"000\]|'000|in thousands|in lakhs|in lacs|in crores", t) else ""
    if not ("balance sheet" in t or "profit and loss" in t): return out, units
    for p in doc.pages:
        for ln in p.lines:
            parts = re.split(r"\s{2,}", ln.text.strip())
            nums = [number(x) for x in parts]
            vals = [n for n in nums if n is not None]
            label = next((x for x, n in zip(parts, nums) if n is None and len(norm(x)) > 3), None)
            if not label or len(vals) < 2: continue
            for key, pats in [(s[0], s[3]) for s in BS + PL]:
                if key not in out and _match(label, pats):
                    out[key] = {"cy": vals[-2], "py": vals[-1], "src_cy": f"page {p.number} ({p.method}, line confidence {ln.confidence:.0%})",
                                "src_py": f"page {p.number} ({p.method}, line confidence {ln.confidence:.0%})"}
    return out, units

def _para(text):
    text = re.sub(r"[ \t]{2,}", " ", text)
    text = re.sub(r"(?<![.:;\n])\n(?!\s*(?:[a-z]\.|[a-z]\)|[ivx]+\.|\d+\.|•))", " ", text)
    return text.strip()

def section(text, start, ends):
    text = "\n".join(l for l in text.splitlines() if not re.match(r"\s*(Email\s*:|No\.\s?\d+,.*\d{6}|BANGALOR.\s*$)", l, re.I))
    m = re.search(start, text, re.I | re.M)
    if not m: return None
    rest = text[m.end():]
    cut = len(rest)
    for e in ends:
        x = re.search(e, rest, re.I | re.M)
        if x: cut = min(cut, x.start())
    s = _para(rest[:cut])
    return s if len(s) > 15 else None

AUDIT_FIELDS = [
 ("B13","Opinion of the auditor", r"^\s*Opinion\s*$", [r"Basis\s*for\s*Opinion"]),
 ("B16","Basis of opinion", r"^\s*Basis\s*for\s*Opinion\s*$", [r"Responsibilities\s*of\s*Management"]),
 ("B36","Responsibilities of management", r"Responsibilities\s*of\s*Management\s*and\s*Those\s*Charged\s*with\s*Governance\s*for\s*the\s*Standalone\s*Financial\s*\n?\s*Statements", [r"Auditor'?s?\s*Responsibilities\s*for"]),
 ("B41","Auditor's responsibilities", r"^\s*Auditor'?s?\s*Responsibilities\s*for\s*the\s*Audit\s*of\s*the\s*Financial\s*Statements\s*$", [r"Report\s*on\s*Other\s*Legal"]),
 ("B46","Other matters as per Rule 11", r"With\s*respect\s*to\s*the\s*other\s*matters\s*to\s*be\s*included", [r"e\)\s*With\s*respect\s*to\s*the\s*matters"]),
 ("B49","Any other matters (Rule 11(g))", r"(?=e\)\s*With\s*respect\s*to\s*the\s*matters)", [r"For\s+\S+.*\n\s*Chartered"]),
 ("B52","Report on other legal and regulatory requirements", r"Report\s*on\s*Other\s*Legal\s*and\s*Regulatory\s*Requirements", [r"^\s*2\.\s*As\s*required"]),
 ("B83","Internal financial controls", r"(?=Since\s*the\s*Company'?s?\s*turnover\s*is\s*less)", [r"^\s*g\.?\s*With\s*respect"]),
]
BOARD_FIELDS = [
 ("B36","Directors' responsibility statement", r"DIRECTORS?'?\s*RESPONSIBILITY\s*STATEMENT:?", [r"MATERIAL\s*CHANGES"]),
 ("B83","State of company's affairs", r"BUSINESS\s*OPERATIONS:?", [r"CHANGE\s*IN\s*THE\s*NATURE"]),
 ("B87","Transfer to reserves", r"TRANSFER\s*TO\s*(GENERAL\s*)?RESERVES:?", [r"DIVIDEND"]),
 ("B92","Dividend", r"^\s*DIVIDEND:?\s*$", [r"EVENTS\s*SUBSEQUENT"]),
 ("B98","Material changes and commitments", r"THE\s*DATE\s*OF\s*THE\s*REPORT\s*$", [r"PARTICULARS\s*OF\s*CONSERVATION"]),
 ("B156","Technology absorption", r"TECHNOLOGY\s*ABSORPTION:?", [r"C\.\s*FOREIGN", r"FOREIGN\s*EXCHANGE"]),
 ("B158","Energy conservation", r"^\s*(A\.)?\s*CONSERVATION\s*OF\s*ENERGY:?", [r"(B\.)?\s*TECHNOLOGY\s*ABSORPTION"]),
 ("B173","Internal financial controls", r"INTERNAL\s*FINANCIAL\s*CONTROLS:?", [r"WEBLINK"]),
 ("B186","Change in nature of business", r"CHANGE\s*IN\s*THE\s*NATURE\s*OF\s*COMPANY.?S?\s*BUSINESS:?", [r"SHARE\s*CAPITAL"]),
 ("B228","Maternity Benefit Act statement", r"MATERNITY\s*BENEFIT\s*ACT[,.]?\s*1961:?", [r"MAINTENANCE\s*OF\s*COST"]),
]

def find_dates(text):
    out = []
    months = "january february march april may june july august september october november december".split()
    for d, m, y in re.findall(r"(\d{1,2})\s*(?:st|nd|rd|th)?\s*(" + "|".join(months) + r")[,\s]*(20\d\d)", text, re.I):
        try: out.append(datetime.date(int(y), months.index(m.lower()) + 1, int(d)))
        except ValueError: pass
    return out

def form_kind(path):
    """Identify an uploaded MCA template by what is inside it, not by its file name."""
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        if "FORM" not in wb.sheetnames: return None
        txt = " ".join(str(v) for r in wb["FORM"].iter_rows(max_row=60, max_col=20, values_only=True) for v in r if v)
    finally: wb.close()
    if "Extract of Auditor" in txt: return "e-Auditor"
    if "Form No. AOC-4" in txt: return "AOC-4"
    if "Disclosures with regard to Meetings of the Board" in txt: return "e-Director"
    return None

def propose(forms, docs, statements, stmt_conf, log):
    props = []
    sheets = {k: openpyxl.load_workbook(p)["FORM"] for k, p in forms.items()}
    def add(form, cell, label, value, source, conf, note=""):
        if form not in sheets or value is None: return
        cur = sheets[form][cell].value
        cur = "" if cur is None else cur
        same = str(cur) == str(value) or (number(cur) is not None and number(value) is not None and abs(number(cur) - number(value)) < 0.005)
        if isinstance(value, str) and isinstance(cur, str): same = norm(cur) == norm(value) and re.findall(r"\d", cur) == re.findall(r"\d", value)
        if cur == "" and value == 0: same = True
        props.append(Proposal(form, cell, label, cur, value, source, conf, "Already correct" if same else "Pending", note))
    for key, row, label, _, places in BS + PL:
        if row and key in statements:
            s = statements[key]
            add("AOC-4", f"G{row}", f"{label} (current year)", money(s["cy"], places), s["src_cy"], stmt_conf)
            add("AOC-4", f"J{row}", f"{label} (previous year)", money(s["py"], places), s["src_py"], stmt_conf,
                "Previous-year figure. Changing it needs a reason for MCA." )
    # Items the financial statements do not list (nil) are entered as 0 with a remark in MCA's reason column.
    bs_read = any(k in statements for k, *_ in BS); pl_read = any(k in statements for k, *_ in PL)
    for table, tag, read in ((BS, "bs", bs_read), (PL, "pl", pl_read)):
        if not read: continue
        for key, row, label, _, places in table:
            if not row or key in statements: continue
            if key in ("tp_msme", "tp_other") and "trade_payables" in statements: continue
            ws = sheets["AOC-4"] if "AOC-4" in sheets else None
            for col, yr, txt in (("G", "current year", f"0 fy current nt {tag}"), ("J", "previous year", f"0 py nt {tag}")):
                cur = ws[f"{col}{row}"].value if ws is not None else None
                if cur not in (None, "") and number(cur) not in (None, 0.0): continue   # form already holds a real figure: leave it to the person
                props.append(Proposal("AOC-4", f"{col}{row}", f"{label} ({yr}) - not in the financial statements", "" if cur is None else cur, 0,
                                      "Not listed in the financial statements (taken as nil)", "Not found - nil", "Pending",
                                      "This line is not in the uploaded statements. It is entered as 0 and the remark is written in the reason column. Accept only if the line really is nil.", txt))
    for d in docs:
        if d.category != "reports": continue
        t = d.text
        head = t[:1500].lower().replace(" ", "")
        ocr = any(p.method == "OCR" for p in d.pages)
        conf = "Check wording (OCR)" if ocr else "High"
        if "independentauditor" in head and "financialstatementsandindependent" not in head:
            log("info", f"{d.name}: recognised as the Auditor's Report")
            for cell, label, start, ends in AUDIT_FIELDS:
                txt, note = section(t, start, ends), ""
                if txt and re.search(r"MEM\s*NO", txt, re.I):
                    note = "A rubber stamp overlaps this text in the scan, so words or whole lines may be missing. Compare with the signed report before accepting."
                add("e-Auditor", cell, label, txt, d.name, "Possibly incomplete" if note else conf, note)
        elif "board" in head and "report" in head and "section134" in head:
            log("info", f"{d.name}: recognised as the Board's Report")
            for cell, label, start, ends in BOARD_FIELDS:
                add("e-Director", cell, label, section(t, start, ends), d.name, conf)
            sec = section(t, r"DETAILS\s*OF\s*BOARD\s*MEETINGS:?", [r"GENERAL\s*MEETING"])
            if sec:
                dates = sorted(set(find_dates(sec)))
                for i, dt in enumerate(dates[:4]):
                    add("e-Director", f"C{21+i}", f"Board meeting {i+1} date", dt.strftime("%d/%m/%Y"), d.name, conf)
    if "e-Director" in sheets and "AOC-4" in sheets:
        a, e = sheets["AOC-4"]["C629"].value, sheets["e-Director"]["C250"].value
        if a and e and a != e:
            add("e-Director", "C250", "Date of Board resolution authorising signature", a, "AOC-4 cell C629 (same declaration)", "Confirm",
                f"AOC-4 says {a} but e-Director says {e}. Check the Board resolution before accepting.")
    if "AOC-4" in sheets and "st_borrowings" in statements:
        ws = sheets["AOC-4"]
        vals = [number(ws[f"G{r}"].value) or 0 for r in (272,273,274,276,277)]
        bs = money(statements["st_borrowings"]["cy"])
        if abs(sum(vals) - bs) > 2:
            props.append(Proposal("AOC-4","G277","Short-term borrowings break-up: other loans and advances", ws["G277"].value, 0, "Break-up does not agree with Balance Sheet", "Confirm",
                                  note=f"Break-up totals {sum(vals):,.0f} but the Balance Sheet shows {bs:,}. Review G272-G277 and put each loan in the right row."))
    return props

# Words that must appear in the AOC-4 template next to each row we write to. If the template is a different
# version (rows moved), the row is NOT filled and the problem is reported, instead of putting figures on the wrong line.
ROW_WORDS = {204:"share capital",205:"reserves",212:"long term borrowings",213:"deferred tax liab",214:"other long",215:"long term provisions",
 218:"short term borrowings",220:"micro",221:"other than micro",222:"other current liabilities",223:"short term provisions",229:"property",
 231:"intangible",232:"capital work",234:"non-current investments",235:"deferred tax assets",236:"long term loans",237:"other non-current assets",
 239:"current investments",240:"inventories",241:"trade receivables",242:"cash and cash",243:"short term loans",244:"other current assets",
 460:"other non-operating income",463:"cost of materials",468:"employee benefit",473:"finance cost",474:"depreciation",475:"other expenses",
 483:"current tax",484:"deferred tax",491:"basic",492:"diluted"}

def check_aoc4_rows(path):
    """Returns the set of rows whose label in the uploaded AOC-4 template does not match what this app expects."""
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb["FORM"] if "FORM" in wb.sheetnames else wb[wb.sheetnames[0]]
    text = {}
    for r in ws.iter_rows(min_row=190, max_row=500, max_col=5):
        for c in r:
            if isinstance(c.value, str): text[c.row] = text.get(c.row, "") + " " + re.sub(r"\s+", " ", c.value.lower().replace("-", " "))
    wb.close()
    return {row for row, w in ROW_WORDS.items() if w.replace("-", " ") not in text.get(row, "")}
