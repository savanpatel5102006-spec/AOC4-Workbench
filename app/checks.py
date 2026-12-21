"""Validation. Each finding is CRITICAL (blocks final files until a named person resolves it), WARNING or OK."""
import re, warnings
from dataclasses import dataclass
import openpyxl
from extract import number, norm, find_dates
import spelling

@dataclass
class Finding:
    level: str
    area: str
    title: str
    detail: str
    source: str
    approved_by: str = ""
    approval_note: str = ""
    @property
    def key(self):
        return f"{self.area}|{self.title}|{self.detail}"

def rs(x):
    s = f"{abs(x):,.0f}".replace(",", "")
    head, tail = s[:-3], s[-3:]
    if head:
        head = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", head); s = head + "," + tail
    return ("-" if x < -0.5 else "") + "Rs " + s

def trial_balances(path):
    """Tally-style trial balance sheets (including hidden ones): {sheet: {'rows':{name:(open, close)}, 'dr':, 'cr':}}"""
    out = {}
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb:
        rows = list(ws.iter_rows(values_only=True))
        if not any(r and any(str(v).strip().lower() == "trial balance" for v in r if v) for r in rows[:12]): continue
        tb = {"rows": {}, "dr": None, "cr": None}
        for r in rows:
            if not r or not isinstance(r[0], str) or len(r) < 5: continue
            name = " ".join(r[0].split())
            if name.lower() == "grand total": tb["dr"], tb["cr"] = number(r[2]), number(r[3])
            elif number(r[1]) is not None or number(r[4]) is not None:
                tb["rows"][name] = (number(r[1]) or 0.0, number(r[4]) or 0.0)
        out[ws.title] = tb
    wb.close()
    return out

def run(forms, docs, st, units, props, master_docs):
    F = []
    def add(*a): F.append(Finding(*a))
    accepted = {(p.form, p.cell): p.proposed for p in props if p.status == "Accepted"}
    sheets = {k: openpyxl.load_workbook(p)["FORM"] for k, p in forms.items()}
    def val(form, cell):
        if (form, cell) in accepted: return accepted[(form, cell)]
        return sheets[form][cell].value if form in sheets else None
    def num(form, cell): return number(val(form, cell)) or 0.0
    if not forms: add("CRITICAL","Files","No MCA form uploaded","Upload at least one MCA Excel template.","")
    for u in units: add("CRITICAL","Figures","Source figures are not in absolute rupees", u + ". MCA needs absolute rupees, so these figures were NOT proposed. Upload the Excel financials in rupees.","")
    reconc = []
    # ---- statement arithmetic
    for yr, lab in (("cy","Current year"),("py","Previous year")):
        g = lambda k: st.get(k, {}).get(yr, 0.0)
        def compare(title, a, b, tol=2):
            ok = abs(a-b) <= tol
            reconc.append((lab, title, a, b, a-b, "Agrees" if ok else "DIFFERS"))
            if not ok: add("CRITICAL","Arithmetic",f"{lab}: {title}",f"{rs(a)} against {rs(b)}. Difference {rs(a-b)}.","Client financial statements")
        if "total_assets" in st and "total_equity_liab" in st: compare("Balance Sheet totals agree", g("total_assets"), g("total_equity_liab"))
        if "total_assets" in st and "cash" in st:
            compare("Asset lines add up to total assets", sum(g(k) for k in ["ppe","intangibles","cwip","nc_investments","dta","lt_loans","other_nca","c_investments","inventories","receivables","cash","st_loans","oca"]), g("total_assets"))
        if "pbt" in st and "total_income" in st and "total_expenses" in st: compare("Income less expenses equals profit before tax", g("total_income")-g("total_expenses"), g("pbt"))
        if "pat" in st and "pbt" in st: compare("Profit before tax less tax equals profit after tax", g("pbt")-g("current_tax")-g("deferred_tax"), g("pat"))
    if not st: add("WARNING","Figures","No Balance Sheet or P&L figures were recognised","Upload the client's financials in Excel, or enter figures through Review > Add a value.","")
    # ---- form against statements (after accepted changes)
    if "AOC-4" in sheets and st:
        from extract import BS, PL
        for key,row,label,_,places in BS+PL:
            if row and key in st:
                for col,yr,lab in (("G","cy","current"),("J","py","previous")):
                    fv, sv = num("AOC-4",f"{col}{row}"), st[key][yr]
                    if abs(fv-sv) > 1:
                        add("CRITICAL","AOC-4",f"{label} ({lab} year) differs from the financial statements",f"Form {col}{row} shows {rs(fv)}; statements show {rs(sv)}.",st[key]["src_"+yr])
        if "revenue" in st:
            for col,yr in (("G","cy"),("J","py")):
                tot = sum(num("AOC-4",f"{col}{r}") for r in (449,450,451,453,454,455))
                if abs(tot-st["revenue"][yr])>2: add("CRITICAL","AOC-4","Revenue rows do not add up to revenue in the P&L",f"Rows {col}449-{col}455 total {rs(tot)}; P&L shows {rs(st['revenue'][yr])}.",st["revenue"]["src_"+yr])
            add("WARNING","AOC-4","Confirm the revenue classification","Check that revenue sits in the correct row: manufactured (449), traded (450) or services (451). This is a professional decision; the app does not choose it.","AOC-4 rows 449-455")
            add("WARNING","AOC-4","Confirm the product / service code","Check the NIC / NPCS code and description in row 543 against what the company actually sells.","AOC-4 row 543")
    if "AOC-4" in sheets:
        for name, rows, total_row in (("Long-term borrowings",(252,254,255,256,257,258,260,262),212),("Short-term borrowings",(272,273,274,276,277),218),("Trade receivables",(321,322,323),241)):
            for col,lab in (("G","current"),("J","previous")):
                a = sum(num("AOC-4",f"{col}{r}") for r in rows)
                if name=="Trade receivables": a -= num("AOC-4",f"{col}325")
                b = num("AOC-4",f"{col}{total_row}")
                if abs(a-b)>2: add("CRITICAL","AOC-4",f"{name} break-up does not agree with the Balance Sheet ({lab} year)",f"Break-up rows total {rs(a)}; Balance Sheet row {total_row} shows {rs(b)}.","AOC-4")
    # ---- trial balances
    tbs = {}
    for d in docs:
        if d.category=="financials" and d.kind=="excel": tbs.update(trial_balances(d.path))
    for n,tb in tbs.items():
        if tb["dr"] is not None and tb["cr"] is not None:
            ok = abs(tb["dr"]-tb["cr"])<1
            reconc.append(("Trial balance",f"{n}: debits equal credits",tb["dr"],tb["cr"],tb["dr"]-tb["cr"],"Agrees" if ok else "DIFFERS"))
            if not ok: add("CRITICAL","Trial balance",f"{n}: debits and credits differ",f"Difference {rs(tb['dr']-tb['cr'])}.",n)
    def fy(n):
        m = re.search(r"(\d{2})\D+(\d{2})\s*$", n); return int(m.group(2)) if m else 0
    order = sorted(tbs, key=fy)
    for a,b in zip(order, order[1:]):
        if fy(b)-fy(a)!=1: continue
        for led in ["Sundry Creditors","Sundry Debtors","Fixed Assets","Cash-in-Hand","Bank Accounts","TDS Receivable"]:
            if led in tbs[a]["rows"] and led in tbs[b]["rows"]:
                c, o = abs(tbs[a]["rows"][led][1]), abs(tbs[b]["rows"][led][0])
                ok = abs(c-o)<2
                reconc.append(("Opening / closing",f"{led}: closing in {a} against opening in {b}",c,o,c-o,"Agrees" if ok else "DIFFERS"))
                if not ok: add("CRITICAL","Opening balances",f"{led}: last year's closing is not this year's opening",f"{a} closes at {rs(c)}; {b} opens at {rs(o)}. Difference {rs(c-o)}.",f"{a} / {b}")
    if order:
        last = tbs[order[-1]]["rows"]
        for led,key,label in (("Opening Stock","inventories","Inventories"),("Reserves & Surplus","reserves","Reserves and surplus")):
            if led in last and key in st:
                o, p = abs(last[led][0]), st[key]["py"]
                ok = abs(o-p)<2
                reconc.append(("Comparatives",f"{label}: previous-year column against {order[-1]} opening",p,o,p-o,"Agrees" if ok else "DIFFERS"))
                if not ok: add("CRITICAL","Previous year",f"{label}: previous-year figure does not match this year's opening balance",f"Previous-year column shows {rs(p)}; {order[-1]} opens at {rs(o)}. Difference {rs(p-o)}. The auditor should decide on restatement, disclosure and the reason for change.",f"{st[key]['src_py']} / {order[-1]} '{led}'")
        t = sum(v[1] for k,v in last.items() if re.search(r"income\s*tax\s*exp",k,re.I))
        if t: add("CRITICAL","Tax","Income tax appears to be booked as an ordinary expense",f"{rs(t)} is in an expense ledger. Current tax in the P&L shows {rs(st.get('current_tax',{}).get('cy',0))}. Auditor to confirm classification.",order[-1])
        for k,v in last.items():
            if re.search(r"loans? .*advances.*asset",k,re.I) and v[1]:
                add("WARNING","Related parties","Loans and advances given - check for loans to directors",f"'{k}' closes at {rs(abs(v[1]))}. Check Section 185 / 186 and the related disclosures.",order[-1])
    # ---- documents
    alltext = {d.name:d.text for d in docs if d.category=="reports"}
    def find_doc(pattern):
        return [(n,t) for n,t in alltext.items() if re.search(pattern,t[:1500],re.I)]
    audit = [(n,t) for n,t in find_doc(r"INDEPENDENT\s*AUDITOR") if "Basis" in t]
    board = find_doc(r"BOARDS?.?\s*REPORT")
    board = [(n,t) for n,t in board if "134" in t[:1500]]
    for n,t in audit:
        if re.search(r"unable\s+to\s+comment|did\s+not\s+have\s+a\s+feature|qualified\s+opinion|adverse\s+opinion|disclaimer\s+of\s+opinion",t,re.I):
            add("CRITICAL","Auditor's report","Possible qualification or adverse remark",f"The report contains remark wording (for example on audit trail). e-Auditor cell J27 shows {val('e-Auditor','J27')} qualifications/remarks. Auditor to decide how it is reported.",n)
    for n,t in board:
        flat = " ".join(t.split())
        emp = st.get("employee",{}).get("cy",0)
        if emp and re.search(r"does\s*not\s*have\s*any\s*employees",flat,re.I):
            add("CRITICAL","Board's report","Report says there are no employees, but there are employee costs",f"Employee benefit expense is {rs(emp)}.",n)
        if re.search(r"not done any transactions with related parties",flat,re.I):
            add("WARNING","Related parties","Board's report says there are no related-party transactions","Confirm against director salaries, director loans and the trial balance.",n)
        if re.search(r"has not given any loans",flat,re.I):
            add("WARNING","Related parties","Board's report says no loans were given","Confirm against short-term loans and advances, including any loan to a director.",n)
    agm = None
    for n,t in find_doc(r"\bNOTICE\b"):
        h = re.search(r"held\s*on(.{0,120})", t, re.I | re.S)
        ds = find_dates(h.group(1).replace("Day of", "").replace("Dayof", "")) if h else []
        if ds: agm = ds[0]; break
    for n,t in alltext.items():
        if re.search(r"Consent\s*for\s*shorter\s*notice",t,re.I) and agm:
            for d_,m_,y_ in re.findall(r"Date\s*:\s*(\d{2})[.\-/](\d{2})[.\-/](20\d\d)",t):
                if int(y_)!=agm.year: add("CRITICAL","Consent",f"A consent is dated {d_}.{m_}.{y_}",f"The AGM is on {agm:%d.%m.%Y}. Check the date, and check that every consent is signed (the app cannot verify signatures).",n)
    cins = {}
    for d in docs:
        for c in set(re.findall(r"[LU]\d{5}[A-Z]{2}\d{4}[A-Z]{3}\d{6}",d.text)): cins.setdefault(c,set()).add(d.name)
    if len(cins)>1: add("CRITICAL","Company","More than one CIN found","; ".join(f"{c} in {', '.join(sorted(v))}" for c,v in cins.items()),"")
    form_cin = str(val("AOC-4","B18") or "")
    if form_cin and cins and form_cin not in cins: add("CRITICAL","Company","CIN in AOC-4 is not the CIN in the documents",form_cin,"AOC-4 B18")
    names = {}
    for n,t in alltext.items():
        for m in re.finditer(r"\b(A[nr]u[np]\s?prakash\s+H\w+|Swath?i\s+Ra\w+)",t,re.I):
            names.setdefault(" ".join(m.group(1).split()).title(),set()).add(n)
    for n,t in alltext.items():   # any director named beside a DIN
        for din in set(re.findall(r"DIN\s*(?:Number)?\s*:?\s*(\d{8})",t)):
            names.setdefault(f"DIN {din}",set()).add(n)
    spell = [k for k in names if not k.startswith("DIN")]
    import difflib
    for i,a in enumerate(spell):
        for b in spell[i+1:]:
            if a!=b and difflib.SequenceMatcher(None,a,b).ratio()>0.8:
                add("WARNING","Names","A name may be spelled two ways",f"'{a}' ({', '.join(sorted(names[a]))}) and '{b}' ({', '.join(sorted(names[b]))}). Compare with MCA master data.","")
    # ---- master data
    if master_docs and "AOC-4" in sheets:
        mt = norm(" ".join(d.text for d in master_docs))
        for cell,label in (("B18","CIN"),("B22","Company name")):
            v = sheets["AOC-4"][cell].value
            if v:
                ok = norm(v) in mt and (label!="CIN" or str(v) in " ".join(d.text for d in master_docs))
                add("OK" if ok else "CRITICAL","MCA master data",f"{label} {'matches' if ok else 'does not match'} master data",str(v),f"AOC-4 {cell}")
        cap = sheets["AOC-4"]["G18"].value
        digits = re.sub(r"[,\s]",""," ".join(d.text for d in master_docs))
        if cap:
            ok = str(cap) in digits
            add("OK" if ok else "WARNING","MCA master data",f"Authorised capital {'matches' if ok else 'was not found in'} master data",str(cap),"AOC-4 G18")
    elif not master_docs: add("WARNING","MCA master data","No MCA master data uploaded","Company particulars and directors have not been compared with MCA records.","")
    # ---- previous-year changes need a reason
    for p in props:
        if p.form=="AOC-4" and p.status=="Accepted" and re.fullmatch(r"J\d+",p.cell) and str(p.current) not in ("","None") and not p.reason.strip():
            add("CRITICAL","Previous year",f"Reason for change is missing for {p.cell}",p.field,"Review")
    # ---- text already in the forms
    for form,ws in sheets.items():
        for row in ws.iter_rows(max_col=25):
            for c in row:
                v = val(form,c.coordinate)
                if isinstance(v,str) and len(v)>25 and not c.protection.locked:
                    hits = [s for s in spelling.suggestions(v) if s[5]=="known OCR confusion"]
                    if hits: add("WARNING","Form text",f"{form} {c.coordinate} may contain OCR mistakes",", ".join(f"{h[2]} -> {h[3]}" for h in hits[:6]),f"{form} {c.coordinate}")
    h23 = val("e-Auditor","H23")
    if isinstance(h23,str) and re.search(r"Board\s*o[ft]\s*Directors\s*is\s*responsible",h23,re.I):
        add("WARNING","Form text","e-Auditor: management responsibility text seems to be in the wrong box","H23 is 'Other information', but it contains the management responsibility paragraph, which belongs in B36. Check both boxes.","e-Auditor H23")
    seen, out = set(), []
    for f in F:
        if f.key not in seen: seen.add(f.key); out.append(f)
    return out, reconc
