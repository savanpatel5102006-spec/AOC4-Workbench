"""AUTHORSHIP: Savan Kumar Patel <savanpatel5102006@gmail.com>. One client job: files in, proposals, findings, filled forms, reports. The screen calls this; it has no GUI code."""
import os, re, shutil, zipfile, datetime
from dataclasses import dataclass, asdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import reader, extract, checks, filler, spelling, statements

CATEGORIES = [("forms","MCA forms"),("financials","Client financials"),("master","MCA master data"),("reports","Reports")]
MODES = {"PDF": {".pdf"} | reader.IMAGE_EXT, "Word": {".docx",".doc"}, "Mixed": None}

@dataclass
class OcrItem:
    prop: object
    original: str
    suggestion: str
    confidence: str
    context: str
    why: str
    status: str = "Pending"
    final: str = ""

class Job:
    def __init__(self, root, log=lambda lvl,msg: print(lvl.upper(), msg), progress=lambda x: None):
        self.root, self.log, self.progress = root, log, progress
        self.files = {k: [] for k,_ in CATEGORIES}
        self.reset()

    def new_company(self):
        """Forget everything: uploaded files, readings, decisions. Nothing from the previous company can carry over."""
        self.files = {k: [] for k, _ in CATEGORIES}
        self.reset()

    def reset(self):
        self.folder = None; self.forms = {}; self.docs = []; self.props = []; self.ocr = []
        self.findings = []; self.reconc = []; self.units = []; self.statements = {}; self.outputs = []; self.changes = []; self.errors = []

    def process(self, mode="Mixed", ocr_mode="Auto"):
        self.reset()
        stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S_%f")[:-4]
        self.folder = os.path.join(self.root, "Jobs", "Job_" + stamp)
        todo = [(c,p) for c,ps in self.files.items() for p in ps]
        if not todo: raise ValueError("No files have been uploaded yet.")
        for i,(cat,path) in enumerate(todo):
            name = os.path.basename(path); ext = os.path.splitext(path)[1].lower()
            self.progress(100*i/len(todo))
            if cat in ("reports","master") and MODES[mode] is not None and ext not in MODES[mode]:
                self.log("warn", f"{name}: skipped, because document type is set to {mode}. Choose Mixed to read every type."); continue
            try:
                mb = os.path.getsize(path) / 1048576
                if mb > 150: raise ValueError(f"The file is {mb:.0f} MB, which is too large to read safely. Split it or reduce its size, then upload again.")
                if mb > 25: self.log("warn", f"{name} is large ({mb:.0f} MB). Reading it will take longer than usual - please keep waiting, the app has not frozen.")
                dest = os.path.join(self.folder, "1_Originals_backup", cat); os.makedirs(dest, exist_ok=True)
                copy = os.path.join(dest, name)
                if os.path.exists(copy): copy = os.path.join(dest, f"{i}_{name}")
                shutil.copy2(path, copy)
                if cat == "forms":
                    kind = extract.form_kind(copy)
                    if not kind: raise ValueError("This workbook is not a recognised AOC-4, e-Auditor or e-Director template.")
                    if kind in self.forms: raise ValueError(f"Two {kind} templates were uploaded. Keep only one.")
                    self.forms[kind] = copy; self.log("ok", f"{name}: MCA {kind} template"); continue
                self.log("info", f"Reading {name} ...")
                d = reader.read(copy, cat, ocr_mode, lambda m: self.log("info", "   " + m))
                self.docs.append(d)
                empty = [p.number for p in d.pages if not p.lines]
                if empty: self.log("warn", f"{name}: no text found on page(s) {empty}. Open them and check by eye.")
                low = [p.number for p in d.pages if p.method=="OCR" and p.lines and sum(l.confidence for l in p.lines)/len(p.lines) < 0.85]
                if low: self.log("warn", f"{name}: poor scan quality on page(s) {low}. Check this text carefully.")
                self.log("ok", f"{name}: {len(d.pages)} page(s) / sheet(s) read")
            except Exception as e:
                self.errors.append(f"{name}: {e}"); self.log("error", f"{name}: {e}")
        try: import ocrworker; ocrworker.shutdown()
        except Exception: pass
        conf = "High"
        self.stmt_notes = []
        for d in self.docs:
            if d.category=="financials" and d.kind=="excel":
                try: r = statements.from_excel(d.path)
                except Exception as e:
                    self.errors.append(f"{d.name}: could not read financial statements - {e}"); self.log("error", f"{d.name}: could not read financial statements - {e}"); continue
                self._take(d.name, r)
        if not self.statements:
            for d in self.docs:
                if d.category=="financials" and d.kind!="excel":
                    try: r = statements.from_text(d)
                    except Exception as e:
                        self.errors.append(f"{d.name}: {e}"); continue
                    self._take(d.name, r)
                    if r.values: conf = "Check against document"
        self.log("info", f"{len(self.statements)} financial statement lines recognised")
        self.props = extract.propose(self.forms, self.docs, self.statements, conf, self.log)
        self.bad_rows = set()
        if "AOC-4" in self.forms:
            try: self.bad_rows = extract.check_aoc4_rows(self.forms["AOC-4"])
            except Exception as e: self.errors.append(f"AOC-4 template could not be checked: {e}")
        if self.bad_rows:
            skipped = [p for p in self.props if p.form=="AOC-4" and int(re.sub(r"\D","",p.cell)) in self.bad_rows]
            self.props = [p for p in self.props if p not in skipped]
            msg = (f"This AOC-4 template is not laid out as expected: row(s) {sorted(self.bad_rows)} have different labels. "
                   f"{len(skipped)} figure(s) for those rows were NOT filled. Use 'Add a value by hand' for them after checking the form.")
            self.errors.append(msg); self.log("error", msg)
        self._ocr_items()
        self.validate()
        self.progress(100)

    def _take(self, name, r):
        for p in r.problems: self.units.append(f"{name} - {p}"); self.log("error", p)
        if r.problems and not r.values: return
        for n in r.notes: self.log("warn", f"{name}: {n}")
        if r.year_assumed: self.log("warn", f"{name}: could not find the year headings, so the LEFT figure column was taken as the current year and the right one as the previous year. Check this on the Review tab.")
        if r.unmapped: self.log("info", f"{name}: {len(r.unmapped)} line(s) not matched to any AOC-4 row (they are listed in the Issues tab if they carry amounts)")
        v = r.values
        for a, b, what in (("total_assets","total_equity_liab","Total assets and total equity and liabilities"),):
            for yr in ("cy","py"):
                if a in v and b in v and abs(v[a][yr]-v[b][yr]) > 1:
                    msg = f"{name}: {what} do not agree for the {'current' if yr=='cy' else 'previous'} year ({v[a][yr]:,.2f} vs {v[b][yr]:,.2f}). Nothing from this file was used."
                    self.errors.append(msg); self.log("error", msg); return
        if not any(k in v for k in ("total_assets","total_equity_liab")):
            self.log("warn", f"{name}: no balance-sheet totals found, so the figures could not be proved to balance.")
        for k, x in v.items(): self.statements.setdefault(k, x)

    def _ocr_items(self):
        self.ocr = []
        have = {(p.form,p.cell) for p in self.props}
        for form,path in self.forms.items():      # also proofread text that is already in the templates
            ws = openpyxl.load_workbook(path)["FORM"]
            for row in ws.iter_rows(max_col=25):
                for c in row:
                    if isinstance(c.value,str) and len(c.value)>25 and not c.protection.locked and not c.value.startswith("=") and (form,c.coordinate) not in have:
                        if any(s[5]=="known OCR confusion" for s in spelling.suggestions(c.value)):
                            self.props.append(extract.Proposal(form,c.coordinate,"Text already in the form",c.value,c.value,"MCA form as uploaded","Proofread","Pending","This text was already in the form and looks like it has OCR mistakes."))
        for p in self.props:
            if isinstance(p.proposed,str) and p.status=="Pending":
                for s,e,orig,sug,conf,why in spelling.suggestions(p.proposed):
                    ctx = p.proposed[max(0,s-45):e+45].replace("\n"," ")
                    self.ocr.append(OcrItem(p,orig,sug,conf,ctx,why))

    def decide_ocr(self, item, accept, manual=None):
        if item.status in ("Accepted","Edited"): raise ValueError("This correction was already applied. Edit the field in Review fields if it needs another change.")
        if not accept: item.status = "Rejected"; return
        new = manual if manual is not None else item.suggestion
        pat = r"(?<![\w'-])" + re.escape(item.original) + r"(?![\w'-])"
        text = str(item.prop.proposed)
        hits = list(re.finditer(pat, text))
        if not hits: raise ValueError("That word is no longer in the text. It may have been edited already.")
        anchor = text.replace("\n"," ").find(item.context)
        m = min(hits, key=lambda h: abs(h.start() - (anchor + item.context.find(item.original) if anchor>=0 else 0)))
        item.prop.proposed = text[:m.start()] + new + text[m.end():]
        item.status = "Edited" if manual is not None else "Accepted"; item.final = new
        if item.prop.status == "Already correct": item.prop.status = "Pending"

    def add_manual(self, form, cell, value, source, reason=""):
        cell = cell.strip().upper()
        if form not in self.forms: raise ValueError(f"No {form} template is loaded.")
        if not re.fullmatch(r"[A-Z]+[1-9]\d*", cell): raise ValueError("Type a cell reference such as G205.")
        ws = openpyxl.load_workbook(self.forms[form])["FORM"]
        bad = filler.check_target(ws, cell) or filler.check_value(ws, cell, value)
        if bad: raise ValueError(bad)
        if not source.strip(): raise ValueError("Say where this value comes from (document and page).")
        self.props = [p for p in self.props if (p.form,p.cell)!=(form,cell)]
        cur = ws[cell].value
        p = extract.Proposal(form,cell,"Entered by hand","" if cur is None else cur,value,source,"Manual","Accepted","",reason)
        self.props.append(p); return p

    def validate(self):
        old = {f.key:(f.approved_by,f.approval_note) for f in self.findings}
        self.findings, self.reconc = checks.run(self.forms, self.docs, self.statements, self.units, self.props, [d for d in self.docs if d.category=="master"])
        for e in self.errors: self.findings.insert(0, checks.Finding("CRITICAL","Files","A file could not be read",e,""))
        for f in self.findings:
            if f.key in old: f.approved_by, f.approval_note = old[f.key]
        return self.findings

    def blockers(self):
        b = [f"{f.area}: {f.title}" for f in self.findings if f.level=="CRITICAL" and not f.approved_by]
        n = sum(p.status=="Pending" for p in self.props)
        if n: b.append(f"{n} field(s) in Review have not been accepted or rejected")
        return b

    def fill(self):
        if not self.forms: raise ValueError("Upload the MCA forms and click Process first.")
        self.validate()
        draft = bool(self.blockers())
        out = os.path.join(self.folder, "2_Output")
        if os.path.isdir(out):   # keep every earlier version
            n = 1
            while os.path.exists(f"{out}_previous_{n}"): n += 1
            os.rename(out, f"{out}_previous_{n}")
        os.makedirs(out)
        self.outputs = []; self.changes = []
        for form,path in self.forms.items():
            vals = {}; remarks = {}
            ws = openpyxl.load_workbook(path)["FORM"]
            for p in self.props:
                if p.form==form and p.status=="Accepted":
                    vals[p.cell] = p.proposed
                    self.changes.append((form,p.cell,p.field,p.current,p.proposed,p.source,p.reason))
                    if form=="AOC-4" and p.reason.strip() and re.fullmatch(r"[GJ]\d+",p.cell) and (p.cell[0]=="J" or p.confidence=="Not found - nil"):
                        remarks.setdefault("M"+p.cell[1:], []).append(p.reason.strip())
            for rc, parts in remarks.items():
                text = " and ".join(parts)[:250]
                bad = filler.check_target(ws, rc)
                if bad: self.log("warn", f"Reason for row {rc[1:]} could not be placed automatically ({bad}) It is in the change log; type it into the form by hand.")
                else:
                    vals[rc] = text; self.changes.append((form,rc,"Reason for change / remark",ws[rc].value,text,"",""))
            name = os.path.basename(path)
            target = os.path.join(out, ("DRAFT_" if draft else "") + name)
            for line in filler.fill(path, target, vals): self.log("ok", f"{form}: {line}")
            self.outputs.append(target)
        self.outputs += self.reports(out, draft)
        z = os.path.join(out, ("DRAFT_" if draft else "") + "All_files.zip")
        with zipfile.ZipFile(z,"w",zipfile.ZIP_DEFLATED) as zf:
            for f in self.outputs: zf.write(f, os.path.basename(f))
        self.outputs.append(z)
        return draft

    def reports(self, out, draft):
        made = []
        def book(name, head, rows):
            wb = openpyxl.Workbook(); ws = wb.active
            ws.append(head)
            for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F3A5F")
            for r in rows:
                ws.append([v if isinstance(v,(int,float)) else ("" if v is None else str(v)) for v in r])
                for c in ws[ws.max_row]:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    if c.data_type == "f": c.data_type = "s"    # text from documents must never become a formula
            for i in range(len(head)): ws.column_dimensions[chr(65+i)].width = 32
            ws.freeze_panes = "A2"
            ws.oddFooter.center.text = "AOC-4 Workbench - Savan Kumar Patel - savanpatel5102006@gmail.com"
            ws.oddHeader.center.text = "AOC-4 Workbench - Savan Kumar Patel"
            ws.append([]); ws.append(["Prepared with AOC-4 Workbench by Savan Kumar Patel - savanpatel5102006@gmail.com"])
            ws.cell(ws.max_row, 1).font = Font(italic=True, color="6B7280")
            p = os.path.join(out, name); wb.save(p); made.append(p)
        status = "DRAFT - not ready to file" if draft else "All checks resolved or approved"
        book("1 Filing and validation report.xlsx", ["Level","Area","Finding","Detail","Source","Approved by","Approval note"],
             [["STATUS","",status,"","","",""]] + [[f.level,f.area,f.title,f.detail,f.source,f.approved_by,f.approval_note] for f in self.findings])
        book("2 OCR correction report.xlsx", ["Form","Cell","Original","Suggested","Confidence","Decision","Text used","Context"],
             [[o.prop.form,o.prop.cell,o.original,o.suggestion,o.confidence,o.status,o.final,o.context] for o in self.ocr])
        book("3 Financial reconciliation report.xlsx", ["Area","Check","Figure A","Figure B","Difference","Result"], self.reconc)
        book("4 Change log.xlsx", ["Form","Cell","Field","Before","After","Source","Reason for change"], self.changes)
        book("5 Pending decisions and approvals.xlsx", ["Type","Item","Detail","State"],
             [["Critical issue",f.title,f.detail,f"Approved by {f.approved_by}: {f.approval_note}" if f.approved_by else "OPEN"] for f in self.findings if f.level=="CRITICAL"] +
             [["Field not decided",f"{p.form} {p.cell} {p.field}",p.note,"OPEN"] for p in self.props if p.status=="Pending"] +
             [["Warning",f.title,f.detail,"For review"] for f in self.findings if f.level=="WARNING"])
        return made
