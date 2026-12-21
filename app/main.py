"""AUTHORSHIP: Savan Kumar Patel <savanpatel5102006@gmail.com>. AOC-4 Workbench - the screen. All logic lives in job.py."""
import os, sys, queue, shutil, threading, traceback, subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "lib"))   # packages installed by Setup.bat
sys.path.insert(0, HERE)
import job as J, filler, extract

ROOT = os.path.dirname(HERE)
NAVY = "#1F3A5F"
VERSION = open(os.path.join(ROOT, "VERSION")).read().strip()

def open_path(p):
    if sys.platform == "win32": os.startfile(p)
    else: subprocess.Popen(["xdg-open", p])

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"AOC-4 Workbench {VERSION} - Savan Kumar Patel")
        self.geometry("1280x840"); self.minsize(1000, 680)
        self.q = queue.Queue(); self.busy = False
        self.job = J.Job(ROOT, log=lambda l, m: self.q.put(("log", l, m)), progress=lambda v: self.q.put(("progress", v)))
        st = ttk.Style(self)
        if "clam" in st.theme_names(): st.theme_use("clam")
        st.configure("Treeview", rowheight=25)
        self._build()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.log("info", "Welcome. Upload the files in the four boxes above, then click 1 Process.")

    def report_callback_exception(self, exc, val, tb):
        self.log("error", f"{val}"); messagebox.showerror("Something went wrong", f"{val}")

    def _btn(self, parent, text, cmd, bg=NAVY, **kw):
        return tk.Button(parent, text=text, command=cmd, bg=bg, fg="white", activebackground="#2E5688", activeforeground="white",
                         relief="raised", bd=2, padx=12, pady=6, font=("Segoe UI", 10, "bold"), **kw)

    def _build(self):
        top = tk.Frame(self, bg=NAVY); top.pack(fill="x")
        tk.Label(top, text="AOC-4 Workbench", bg=NAVY, fg="white", font=("Segoe UI", 16, "bold"), pady=8, padx=12).pack(side="left")
        tk.Label(top, text="by Savan Kumar Patel", bg=NAVY, fg="#FFD479", font=("Segoe UI", 10, "italic")).pack(side="left", padx=4)
        tk.Label(top, text="Prepares MCA workbooks for review. It never submits anything to MCA.", bg=NAVY, fg="#C9D6E8", font=("Segoe UI", 10)).pack(side="right", padx=12)
        bar = tk.Frame(self, pady=8, padx=8); bar.pack(fill="x")
        self.actions = [self._btn(bar, t, c) for t, c in (("1  Process", self.process), ("2  Review", lambda: self.nb.select(1)), ("3  Validate", self.validate), ("4  Fill", self.fill), ("5  Download", self.download))]
        for b in self.actions: b.pack(side="left", padx=4)
        self._btn(bar, "New company / start over", self.new_company, bg="#6B7280").pack(side="left", padx=(24, 4))
        self.prog = ttk.Progressbar(bar, length=240); self.prog.pack(side="right", padx=8)
        self.state_lbl = tk.Label(bar, text="Ready", font=("Segoe UI", 10)); self.state_lbl.pack(side="right")

        tk.Label(self, text="AOC-4 Workbench  |  Savan Kumar Patel  |  savanpatel5102006@gmail.com", fg="#6B7280", font=("Segoe UI", 9)).pack(side="bottom", fill="x", pady=2)
        pan = tk.PanedWindow(self, orient="vertical", sashwidth=6); pan.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.nb = ttk.Notebook(pan); pan.add(self.nb, height=560, stretch="always")
        cf = tk.Frame(pan); pan.add(cf, stretch="always")
        tk.Label(cf, text="Activity", anchor="w", font=("Segoe UI", 9, "bold")).pack(fill="x")
        self.console = tk.Text(cf, height=8, bg="#111820", fg="#D8DEE9", font=("Consolas", 10), state="disabled", wrap="word")
        sb = ttk.Scrollbar(cf, command=self.console.yview); self.console.config(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y"); self.console.pack(fill="both", expand=True)
        for tag, col in (("ok", "#3DDC84"), ("warn", "#FFBF00"), ("error", "#FF5C5C"), ("info", "#D8DEE9")): self.console.tag_config(tag, foreground=col)

        # Files tab
        f = tk.Frame(self.nb, padx=10, pady=10); self.nb.add(f, text="  Files  ")
        self.lists = {}
        for i, (key, label) in enumerate(J.CATEGORIES):
            box = tk.LabelFrame(f, text=f" {label} ", padx=8, pady=6, font=("Segoe UI", 10, "bold"))
            box.grid(row=i // 2, column=i % 2, sticky="nsew", padx=6, pady=6)
            row = tk.Frame(box); row.pack(fill="x")
            self._btn(row, f"Upload {label}", lambda k=key: self.pick(k)).pack(side="left")
            self._btn(row, "Remove selected", lambda k=key: self.remove(k), bg="#6B7280").pack(side="left", padx=6)
            lb = tk.Listbox(box, height=6, selectmode="extended"); lb.pack(fill="both", expand=True, pady=(6, 0))
            self.lists[key] = lb
        for c in (0, 1): f.columnconfigure(c, weight=1, uniform="c")
        for r in (0, 1): f.rowconfigure(r, weight=1)
        opt = tk.Frame(f); opt.grid(row=2, column=0, columnspan=2, sticky="w", padx=6, pady=6)
        self.mode = tk.StringVar(value="Mixed"); self.ocr_mode = tk.StringVar(value="Auto")
        tk.Label(opt, text="Read report files of type:").pack(side="left")
        for v in ("PDF", "Word", "Mixed"): ttk.Radiobutton(opt, text=v, value=v, variable=self.mode).pack(side="left", padx=4)
        tk.Label(opt, text="      OCR:").pack(side="left")
        for v in ("Auto", "Force", "Off"): ttk.Radiobutton(opt, text=v, value=v, variable=self.ocr_mode).pack(side="left", padx=4)

        # Review tab
        r = tk.Frame(self.nb, padx=8, pady=8); self.nb.add(r, text="  Review fields  ")
        ctl = tk.Frame(r); ctl.pack(fill="x")
        self.show_all = tk.BooleanVar()
        ttk.Checkbutton(ctl, text="Also show fields that are already correct", variable=self.show_all, command=self.refresh_props).pack(side="left")
        self._btn(ctl, "Add a value by hand", self.add_value).pack(side="right")
        self.ptree = self._tree(r, [("Status", 110), ("Form", 90), ("Cell", 55), ("Field", 390), ("Confidence", 170)], height=8)
        self.ptree.bind("<<TreeviewSelect>>", self.show_prop)
        d = tk.Frame(r); d.pack(fill="both", expand=True, pady=(6, 0))
        d.columnconfigure(0, weight=1, uniform="d"); d.columnconfigure(1, weight=1, uniform="d"); d.rowconfigure(1, weight=1)
        tk.Label(d, text="In the form now", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
        tk.Label(d, text="Proposed (you can edit this)", font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="w")
        self.cur_txt = tk.Text(d, height=5, wrap="word", bg="#F3F4F6"); self.cur_txt.grid(row=1, column=0, sticky="nsew", padx=(0, 4))
        self.new_txt = tk.Text(d, height=5, wrap="word", undo=True); self.new_txt.grid(row=1, column=1, sticky="nsew")
        self.src_lbl = tk.Label(d, anchor="w", justify="left", fg="#374151", wraplength=1200); self.src_lbl.grid(row=2, column=0, columnspan=2, sticky="w", pady=3)
        rr = tk.Frame(d); rr.grid(row=3, column=0, columnspan=2, sticky="ew")
        tk.Label(rr, text="Reason for change (needed when a previous-year figure changes):").pack(side="left")
        self.reason = tk.Entry(rr); self.reason.pack(side="left", fill="x", expand=True, padx=6)
        bb = tk.Frame(d); bb.grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self._btn(bb, "Accept", self.accept, bg="#15803D").pack(side="left")
        self._btn(bb, "Reject (leave the form as it is)", self.reject, bg="#B91C1C").pack(side="left", padx=6)
        self._btn(bb, "Open source document", self.open_source, bg="#6B7280").pack(side="left")

        # OCR tab
        o = tk.Frame(self.nb, padx=8, pady=8); self.nb.add(o, text="  OCR corrections  ")
        tk.Label(o, text="Suggestions only. Words containing numbers are never suggested for change. Low-confidence suggestions are often wrong, so read the context.", anchor="w").pack(fill="x", pady=(0, 6))
        self.otree = self._tree(o, [("Status", 90), ("Form / cell", 120), ("Original", 160), ("Suggested", 160), ("Confidence", 90), ("Context", 520)], height=16)
        ob = tk.Frame(o); ob.pack(fill="x", pady=6)
        self._btn(ob, "Accept suggestion", lambda: self.ocr_decide("accept"), bg="#15803D").pack(side="left")
        self._btn(ob, "Reject", lambda: self.ocr_decide("reject"), bg="#B91C1C").pack(side="left", padx=6)
        self._btn(ob, "Type my own correction", lambda: self.ocr_decide("manual")).pack(side="left")

        # Issues tab
        s = tk.Frame(self.nb, padx=8, pady=8); self.nb.add(s, text="  Issues and approvals  ")
        self.itree = self._tree(s, [("Level", 90), ("Area", 130), ("Issue", 560), ("Approved by", 160)], height=13)
        self.itree.bind("<<TreeviewSelect>>", self.show_issue)
        for tag, col in (("CRITICAL", "#FDE2E2"), ("WARNING", "#FFF3C4"), ("OK", "#DCFCE7"), ("APPROVED", "#E5E7EB")): self.itree.tag_configure(tag, background=col)
        self.issue_txt = tk.Text(s, height=6, wrap="word", bg="#F9FAFB"); self.issue_txt.pack(fill="both", expand=True, pady=6)
        ib = tk.Frame(s); ib.pack(fill="x")
        self._btn(ib, "Record approval for this issue", self.approve, bg="#15803D").pack(side="left")
        self._btn(ib, "Withdraw approval", self.unapprove, bg="#6B7280").pack(side="left", padx=6)

    def _tree(self, parent, cols, height):
        fr = tk.Frame(parent); fr.pack(fill="both", expand=True)
        t = ttk.Treeview(fr, columns=[c for c, _ in cols], show="headings", height=height, selectmode="browse")
        for c, w in cols: t.heading(c, text=c); t.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(fr, command=t.yview); t.config(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y"); t.pack(fill="both", expand=True)
        return t

    def log(self, level, msg):
        mark = {"ok": "OK      ", "warn": "WARNING ", "error": "ERROR   "}.get(level, "        ")
        self.console.config(state="normal"); self.console.insert("end", mark + msg + "\n", level)
        self.console.see("end"); self.console.config(state="disabled")

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "log": self.log(m[1], m[2])
                elif m[0] == "progress": self.prog["value"] = m[1]
                elif m[0] == "done": self._done(m[1], m[2], m[3])
        except queue.Empty: pass
        self.after(100, self._poll)

    def _run(self, label, work, then):
        self.busy = True; self.state_lbl.config(text=label)
        for b in self.actions: b.config(state="disabled")
        def go():
            try: self.q.put(("done", then, work(), None))
            except Exception as e:
                traceback.print_exc(); self.q.put(("done", then, None, e))
        threading.Thread(target=go, daemon=True).start()

    def _done(self, then, result, error):
        self.busy = False; self.state_lbl.config(text="Ready")
        for b in self.actions: b.config(state="normal")
        if error is not None:
            self.log("error", str(error)); messagebox.showerror("Could not finish", str(error))
        else: then(result)

    def _idle(self):
        if self.busy: messagebox.showinfo("Please wait", "The app is still working. Watch the Activity box below.")
        return not self.busy

    def pick(self, key):
        if not self._idle(): return
        types = [("MCA Excel forms", "*.xlsx")] if key == "forms" else [("Supported files", "*.pdf *.docx *.xlsx *.xlsm *.png *.jpg *.jpeg *.tif *.tiff *.bmp"), ("All files", "*.*")]
        for p in filedialog.askopenfilenames(title="Choose one or more files", filetypes=types):
            if p not in self.job.files[key]:
                self.job.files[key].append(p); self.lists[key].insert("end", os.path.basename(p))

    def new_company(self):
        if not self._idle(): return
        if not messagebox.askyesno("Start over?", "This clears all uploaded files, review decisions and approvals on screen, so nothing from the previous company stays. Files already saved in the Jobs folder are kept. Continue?"): return
        self.job.new_company()
        for lb in self.lists.values(): lb.delete(0, "end")
        for t in (self.ptree, self.otree, self.itree): t.delete(*t.get_children())
        for t in (self.cur_txt, self.new_txt, self.issue_txt): t.delete("1.0", "end")
        self.reason.delete(0, "end"); self.src_lbl.config(text=""); self.prog["value"] = 0
        self.console.config(state="normal"); self.console.delete("1.0", "end"); self.console.config(state="disabled")
        self.nb.select(0); self.log("ok", "Cleared. Upload the files for the next company, then click 1 Process.")

    def remove(self, key):
        if not self._idle(): return
        for i in reversed(self.lists[key].curselection()):
            del self.job.files[key][i]; self.lists[key].delete(i)

    def process(self):
        if not self._idle(): return
        if (self.job.props or self.job.findings) and not messagebox.askyesno("Process again?", "Processing again starts a new job. Your accept/reject decisions and approvals on screen will be cleared. Continue?"): return
        m, o = self.mode.get(), self.ocr_mode.get()
        def then(_):
            self.refresh_all(); self.nb.select(1)
            self.log("ok", "Processing finished. Next: review the fields, then look at Issues and approvals.")
        self._run("Processing... scanned files take a few minutes", lambda: self.job.process(m, o), then)

    def validate(self):
        if not self._idle(): return
        if not self.job.folder: messagebox.showinfo("Nothing to validate", "Click 1 Process first."); return
        def then(_):
            self.refresh_issues(); self.nb.select(3)
            b = self.job.blockers()
            if b:
                self.log("error", f"Validation: {len(b)} item(s) block final files.")
                for x in b: self.log("warn", "   " + x)
            else: self.log("ok", "Validation: nothing is blocking. You can click 4 Fill.")
        self._run("Validating...", self.job.validate, then)

    def fill(self):
        if not self._idle(): return
        if not self.job.folder: messagebox.showinfo("Nothing to fill", "Click 1 Process first."); return
        self.job.validate(); self.refresh_issues()
        b = self.job.blockers()
        if b and not messagebox.askyesno("Final files are blocked", "These are not settled yet:\n\n- " + "\n- ".join(b[:12]) + ("\n- ..." if len(b) > 12 else "") + "\n\nCreate DRAFT copies for checking? They will be named DRAFT_ and should not be filed.", icon="warning"): return
        def then(draft):
            self.log("warn" if draft else "ok", "DRAFT files created. Do not file these." if draft else "Final files created. Open each one in Excel and run MCA's own checks before filing.")
            messagebox.showinfo("Done", ("DRAFT files are ready." if draft else "Files are ready.") + "\nClick 5 Download to save them.")
        self._run("Filling...", self.job.fill, then)

    def download(self):
        if not self._idle(): return
        outs = [p for p in self.job.outputs if os.path.exists(p)]
        if not outs: messagebox.showinfo("Nothing to download yet", "Click 4 Fill first."); return
        w = tk.Toplevel(self); w.title("Download"); w.geometry("720x400"); w.transient(self)
        tk.Label(w, text="Select files to save, or save everything as one ZIP.", pady=8).pack()
        lb = tk.Listbox(w, selectmode="extended"); lb.pack(fill="both", expand=True, padx=10)
        for p in outs: lb.insert("end", os.path.basename(p))
        def save(which):
            if not which: messagebox.showinfo("No file selected", "Click a file in the list first.", parent=w); return
            dest = filedialog.askdirectory(title="Save into which folder?", parent=w)
            if not dest: return
            clash = [os.path.basename(p) for p in which if os.path.exists(os.path.join(dest, os.path.basename(p)))]
            if clash and not messagebox.askyesno("Replace files?", "These already exist in that folder:\n\n" + "\n".join(clash) + "\n\nReplace them?", parent=w): return
            for p in which: shutil.copy2(p, dest)
            self.log("ok", f"{len(which)} file(s) saved to {dest}"); messagebox.showinfo("Saved", f"Saved to {dest}", parent=w)
        bb = tk.Frame(w, pady=10); bb.pack()
        self._btn(bb, "Save selected files", lambda: save([outs[i] for i in lb.curselection()])).pack(side="left", padx=5)
        self._btn(bb, "Save all as ZIP", lambda: save([outs[-1]])).pack(side="left", padx=5)

    # ---- review
    def refresh_all(self): self.refresh_props(); self.refresh_ocr(); self.refresh_issues()

    def refresh_props(self):
        self.ptree.delete(*self.ptree.get_children())
        for i, p in enumerate(self.job.props):
            if p.status == "Already correct" and not self.show_all.get(): continue
            self.ptree.insert("", "end", iid=str(i), values=(p.status, p.form, p.cell, p.field, p.confidence))

    def _prop(self):
        s = self.ptree.selection()
        if not s: messagebox.showinfo("Pick a field", "Click a row in the list first."); return None
        return self.job.props[int(s[0])]

    def show_prop(self, _=None):
        s = self.ptree.selection()
        if not s: return
        p = self.job.props[int(s[0])]
        for box, val in ((self.cur_txt, p.current), (self.new_txt, p.proposed)):
            box.config(state="normal"); box.delete("1.0", "end"); box.insert("1.0", "" if val is None else str(val))
        self.cur_txt.config(state="disabled")
        self.src_lbl.config(text=f"Source: {p.source}" + (f"\n{p.note}" if p.note else ""))
        self.reason.delete(0, "end"); self.reason.insert(0, p.reason)

    def accept(self):
        if not self._idle(): return
        p = self._prop()
        if not p: return
        raw = self.new_txt.get("1.0", "end-1c")
        if isinstance(p.proposed, (int, float)):
            n = extract.number(raw)
            if n is None: messagebox.showerror("Not a number", "This field takes a number, for example 1565763 or 156.58."); return
            val = int(n) if n == int(n) else n
        else: val = raw
        import openpyxl
        bad = filler.check_value(openpyxl.load_workbook(self.job.forms[p.form])["FORM"], p.cell, val)
        if bad: messagebox.showerror("MCA will not accept this", bad); return
        why = self.reason.get().strip()
        if p.form == "AOC-4" and p.cell.startswith("J") and str(p.current) not in ("", "None") and str(val) != str(p.current) and not why:
            messagebox.showerror("Reason needed", "This changes a previous-year figure. Type the reason for change first."); return
        p.proposed, p.reason, p.status = val, why, "Accepted"
        self.log("ok", f"Accepted {p.form} {p.cell}"); self._next()

    def reject(self):
        if not self._idle(): return
        p = self._prop()
        if not p: return
        p.status = "Rejected"; self.log("info", f"Rejected {p.form} {p.cell}. The form keeps its current value."); self._next()

    def _next(self):
        cur = self.ptree.selection()[0]; self.refresh_props()
        kids = self.ptree.get_children()
        nxt = next((k for k in kids if self.job.props[int(k)].status == "Pending"), cur if cur in kids else None)
        if nxt: self.ptree.selection_set(nxt); self.ptree.see(nxt)

    def open_source(self):
        p = self._prop()
        if not p: return
        for d in self.job.docs:
            if d.name == p.source or (d.kind == "excel" and p.source.startswith("sheet")): open_path(d.path); return
        if p.form in self.job.forms: open_path(self.job.forms[p.form])

    def add_value(self):
        if not self._idle(): return
        if not self.job.forms: messagebox.showinfo("No forms yet", "Upload the MCA forms and click 1 Process first."); return
        w = tk.Toplevel(self); w.title("Add a value by hand"); w.transient(self); w.resizable(False, False)
        form = tk.StringVar(value=next(iter(self.job.forms)))
        rows = {}
        tk.Label(w, text="Form").grid(row=0, column=0, sticky="e", padx=8, pady=5)
        ttk.Combobox(w, textvariable=form, values=list(self.job.forms), state="readonly", width=38).grid(row=0, column=1, padx=8)
        for i, lab in enumerate(["Cell (for example G450)", "Value", "Where it comes from", "Reason for change (previous year only)"], 1):
            tk.Label(w, text=lab).grid(row=i, column=0, sticky="e", padx=8, pady=5)
            e = tk.Entry(w, width=41); e.grid(row=i, column=1, padx=8); rows[i] = e
        kind = tk.StringVar(value="Number")
        kf = tk.Frame(w); kf.grid(row=5, column=1, sticky="w")
        for v in ("Number", "Text or date"): ttk.Radiobutton(kf, text=v, value=v, variable=kind).pack(side="left", padx=4)
        def save():
            v = rows[2].get()
            if kind.get() == "Number":
                n = extract.number(v)
                if n is None: messagebox.showerror("Not a number", "Type digits only, or choose 'Text or date'.", parent=w); return
                v = int(n) if n == int(n) else n
            try: self.job.add_manual(form.get(), rows[1].get(), v, rows[3].get(), rows[4].get().strip())
            except ValueError as e: messagebox.showerror("Cannot add this", str(e), parent=w); return
            self.log("ok", f"Added {form.get()} {rows[1].get().upper()} by hand"); self.job.validate(); self.refresh_all(); w.destroy()
        self._btn(w, "Add", save, bg="#15803D").grid(row=6, column=1, sticky="w", padx=8, pady=10)

    # ---- OCR
    def refresh_ocr(self):
        self.otree.delete(*self.otree.get_children())
        for i, o in enumerate(self.job.ocr):
            self.otree.insert("", "end", iid=str(i), values=(o.status, f"{o.prop.form} {o.prop.cell}", o.original, o.final or o.suggestion, o.confidence, o.context))

    def ocr_decide(self, how):
        if not self._idle(): return
        s = self.otree.selection()
        if not s: messagebox.showinfo("Pick a suggestion", "Click a row in the list first."); return
        it = self.job.ocr[int(s[0])]; manual = None
        if how == "manual":
            manual = simpledialog.askstring("Your correction", f"Replace  '{it.original}'  with:\n\n...{it.context}...", initialvalue=it.original, parent=self)
            if manual is None: return
        try: self.job.decide_ocr(it, how != "reject", manual)
        except ValueError as e: messagebox.showinfo("Not applied", str(e)); return
        i = int(s[0]); self.refresh_ocr(); self.refresh_props()
        if i + 1 < len(self.job.ocr): self.otree.selection_set(str(i + 1)); self.otree.see(str(i + 1))

    # ---- issues
    def refresh_issues(self):
        self.itree.delete(*self.itree.get_children())
        rank = {"CRITICAL": 0, "WARNING": 1, "OK": 2}
        for i, f in sorted(enumerate(self.job.findings), key=lambda t: rank[t[1].level]):
            self.itree.insert("", "end", iid=str(i), values=(f.level, f.area, f.title, f.approved_by), tags=("APPROVED" if f.approved_by else f.level,))

    def show_issue(self, _=None):
        s = self.itree.selection()
        if not s: return
        f = self.job.findings[int(s[0])]
        self.issue_txt.delete("1.0", "end")
        self.issue_txt.insert("1.0", f"{f.title}\n\n{f.detail}\n\nWhere: {f.source}" + (f"\n\nApproved by {f.approved_by}: {f.approval_note}" if f.approved_by else ""))

    def approve(self):
        if not self._idle(): return
        s = self.itree.selection()
        if not s: messagebox.showinfo("Pick an issue", "Click an issue in the list first."); return
        f = self.job.findings[int(s[0])]
        if f.area == "Files": messagebox.showinfo("Cannot be approved", "Fix or remove the file, then click 1 Process again."); return
        name = simpledialog.askstring("Who is approving?", "Name of the person approving:", parent=self)
        if not name or not name.strip(): return
        note = simpledialog.askstring("Why is it all right?", "What was checked or decided (this goes into the report):", parent=self)
        if not note or not note.strip(): return
        f.approved_by, f.approval_note = name.strip(), note.strip()
        self.log("ok", f"Approved by {f.approved_by}: {f.title}"); self.refresh_issues()

    def unapprove(self):
        if not self._idle(): return
        s = self.itree.selection()
        if not s: return
        f = self.job.findings[int(s[0])]; f.approved_by = f.approval_note = ""; self.refresh_issues()

    def _close(self):
        if (self.job.props or self.job.findings) and not messagebox.askokcancel("Close?", "Files you filled are kept in the Jobs folder, but review decisions you have not filled yet will be lost. Close?"): return
        try:
            import ocrworker; ocrworker.shutdown()
        except Exception: pass
        self.destroy()

if __name__ == "__main__":
    import multiprocessing; multiprocessing.freeze_support()
    App().mainloop()
