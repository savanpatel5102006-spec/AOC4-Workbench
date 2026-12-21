"""Writes values into MCA templates by patching cells inside the .xlsx package.
The template is never opened-and-resaved by an Excel library (that deletes MCA's form controls)."""
import copy, hashlib, re, warnings, zipfile
from xml.sax.saxutils import escape, unescape
import openpyxl
warnings.filterwarnings("ignore", module="openpyxl")

class FillError(Exception):
    pass

def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()

def _sheet_part(z, sheet):
    wb = z.read("xl/workbook.xml").decode("utf8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    for tag in re.findall(r"<(?:\w+:)?sheet\b[^>]*>", wb):
        name = re.search(r'name="([^"]*)"', tag)
        if name and unescape(name.group(1)) == sheet:
            rid = re.search(r'r:id="([^"]*)"', tag).group(1)
            for rel in re.findall(r"<Relationship\b[^>]*>", rels):
                if f'Id="{rid}"' in rel:
                    t = re.search(r'Target="([^"]*)"', rel).group(1).lstrip("/")
                    return t if t.startswith("xl/") else "xl/" + t
    raise FillError(f"Sheet '{sheet}' was not found in this template.")

def _cell_re(ref):
    return re.compile(r'<c r="%s"(?:\s[^>]*?)?(?:/>|(?<!/)>.*?</c>)' % ref, re.S)

def check_target(ws, ref):
    """Returns a plain-language reason this cell must not be written, or None."""
    c = ws[ref]
    if type(c).__name__ == "MergedCell":
        return f"{ref} is the inside of a merged box; use the first cell of the box."
    if c.data_type == "f" or (isinstance(c.value, str) and c.value.startswith("=")) or type(c.value).__name__ == "ArrayFormula":
        return f"{ref} contains an MCA formula and is calculated automatically."
    if c.protection.locked:
        return f"{ref} is locked by MCA."
    return None

def check_value(ws, ref, value):
    for dv in ws.data_validations.dataValidation:
        if ref not in dv.sqref or value in ("", None):
            continue
        f = dv.formula1 or ""
        if dv.type == "list" and f.startswith('"'):
            opts = [x.strip() for x in f.strip('"').split(",")]
            if str(value).strip() not in opts:
                return f"{ref} is a dropdown. Allowed: {', '.join(opts)}"
        if dv.type == "textLength" and f.isdigit():
            n, op = len(str(value)), dv.operator or "between"
            hi = int(dv.formula2) if op == "between" and str(dv.formula2 or "").isdigit() else None
            if (op == "lessThanOrEqual" and n > int(f)) or (op == "lessThan" and n >= int(f)) or (hi is not None and n > hi):
                return f"{ref}: the text is {n} characters, more than MCA allows ({hi or f})."
    if isinstance(value, str) and len(value) > 32767:
        return f"{ref}: the text is longer than one Excel cell can hold."
    return None

def fill(template, output, values, sheet="FORM"):
    """values: {cell_ref: number | text | ''}. Writes a new file and verifies it. Returns list of checks passed."""
    before = sha(template)
    wb = openpyxl.load_workbook(template)
    ws = wb[sheet]
    # MCA keeps figures in its input cells as text; write them the same way
    values = {ref: (str(v) if isinstance(v, (int, float)) and not isinstance(v, bool)
                    and (ws[ref].number_format == "@" or isinstance(ws[ref].value, str)) else v)
              for ref, v in values.items()}
    for ref, v in values.items():
        problem = check_target(ws, ref) or check_value(ws, ref, v)
        if problem:
            raise FillError(problem)
    with zipfile.ZipFile(template) as zin:
        part = _sheet_part(zin, sheet)
        data = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        infos = [copy.copy(i) for i in zin.infolist()]
    xml = data[part].decode("utf8")
    sst_name = "xl/sharedStrings.xml"
    sst = data[sst_name].decode("utf8")
    n_si = len(re.findall(r"<si[ >/]", sst))
    added = []
    for ref, v in values.items():
        m = _cell_re(ref).search(xml)
        if not m:
            raise FillError(f"{ref} does not exist in the template file.")
        st = re.search(r'\ss="(\d+)"', m.group(0).split(">")[0])
        s = f' s="{st.group(1)}"' if st else ""
        if v is None or v == "":
            new = f'<c r="{ref}"{s}/>'
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            new = f'<c r="{ref}"{s}><v>{v}</v></c>'
        else:
            text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(v))
            added.append(f'<si><t xml:space="preserve">{escape(text)}</t></si>')
            new = f'<c r="{ref}"{s} t="s"><v>{n_si + len(added) - 1}</v></c>'
        xml = xml[:m.start()] + new + xml[m.end():]
    if added:
        sst = sst.replace("</sst>", "".join(added) + "</sst>")
        sst = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{n_si + len(added)}"', sst, count=1)
    out = dict(data)
    out[part] = xml.encode("utf8")
    out[sst_name] = sst.encode("utf8")
    book = data["xl/workbook.xml"].decode("utf8")   # ask Excel to recalculate MCA's totals on open
    if "fullCalcOnLoad" not in book:
        book = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', book, count=1)
    out["xl/workbook.xml"] = book.encode("utf8")
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zout:
        for i in infos:
            zout.writestr(i, out[i.filename])
    return verify(template, output, values, sheet, before)

def verify(template, output, values, sheet, before):
    if sha(template) != before:
        raise FillError("Safety stop: the original template changed during filling.")
    with zipfile.ZipFile(template) as a, zipfile.ZipFile(output) as b:
        if b.testzip() or a.namelist() != b.namelist():
            raise FillError("Safety stop: the output file structure differs from the MCA template.")
        part = _sheet_part(a, sheet)
        allowed = {part, "xl/sharedStrings.xml", "xl/workbook.xml"}
        for n in a.namelist():
            if n not in allowed and a.read(n) != b.read(n):
                raise FillError(f"Safety stop: unexpected change in {n}.")
        x, y = a.read(part).decode("utf8"), b.read(part).decode("utf8")
        for ref in values:
            x, y = _cell_re(ref).sub("#", x, count=1), _cell_re(ref).sub("#", y, count=1)
        if x != y:
            raise FillError("Safety stop: something outside the approved cells changed.")
    ws = openpyxl.load_workbook(output)[sheet]
    for ref, v in values.items():
        got = ws[ref].value
        if (got if got is not None else "") != (v if v is not None else "") and str(got) != str(v).replace("\r", ""):
            raise FillError(f"Safety stop: {ref} read back as {got!r}, expected {v!r}.")
    return ["Original template untouched", "Same internal parts as the MCA template (controls, dropdowns, styles)",
            "Only approved cells changed", f"{len(values)} cell(s) read back correctly"]
