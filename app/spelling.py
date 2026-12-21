"""Suggests corrections for likely OCR mistakes. Suggestions only. Anything containing a digit is never touched."""
import re
KNOWN = {"nave": "have", "sneet": "sheet", "companfs": "Company's", "actounting": "accounting", "enero-'": "energy",
         "thc": "the", "arc": "are", "ofthe": "of the", "ot": "of", "tbe": "the", "lhe": "the", "aud1t": "audit",
         "companyhas": "Company has", "membershipno": "Membership No"}
TERMS = """auditee audit auditor auditors standalone depreciation amortisation amortization receivables payables
misstatement misstatements skepticism reconciliation turnover borrowings disclosures materially impairment
derecognition statutory shareholders subsidiaries redressal remuneration secretarial""".split()
_sp = None
def _speller():
    global _sp
    if _sp is None:
        from spellchecker import SpellChecker
        _sp = SpellChecker(distance=1)
        _sp.word_frequency.load_words(TERMS)
    return _sp

def suggestions(text):
    """Yields (start, end, original, suggestion, confidence, why)."""
    for m in re.finditer(r"[^\s,.;:()\"“”]+", text):
        w = m.group(0)
        if any(ch.isdigit() for ch in w):
            continue
        low = w.lower()
        if low in KNOWN:
            fix = KNOWN[low]
            if w.isupper() and len(w) > 3: fix = fix.upper()
            elif w[0].isupper() and fix[0].islower(): fix = fix[0].upper() + fix[1:]
            yield m.start(), m.end(), w, fix, "High" if len(w) > 3 else "Medium", "known OCR confusion"
        elif re.fullmatch(r"[a-z]{5,}", w):
            sp = _speller()
            if w in sp:
                continue
            split = None
            for k in range(2, len(w) - 1):
                a, b = w[:k], w[k:]
                short = {"is","to","in","of","the","but","and","as","on","by","for","or"}
                if (a in short or b in short) and a in sp and b in sp:
                    split = a + " " + b; break
            if split:
                yield m.start(), m.end(), w, split, "Medium", "two words run together"
                continue
            fix = sp.correction(w)
            if fix and fix != w:
                yield m.start(), m.end(), w, fix, "Low", "not a dictionary word"
