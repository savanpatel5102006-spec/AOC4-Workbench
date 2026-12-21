<div align="center">

# ◢ AOC-4 WORKBENCH ◣

### Prepare MCA **AOC-4 · e-Auditor · e-Director** workbooks — faster, safer, with a human always in control.

![version](https://img.shields.io/badge/version-1.2.2-00E5FF?style=for-the-badge&labelColor=0B1020)
![platform](https://img.shields.io/badge/platform-Windows-7C4DFF?style=for-the-badge&labelColor=0B1020)
[![CI](https://github.com/savanpatel5102006-spec/AOC4-Workbench/actions/workflows/ci.yml/badge.svg)](https://github.com/savanpatel5102006-spec/AOC4-Workbench/actions)
![licence](https://img.shields.io/badge/licence-AGPL--3.0-FF2E88?style=for-the-badge&labelColor=0B1020)
![status](https://img.shields.io/badge/status-beta-FFD479?style=for-the-badge&labelColor=0B1020)

**Never submits anything to MCA. Never uploads your data. Never silently changes a number.**

By **Savan Kumar Patel** · [savanpatel5102006@gmail.com](mailto:savanpatel5102006@gmail.com)

</div>

---

## ⚡ What it does

Drop in the client's financial statements, auditor's report, Board's report, consents and MCA master data. AOC-4 Workbench reads them (OCR only when a page is a scan), proposes what goes in each cell of the **original MCA Excel templates**, checks everything against everything, and hands you finished workbooks plus reports. You review, accept or reject every proposal.

| | |
|---|---|
| 🧠 **Reads anything** | PDF, Word, Excel, photos and scans. Statements are matched by what each row *says*, not by sheet name or cell position. |
| 🔍 **Cross-checks** | Balance-sheet arithmetic, trial-balance reconciliation, opening/closing carry-forward, prior-year comparatives, auditor-report vs form, name/CIN/date mismatches. |
| ✍️ **Fixes OCR carefully** | Shows *original → suggestion + confidence*. Words with digits are never touched. |
| 🛡️ **Protects the template** | Patches the MCA workbook at file level so form controls, dropdowns, protection and formulas survive. Verifies the output cell by cell. |
| 🚦 **Blocks bad filings** | Unresolved critical issues make the output `DRAFT_…`. Approvals are recorded with a name and note. |
| 🖥️ **Graphical** | Five big buttons: **Process → Review → Validate → Fill → Download**. Live green / amber / red activity log. |
| 🧯 **Crash-proof** | OCR runs in a separate helper; big files show an estimated time instead of killing the app. |

```mermaid
flowchart LR
    A[Upload files] --> B[1 Process<br/>read + OCR if needed]
    B --> C[2 Review<br/>accept / reject]
    C --> D[3 Validate<br/>issues + approvals]
    D --> E[4 Fill<br/>original MCA templates]
    E --> F[5 Download<br/>forms + reports + ZIP]
```

## 🚀 Download and use (Windows 10 / 11)

<div align="center">

### [⬇ DOWNLOAD THE ZIP](https://github.com/savanpatel5102006-spec/AOC4-Workbench/archive/refs/heads/main.zip)

*(or on this page: green **Code** button → **Download ZIP**)*

</div>

1. **Download** the ZIP above and save it anywhere, for example your Downloads folder.
2. Right-click the ZIP → **Extract All**. Put the folder somewhere simple like `C:\AOC4_Workbench`. Do not run it from inside the ZIP.
3. Double-click **`1 Setup (run once)`**. It needs the internet once, and takes about 5–10 minutes. If the computer has no Python or Anaconda, it installs its own for your user only. If Windows shows *"Windows protected your PC"*, click **More info → Run anyway**.
4. Wait for **SETUP COMPLETE**, then double-click **`2 Start AOC-4 Workbench`** — from now on this is all you need.
5. Upload your files, then click **1 Process → 2 Review → 3 Validate → 4 Fill → 5 Download**.

To update later: download the new ZIP and extract it over the old folder. Your `Jobs` folder is kept.

Full walkthrough: [docs/USER_GUIDE.md](docs/USER_GUIDE.txt). Nothing leaves your computer.

## 🧪 Public beta — terms in plain words

- **Free to use** under the AGPL-3.0, for testing and real use at your own responsibility.
- **Beta:** it can be wrong. Start with dummy or anonymised data, compare every result with your source documents, and only then use it on real files.
- **No warranty, no liability** — see [DISCLAIMER.md](DISCLAIMER.md) and the [LICENSE](LICENSE).
- **Your data stays on your computer.** The app collects and sends nothing. The `Jobs` folder holds client data, so protect it.
- **Found a problem?** [Open an issue](https://github.com/savanpatel5102006-spec/AOC4-Workbench/issues/new/choose) — never attach real client data.
- **Contributing:** by sending code you agree it is licensed under AGPL-3.0 (see [CONTRIBUTING.md](CONTRIBUTING.md)).

## 📋 Best results — input rules (full [SOP](SOP.md))

- **Financials:** use the **Excel file or a PDF exported from it** — never a scan of paper.
- **Auditor's and Board's reports:** use the **Word file** (or PDF exported from Word) — never a scan of paper.
- **Always upload the MCA master data**, for every company.
- Amounts in **rupees**. Brackets mean minus: (2,13,541) → -213541.
- Scans work as a last resort, but every OCR line is flagged for you to check.

## 🧪 What the beta can do today

| Function | Status |
|---|---|
| Upload many files per box, remove any, **New company** reset | ✅ |
| Read Excel / digital PDF / Word | ✅ |
| OCR for scans (separate helper, time estimate, size limits) | ✅ |
| Read balance sheet & P&L from any layout; bracket negatives; balance proof | ✅ |
| Nil / missing lines → 0 with remark "0 fy current nt bs" / "0 py nt bs" | ✅ |
| Fill AOC-4 main statement rows, e-Auditor and e-Director text boxes | ✅ |
| Template version check before writing; verify filled workbook cell by cell | ✅ |
| Cross-checks (arithmetic, TB, opening/closing, comparatives, report vs form, master data) | ✅ |
| Review / OCR corrections / Issues & approvals, DRAFT_ blocking | ✅ |
| 5 reports + ZIP download | ✅ |
| Notes-level AOC-4 fields (break-ups, gross block, share capital IV, FEMA) | 🚧 planned |
| Thousands / lakhs conversion, AOC-2, installer | 🚧 planned |
| Tested on Windows by many users | ❌ not yet — **beta** |

## 🤝 Use it, modify it, help build it

This is open source under the **GNU AGPL-3.0** ([why AGPL](#-licence)). You may use it for free, study the code, change it, and share your changes under the same licence.

**Ways to help — all welcome, no coding needed for most:**

- 🐞 **Report a problem** — [open an issue](https://github.com/savanpatel5102006-spec/AOC4-Workbench/issues/new/choose). Describe what you uploaded *(never attach real client data — see below)* and what the Activity box said.
- 🧪 **Test on real layouts** — different companies lay out statements differently. Tell us where the reader got confused (with anonymised figures).
- 💡 **Suggest a feature** — see the roadmap below and vote with 👍.
- 🔧 **Send code** — fork → branch → change → run the tests → pull request. See [CONTRIBUTING.md](CONTRIBUTING.md) and the [Code of Conduct](CODE_OF_CONDUCT.md).
- 📖 **Improve the docs** — plain-language guides help non-programmers most.

```bash
git clone https://github.com/savanpatel5102006-spec/AOC4-Workbench.git
cd AOC4-Workbench
python tests/test_layouts.py        # layout-agnostic statement reader
python tests/test_ocr_safety.py     # OCR helper survives kills / huge images
python app/main.py                  # run from source (after: pip install -r requirements.txt)
```

> ⚠️ **Never post real client data, CINs, PANs, DINs or MCA templates filled with real data in issues or pull requests.** Anonymise first.

## 🗺️ Roadmap (help wanted)

- [ ] Note-level AOC-4 fields: borrowings / receivables break-ups, gross block & depreciation, share capital section IV, FEMA rows
- [ ] "Figures are in thousands/lakhs" — confirmed conversion option
- [ ] Read notes to the accounts and cross-check them with the balance sheet
- [ ] AOC-2 and other MCA forms
- [ ] Windows installer (.exe) and automatic updates
- [ ] Independent code review and wider real-world testing
- [ ] Marathi / Hindi interface

## 🧱 Project layout

| Path | What it is |
|---|---|
| `app/main.py` | The window (Tkinter) |
| `app/job.py` | One client job: files → proposals → findings → filled forms → reports |
| `app/statements.py` | Layout-agnostic balance sheet / P&L reader |
| `app/extract.py` | Maps documents to template cells, proposals |
| `app/checks.py` | Cross-checks and reconciliations |
| `app/filler.py` | Safe XML-level template filler + verifier |
| `app/reader.py`, `app/ocrworker.py` | PDF/Word/Excel/image reading, OCR in a helper process |
| `app/spelling.py` | OCR-mistake suggestions |
| `tests/` | Synthetic-data tests (no client data) |
| `docs/` | User guide and the project web page |
| `SOP.md` | Standard operating procedure |

## ⚖️ Licence

**GNU Affero General Public License v3.0** — see [LICENSE](LICENSE). The app uses [PyMuPDF](https://pymupdf.readthedocs.io), which is AGPL-3.0, so this project is AGPL-3.0 too. Third-party components keep their own licences — see [NOTICE](NOTICE).

## ⚠️ Disclaimer

A drafting aid, not professional advice. A qualified CS,CA / auditors must check every form and run MCA's own validation before filing. No warranty. Read [DISCLAIMER.md](DISCLAIMER.md).

<div align="center">

**◢ Built by [Savan Kumar Patel](mailto:savanpatel5102006@gmail.com) ◣**

</div>
