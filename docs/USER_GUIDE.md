# User guide

For people who do **not** program. Everything is done with buttons. See also the [SOP](../SOP.md).

## 1. Install (once per computer, ~5–10 minutes)

1. [Download the ZIP](https://github.com/savanpatel5102006-spec/AOC4-Workbench/archive/refs/heads/main.zip), right-click → **Extract All** to a simple folder such as `C:\AOC4_Workbench`. Do not run it from inside the ZIP.
2. Double-click **`1 Setup (run once)`**. It needs the internet this one time. If the computer has no Python or Anaconda, Setup installs its own (about 25 MB, for your user only). If Windows says *"Windows protected your PC"*, click **More info → Run anyway**.
3. Wait for **SETUP COMPLETE**.

## 2. Best input files

| Document | Use | Avoid |
|---|---|---|
| Financials | Excel, or PDF exported from that Excel (in rupees) | Scans of paper |
| Auditor's / Board's report | Word, or PDF exported from Word | Scans of paper |
| MCA master data | **Always upload** | — |

## 3. Every client

Double-click **`2 Start AOC-4 Workbench`**.

| Step | What to do |
|---|---|
| **Upload** | Put files in the four boxes: MCA forms · Client financials · MCA master data · Reports. Wrong file? Select it → **Remove selected**. |
| **1 Process** | One click. Scans take a few minutes; the Activity box shows time left. 🟢 done · 🟠 look · 🔴 problem. |
| **2 Review** | Click a row: left = what the form says now, right = proposed (editable). **Accept** or **Reject**. Changing a previous-year figure needs a reason, which is written to MCA's reason column. |
| **OCR corrections** | Likely scan mistakes. Fix before accepting long text. |
| **3 Validate** | Lists everything wrong or unsettled. Red rows block final files until the CA/auditor decides — click **Record approval** and type their name and the decision. |
| **4 Fill** | Makes the completed workbooks. Anything still red → files are named `DRAFT_` and **must not be filed**. |
| **5 Download** | Save single files or one ZIP. |

**Next company:** click **New company / start over** (top bar). It clears every file, decision and message.

## 4. Big or slow files
Scans take ~5 seconds a page. If the computer runs short of memory only the reading helper stops; the app stays open and tells you. Files over 150 MB or PDFs over 150 pages are refused — split them.

## 5. Before filing
Open each completed form in Excel, check totals and read the long text boxes. Run MCA's own pre-scrutiny / validation. This app never submits anything.

## 6. Where things are kept
The `Jobs` folder next to the app: one folder per run with untouched copies of everything uploaded and every version of the output. Nothing is uploaded to the internet. It contains client data — protect it.

---
*AOC-4 Workbench by Savan Kumar Patel · savanpatel5102006@gmail.com*
