# Standard Operating Procedure (SOP)
**AOC-4 Workbench — how to prepare a filing, step by step**
By Savan Kumar Patel · savanpatel5102006@gmail.com

> The app prepares drafts. A qualified CA / auditor reviews and approves every form. The app never submits to MCA.

## 1. Golden rules for input files (this decides accuracy)

| Document | Use this | Do **not** use |
|---|---|---|
| **Financial statements** | The **Excel file**, or a **PDF exported directly from that Excel** (File → Save As / Export → PDF). Amounts in **rupees**. | Printed, signed and re-scanned paper copies. Photos. |
| **Auditor's report** | The **Word (.docx) file**, or a PDF exported from Word. | A scan or photo of the signed paper copy. |
| **Board's (Directors') report** | The **Word (.docx) file**, or a PDF exported from Word. | A scan or photo of the paper copy. |
| **Notice, consents, director lists** | Word / digital PDF where possible. | Scans, unless nothing else exists. |
| **MCA master data** | **Always upload it, for every company, every time.** Download the latest from MCA. | Old copies from a previous year. |
| **MCA forms** | The blank AOC-4, e-Auditor and e-Director Excel templates downloaded from MCA. | Forms already filled for another company. |

**Why:** digital files contain the real text and numbers, so the app reads them exactly. Scans must be read by OCR, which can confuse letters and digits (for example "0" and "O", or "Companfs" for "Company's"). Digital files avoid this, which gives the most accurate reports and form values. Use scans only as a last resort; every OCR line is then marked for you to check.

Other input rules:
- Figures must be in **rupees**. If the statements say thousands, lakhs or crores, the app refuses them. Get a rupee version.
- Negative figures in brackets, for example (2,13,541), are entered as **-213541**.
- Old `.doc` / `.xls` files: open in Office and Save As `.docx` / `.xlsx` first.
- Password-protected PDFs: save an unlocked copy.
- Keep **one company per run**.

## 2. Procedure

1. **Start clean.** Open the app. If a previous company is on screen, click **New company / start over**.
2. **Upload** into the four boxes: MCA forms · Client financials · MCA master data · Reports. You can select many files at once. Wrong file? Select it and click **Remove selected**.
3. **Choose options.** Report file type: *Mixed* (normal). OCR: *Auto* (normal). Use *Off* for fully digital sets, *Force* only for a bad PDF.
4. Click **1 Process.** Watch the Activity box (green = done, amber = look, red = problem). Scans show time left.
5. **Read the Activity box first.** Any red line must be understood before going on (for example a file that could not be read, or statements that do not balance).
6. Click **2 Review.** For each row:
   - compare *In the form now* with *Proposed* and the source named below;
   - **Accept**, **Reject** (the form stays as it is), or edit the proposed text then accept;
   - if you change a **previous-year figure**, type the reason. It is written to MCA's reason column;
   - lines missing from the financials appear as "Not found - nil". Accept only if the item is really nil.
7. **OCR corrections tab** (only for scanned text): accept, reject, or type your own for each suggestion. Fix these **before** accepting long text boxes.
8. Click **3 Validate.** Open **Issues and approvals**:
   - **CRITICAL** blocks final files. Resolve the cause, or have the CA/auditor decide and click **Record approval** with their name and the decision.
   - **WARNING**: read and decide.
9. Click **4 Fill.** Files named `DRAFT_` still have open critical items and **must not be filed**.
10. Click **5 Download.** Save the three forms, the five reports and the ZIP.
11. **Check in Excel**: open each completed form; check totals, dropdowns and every long text box against the source documents.
12. **Run MCA's own validation / pre-scrutiny** and obtain required signatures and DSCs yourself. File through the MCA portal yourself.
13. **Record keeping:** keep the `Jobs` folder entry for that run (originals, outputs, change log). It holds client data — protect or delete it according to your firm's policy.

## 3. Review checklist (before filing)
- [ ] Master data uploaded; CIN, name, registered address and directors agree
- [ ] Balance sheet balances for both years
- [ ] Previous-year figures agree with last year's filed accounts (reason recorded if changed)
- [ ] Auditor's report wording agrees with e-Auditor answers (qualifications, audit-trail remark)
- [ ] Board's report answers agree with the financials (loans, related parties, employees)
- [ ] Dates: AGM, Board meetings, signing, resolution — checked against the minutes
- [ ] Every approved critical item has a name and a note
- [ ] No `DRAFT_` in the file names you intend to file
- [ ] Due date verified on mca.gov.in

## 4. Things the app will never do
Submit to MCA · change numbers, names, dates, DINs or statutory references without your approval · guess professional judgement answers · invent missing information.
