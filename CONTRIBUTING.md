# Contributing to AOC-4 Workbench

Thank you for helping! You do not need to be a programmer to contribute — testing and clear bug reports are just as valuable.

## Ground rules (they protect users)
1. **Accuracy → data safety → usability → automation → appearance.** In that order.
2. Never silently change numbers, names, dates, DINs or statutory references. Anything uncertain goes to a human to approve.
3. Never invent missing information. Never auto-submit to MCA.
4. Do not damage MCA templates: the filler works at XML level on purpose (openpyxl would delete the form controls).
5. The app must stay graphical for non-programmers, and must never crash the window — report errors in the Activity box.
6. **No real client data** anywhere in the repo, issues or PRs. Use invented figures.

## Report a bug
Use the *Bug report* issue form. Include: what you uploaded (type only), what you clicked, what the Activity box said, Windows version.

## Send code
```bash
git clone https://github.com/savanpatel5102006-spec/AOC4-Workbench.git
cd AOC4-Workbench
git checkout -b my-change
pip install -r requirements.txt
python tests/test_layouts.py && python tests/test_ocr_safety.py
```
Add a test for what you change (synthetic data only), keep changes small, and open a pull request describing *what* and *why*. By contributing you agree your work is licensed under AGPL-3.0-or-later, and that the maintainer may relicense the project (for example if the PDF library changes) with your contributions included.

## Good first contributions
Synthetic test workbooks with unusual statement layouts · wording improvements in messages · translations · user-guide screenshots.
