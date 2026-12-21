# Changelog

All notable changes. Format based on [Keep a Changelog](https://keepachangelog.com).

## [1.2.2] - 2026-12-19
- Add SOP, user guide, CI, contribution files.
- Author name and email added to the window, report files and READ ME. MCA forms are not marked.

## [1.2.1]
- Setup now installs Python 3.12 by itself (this user only, into AOC4_Python) when the computer has none, so Anaconda is no longer needed.

## [1.2.0]
- Lines missing from the financial statements (nil) are now proposed as 0 in both years, with the remark "0 fy current nt bs" (current year) and "0 py nt bs" (previous year) in the reason column. P&L lines use "pl". You accept or reject each one in Review; nothing is entered without that.

## [1.1.1]
- Brackets mean minus: (2,13,541) is entered in the form as -213541. Also understood: -2,13,541, 2,13,541-, Rs. (2,13,541).

## [1.1.0]
- NEW: "New company / start over" button clears files, readings, decisions and the Activity box. Nothing from the old company can carry over.
- FIXED: "Remove selected" tested for every upload box.
- NEW: financial statements are now read by what each row says, not by sheet names or cell positions. Works with one sheet or many, any sheet names, either year order, reworded labels. Year columns are found from the headings; if none exist the app says it assumed left = current year. Statements that do not balance, or are in lakhs/thousands/crores, are refused with a clear message.
- NEW: the AOC-4 template is checked row by row before filling. If a row label is different (another version of the form) that row is skipped and reported, never filled blindly.
- NEW: scanned pages are read by a separate helper process with limited threads and size. If it runs out of memory or a page takes over 7 minutes, the app shows a message and carries on. Activity box shows page X of Y with estimated minutes left; large files get a "this will take about N minutes" remark. Files over 150 MB or PDFs over 150 pages are refused politely.

## [1.0.0] - 2026-12-17
- First version: upload, OCR, review, validation, template-safe filling, reports, ZIP download.
- Tested with AOC-4, e-Auditor and e-Director templates for FY 2025-26.
