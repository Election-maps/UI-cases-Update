# UI Cases Update Portal

A fast, zero-backend web application for updating **Under Investigation (UI) Cases** using **Excel (`.xlsx` / `.xls` / `.csv`) Import & Export**. Designed to work directly in any browser, offline, or hosted on **GitHub Pages**.

## Key Features

- **Smart Excel Import (`.xlsx`, `.xls`, `.csv`)**:
  - Drag & drop or browse any workbook.
  - Supports multi-sheet workbooks with a worksheet selector & live 5-row preview.
  - Auto-detects header rows (even if the Excel sheet has leading title rows) and preserves all existing columns.
  - **Replace**, **Append**, or **Smart Merge** (matches by `Cr.No` + `Police Station` to update existing records without duplicating).
- **Fast Case Updation (3 Ways)**:
  1. **Inline Cell Editing**: Click any cell in the table to edit directly (`Enter` to save, `Esc` to cancel).
  2. **Slide-Over Update Drawer**: Click **Update** on any case for quick status pills, full field editing, and **Save & Next →** sequential review.
  3. **Bulk Update**: Select multiple cases via checkboxes and update Status, IO, Pending Reason, or Remarks at once.
- **KPIs, Filters & Summary Report**:
  - Instant summary cards: Total Cases, Pending/UI, CS/Disposed, Long Pending (>6 months), and Updated in App.
  - Filter by Police Station, Status, Investigating Officer, Case Age, Modified-only, and global keyword search.
  - PS-wise, Status-wise, and IO-wise breakdown modal.
- **Formatted Excel & CSV Export**:
  - Export **All Cases**, **Filtered View**, or **Updated Cases Only** as `.xlsx` (includes an auto-generated **Summary** sheet) or UTF-8 `.csv`.
- **Offline Auto-Save & Undo**:
  - Automatically saves edits in browser storage (IndexedDB) and supports **Undo** + row-level **Revert**.

## Running Locally

Simply open `index.html` in Chrome, Edge, or any modern browser — no build step or server required.

## Live Hosting (GitHub Pages)

Repository: `https://github.com/Election-maps/UI-Cases-Update`
Live URL (once GitHub Pages is enabled on `main` / root): `https://election-maps.github.io/UI-Cases-Update/`
