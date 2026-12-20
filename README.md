# AI Excel Data Cleaner & Deduplicator (Desktop)

Offline Electron app. No internet, no server, no Vercel. Customer data never leaves their computer.

## 1. First-time setup (you, the seller)
    npm install
    npm run license:init        # ONE TIME. Creates your secret signing key.

This creates:
- seller/private.pem  -> SECRET. Back it up. Never share it. It is NOT packaged into the app.
- public-key.json     -> bundled into the app so it can verify keys offline.
(If you lose private.pem you cannot issue keys that work with already-sold copies.)

## 2. Test the app
    npm start

## 3. Build the installer you sell
    npm run dist:win     (run on Windows -> .exe in dist/)
    npm run dist:mac     (run on a Mac   -> .dmg in dist/)

## 4. Sell: create a license key for each customer
    npm run license:keygen -- --name "Ali Khan" --email ali@mail.com
Options:
    --days 365                       expires after 365 days (omit = lifetime)
    --plan pro                       label shown in the app
    --machine XXXX-XXXX-XXXX-XXXX    lock the key to ONE computer (customer sends you the
                                     Machine ID shown in the Activate License window)
Every key you create is logged in seller/issued.csv.
Send the printed key to the customer. They click "Activate License", paste it, done - works offline.

## Free mode (no key)
Everything works, but the downloaded Excel contains only the first 25 rows.
Change the limit: FREE_LIMIT in src/App.jsx.

## Large files (millions of rows)
- Files over 6 MB (.xlsx / .csv / .tsv) switch to Large File Mode automatically. The file is streamed from disk and results are written straight to a folder you choose, so memory stays low.
  Tested: 1.1 million rows cleaned in about 20 seconds, around 400 MB of memory.
- Live progress: percentage, rows processed, speed, elapsed time, time left, and live Clean / Duplicate / Incomplete / Invalid counters. For several files it shows "File 2 of 5".
- Output files (only the ones that have rows): Cleaned Data, Removed Duplicates, Incomplete Rows, Invalid Data, one "Missing - <Column>" file per mandatory column (tap the columns under "Filter Incomplete Records"), and Summary.xlsx.
- Output format: Excel or CSV. Excel allows 1,048,576 rows per sheet, so bigger results continue on "Data 2", "Data 3"... automatically. For 2 million+ rows CSV is the simplest choice.
- Without a license: only the first 1,000 rows are processed and each output file holds 25 rows (free demo).
- Large File Mode reads the first sheet, keeps the first record of each duplicate group, and does not keep the Change Log or the Duplicate Review window (those are for files under 6 MB).

## Features (selling points)
- Reads .xlsx / .xls / .csv, multi-sheet workbooks (pick the sheet), any number of columns
- Detects columns, asks what output you need: Fully Clean Sheet or only the columns you pick
- Removes incomplete rows (you choose the mandatory columns), duplicates by composite key
- Validates emails and dates, moves bad rows to an Invalid Data tab
- Formats phones (US +1 / Pakistan +92 / UK +44), currency ($ / EUR / GBP / Rs), dates (YYYY-MM-DD), Title Case
- Fuzzy duplicates: finds similar names (Jon Smith = John Smith) with the same phone/ID; Strict / Balanced / Loose
- Duplicate Review: the app ASKS before removing duplicates. Rows with the same information are shown together (all columns visible). Press "Keep this one" on the row you want, or "Keep all", then APPLY. Bulk buttons: keep first / keep latest / keep all
- Presets: save your cleaning setup for repeat clients and apply it in one click
- Batch mode: select several files at once (any size); each gets its own result folder with all the files above; progress shows File N of M (license required)
- Missing Data by Column: see how many rows miss each column and download each list separately
- Change Log: every cell that was changed, before and after (audit trail)
- Export: cleaned .xlsx, cleaned .csv, or Full Report workbook (Cleaned, Duplicates, Incomplete, Invalid, Change Log, Summary)
- 100% offline, license keys, free demo mode (25 rows)

## How customers use it
1. Upload .xlsx / .xls / .csv - columns are detected.
2. Choose "Fully Clean Sheet" or "Selected Columns Only".
3. Cleaning + duplicate removal run, then Download Cleaned Excel opens a Save dialog.

Source: src/App.jsx (UI + cleaning engine), main.js / preload.js / license.js (desktop shell + licensing).

## Notes
- The app starts empty (no sample data). Use "Open File…" or drag a file in. The refresh button resets everything.
- For files under 6 MB every setting (rules, required columns, phone format, fuzzy, etc.) re-applies instantly. Click the metric cards to jump to those rows.
