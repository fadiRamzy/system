# Technical report — feasibility study web application

Live URL: **https://fadiramzy.github.io/system/**
Repository: `fadiRamzy/system` (renamed from `priavte`), branch `main`.

## 1. Sheets implemented
All 14 worksheets are implemented, each as its own section with its own tab. The list with per-sheet details is in
`docs/WORKBOOK_ANALYSIS.md`.

## 2. Formulas verified
All **136,249** formula cells (1,694 distinct formulas) are recomputed by `app/js/engine.js`. The engine compiles
each formula; nothing is approximated or read back from cached values.

It follows Excel semantics:
- Blank cells count as 0. An `IF` without an else branch returns FALSE.
- Comparison order is number < text < boolean. Text comparisons ignore case. Equality is tested at 15 significant
  digits.
- Errors propagate left-first.
- A range used where a single value is expected takes the value in the same row or column as the formula
  (implicit intersection).
- `SUMIF` criteria support wildcards and operators.
- `IRR` uses Newton's method (20 iterations, tolerance 1e-7) and returns `#NUM!` when there is no sign change.
- Results that differ from 0 only by floating-point noise from `+`/`-` show as 0.
- Values too small to represent (underflow) become 0.

## 3. Calculation discrepancies
- **Against the values Excel saved in the workbook:** 136,249 / 136,249 identical, 0 mismatches (the CI gate).
- **Against LibreOffice:** 24 synthetic input scenarios (dense, sparse, zeros, negatives, fractions, large values,
  text in numeric cells, realistic, decimals) were recomputed independently in LibreOffice at full precision.
  - Per formula, each formula evaluated on the reference's own inputs: **0 unexplained mismatches.**
  - The only differences are three documented cases where LibreOffice itself differs from Excel. In each, the app
    follows Excel:
    1. Excel returns the boolean FALSE; LibreOffice has no boolean type and returns 0.
       Cell: `مسودة التسليم!K3253`, in the all-zeros scenario.
    2. For an error combined with another error (`#REF! − #VALUE!`), Excel returns the left error; LibreOffice
       returns the right one. Cells: `ملخص جدول الاهلاك!U53:U61`, only when text is typed into numeric cells.
    3. Discounting with an extreme negative rate: the power underflows to 0, so Excel gives `#DIV/0!` while
       LibreOffice gives `#NUM!`. Cells: `التدفقات الداخلة والخارجة!D25:D34`, only with inputs of about −13,000%.
       This is the one class not confirmed against Excel itself: there was no Excel available to recalculate
       synthetic inputs.
  - End to end (whole chain): totals agree to about 15 significant digits. The small residuals come from summation
    order (LibreOffice uses compensated summation; Excel and this app add left to right). They are amplified only
    where large totals cancel each other.

Six scenarios and the Excel cached values are committed as compressed fixtures. CI reruns both checks on every push
and blocks the deployment if any check fails.

## 4. Testing results
| Suite | Result |
|---|---|
| `tests/baseline.mjs`: all formulas vs Excel's stored values | 0 / 136,249 mismatches |
| `tests/compare-scenarios.mjs`: 24 LibreOffice scenarios (6 committed) | 0 unexplained; only the 3 known deviation classes above |
| `tests/e2e.py`: Chromium end-to-end, 41 checks | 41 passed |
| `tests/live_smoke.py`: against the deployed URL, in GitHub Actions | passed |

The e2e suite covers:
- **Access:** wrong and correct password, 12-hour session length, expiry and tampering, logout.
- **All sheets:** all 14 sheets render.
- **Editing:** edits recalculate dependent cells (checked against a fresh full recalculation); formula cells are
  protected; validation rejects bad values; the list dropdown; undo and redo.
- **Persistence:** autosave, reload, full browser restart, offline reload.
- **Studies and backups:** backup export with checksum; restore; rejection of a tampered backup; new study.
- **Printing:** print-all page count, plus real PDF output for every sheet (page count, paper, orientation, no app
  controls).

Run `JADWA_PW=<password> python3 tests/e2e.py` with `app/` served on `localhost:8765`.

## 5. Data persistence
- Data is stored in IndexedDB (`jadwa`, schema v1) with `studies` and `meta` stores. Writes use transactions with
  error reporting.
- Autosave runs 350 ms after each edit, and pending changes are flushed when the page closes or is hidden.
- The app asks the browser for persistent storage (`navigator.storage.persist()`).
- Only the user's inputs are stored, as differences from the template. All results are recomputed on load.
- Several studies can be kept, duplicated, renamed and deleted (with confirmation).
- **Backup:** a JSON file with a SHA-256 checksum. **Restore** validates the format, schema and checksum.
- An `.xlsx` filled with the same template can be imported as a new study. The file is read locally in the browser
  and never uploaded.
- A service worker caches the app, so it reloads and calculates offline after the first visit.

## 6. Session behaviour
- The session lasts 12 hours (43,200 s) from login. It is checked every 15 s and on load; at expiry the app locks
  automatically.
- A session that claims to run longer than 12 hours is rejected.
- Logout and expiry remove only the session key (`jadwa.session.v1`). **Study data is never deleted** (tested).

## 7. Native access control status
Not available. The repository is public under a personal account. GitHub only offers access-controlled
("private") Pages to organizations on GitHub Enterprise Cloud. On free plans, a private repository cannot publish
Pages at all. So the site is **publicly reachable**, and the fallback password screen is used.

## 8. Security limitations
The password screen is a **basic deterrent, not security**.
- Anyone who opens the URL can download the application files, including `model.json` (the empty template's
  layout, labels and formulas).
- The password is checked in the browser, against a PBKDF2 hash (210,000 iterations). The plaintext password is
  not in the repository.
- Data typed by users stays in each user's own browser (IndexedDB). It is never sent to GitHub or anywhere else.
- The template contains the text "M.Akram" in a cell header, which is published as part of the template. Remove
  it from the workbook if it should not be public.
- The SAMA logo is not published.
- The workbook, extraction tool, tests and docs are not published (CI checks that each returns 404).

## 9. Printing
- Excel's page setup is reproduced per sheet:
  - print area, paper size (A4/A3/Letter) and orientation;
  - scale or fit-to-page, margins, centring;
  - manual row and column breaks, down-then-over page order;
  - footer codes, or page numbers when no footer is set;
  - repeated table headers in `مسودة التسليم`.
- Pages with nothing to print are skipped, as Excel does.
- Print options: the current sheet or all sheets, with continuous page numbering. An optional "fit to page width"
  mode is offered.
- Page counts per sheet:

| Sheet | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Pages | 128 | 30 | 2 | 104 | 3 | 1 | 1 | 1 | 1 | 1 | 2 | 1 | 3 | 1 |

- These match LibreOffice's export, except sheet 1. There LibreOffice also prints 8 completely empty pages, which
  are skipped here.

## 10. Commit hash
Shown in the repository history. The final commit is listed in the completion message.

## 11. Push to main
Done directly on `main`: no branches, no force-push.

## 12. Deployment status
Deployed and verified.
- Pages is configured in the repository as "deploy from branch `main` /". The workflow token is not allowed to
  change that setting (HTTP 403).
- A `_config.yml` therefore limits the branch build to `app/`, and the site root redirects to `app/`.
- The Actions workflow also deploys `app/` as a Pages artifact. If the source is switched to **GitHub Actions**
  (Settings → Pages), the app is served at the root URL.
- Either way, the post-deploy check confirms that every live file matches the repository.

## 13. Final URL
https://fadiramzy.github.io/system/

## 14. Known limitations
- Excel UI features the template does not use are not implemented: sorting, inserting/deleting rows, editing
  formulas.
- Arabic text uses Sakkal Majalla when installed (Windows). Other systems fall back to similar fonts, so wrapped
  labels may break differently.
- The live site could not be opened from the build sandbox. Live checks run inside GitHub Actions instead (file
  comparison plus a headless-browser smoke test).

## Update: user formulas, navigation, ratios page, charts

- **User formulas** (`app/js/userformula.js`): any non-built-in cell accepts an Excel A1 formula (`=...`). They are stored as text in the study (`study.inputs`), compiled separately from the built-in templates and added to the same dependency order, so built-in cells that read such a cell recalculate. Circular entries are rejected. Built-in formulas are never shown in the formula bar and cannot be edited, cleared or overwritten.
- **Sidebar**: sheet numbers and page numbers are stripped from the labels; a toggle in the top bar hides and shows the whole sidebar.
- **Study menu**: only "دراسة جديدة" and "حذف الدراسة".
- **Ratios page**: "center across selection" alignment is now honoured on screen and in print.
- **Charts**: the two workbook charts (3D clustered cylinders) are drawn as live SVG on screen and in print from `chart.props` (read from the chart XML by `tools/chartprops.py`; `tools/patch_charts.py` added them to the existing `model.json` without re-extracting).
- Caveat: `model.json` is a public static file and still contains the built-in formula templates; the interface hides them but this is not a security boundary.
