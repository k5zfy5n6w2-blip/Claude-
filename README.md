# Henderson Beach Resort — Weekly Report App

A small local web app that wraps the `henderson-rev-pay-report` Claude Code
skill: upload the weekly `rev_pay_report` .xlsx export, get back a cleaned
4-tab workbook, and (optionally) cross-reference ipoolside.com reservation-
grid screenshots against it.

## What it does

1. **Upload** this week's `rev_pay_report` .xlsx export (drag-and-drop or
   click to browse).
2. **Process** runs the skill's cleanup (`skill/scripts/build_report.py`):
   drops separator rows, removes offsetting Booked/Canceled pairs, flags
   standalone cancellations, classifies Set vs. Add-On, and builds the
   4-tab workbook (Daily Summary, Cleaned Data, Add-Ons, All Cancellations).
3. The app then tries to **recalculate the workbook's formulas** with a
   local LibreOffice install and checks for `#REF!`/`#VALUE!`/etc. errors
   before you download it (see *Recalculation check* below).
4. If you also drop in **reservation-grid screenshots**, the app sends them
   (plus the cleaned guest roster) to the Claude API to extract names and
   cross-reference them against the matching date — same logic as Part 2 of
   the skill.
5. The page shows the summary notes, the recalculation result, a download
   link for the cleaned file, and the cross-reference result.

## Setup

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

**Screenshot cross-reference (optional)** — needs a Claude API key:

```bash
export ANTHROPIC_API_KEY=sk-ant-...
```

Without it, the spreadsheet cleanup still works fully; uploading screenshots
just shows a message asking you to set the key.

**Recalculation check (optional)** — needs [LibreOffice](https://www.libreoffice.org/download/)
installed and `soffice` on your `PATH`. Without it, the app skips the check
and tells you to verify the file opens cleanly in Excel/Sheets yourself.

## Run

```bash
python app.py
```

Then open **http://127.0.0.1:5050**.

## Project layout

```
app.py                          Flask server (upload, process, download)
templates/index.html            Single-page UI
static/style.css, static/app.js
skill/
  SKILL.md                      The skill's own instructions (reference)
  scripts/
    build_report.py             The skill's cleanup script, unmodified
    recalc_check.py             Formula-recalculation check via LibreOffice
    cross_reference.py          Screenshot cross-reference via the Claude API
```

## Notes

- `build_report.py` assumes Row 9 = the premium/oversize umbrella row. If
  that changes at the resort, update `ROW9_PATTERN` near the top of the
  file (see `SKILL.md` for context).
- `recalc_check.py` is a small, standalone script written for this app —
  it is **not** Anthropic's `recalc.py` from the xlsx skill bundled with
  Claude.ai, which is proprietary and isn't meant to be copied outside the
  Claude.ai/Claude Code environment. It uses the same idea (force
  LibreOffice to recompute formulas headlessly, then scan for error
  strings) but is a fresh implementation.
- Uploaded files and generated reports are written to `uploads/` and
  `outputs/` (git-ignored, created on first run) and are not cleaned up
  automatically — delete them periodically if disk space matters.
