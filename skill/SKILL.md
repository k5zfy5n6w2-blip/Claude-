---
name: henderson-rev-pay-report
description: Cleans up Henderson Beach Resort's weekly "rev_pay_report" beach-rental spreadsheet export (filenames like "Beach_Rentals_MM_DD-MM_DD_YY-EXCEL.xlsx", or any .xlsx with columns Order Number/Item Id/Status/Event Date/Product Information/Product Price...Discounts) and, when reservation-grid screenshots from the ipoolside.com booking system are also provided, cross-references the guest names on those screenshots against the spreadsheet for the matching date. Use this skill automatically whenever the user uploads a Henderson Beach Resort / beach rental / palapa rev_pay_report spreadsheet, or says things like "the weekly report", "this week's rev pay report", "the beach rentals sheet", or "cross-reference these names/screenshots" alongside such a file — don't wait for the user to re-explain the treatment, it's a standing, recurring request.
---

# Henderson Beach Resort — Weekly Rev/Pay Report Cleanup

This is a recurring weekly task. The person sends a raw `rev_pay_report` export
covering ~7 days (Wed–Tue) of beach palapa/set rentals and wants the same
cleanup applied every time, without re-explaining it. Sometimes they also send
screenshots of the live reservation grid (a mobile browser at
`*.ipoolside.com`, header "HENDERSON BEACH RESORT") and want the names on
those screenshots checked against the spreadsheet for one specific date.

## Part 1 — Spreadsheet cleanup (always do this when a rev_pay_report file arrives)

1. Run the bundled script — it does the actual data work:
   ```bash
   python scripts/build_report.py <input.xlsx> <output.xlsx>
   ```
   It prints a summary (row counts, notes) to stdout — read that, don't
   re-derive it by hand.
2. **Mandatory**: recalculate with the xlsx skill's `recalc.py` against the
   output file and confirm `total_errors: 0` before delivering anything:
   ```bash
   python /mnt/skills/public/xlsx/scripts/recalc.py <output.xlsx> 60
   ```
   Fix and re-run if it reports errors — never hand back a file you haven't
   recalculated.
3. Copy the result to `/mnt/user-data/outputs/`, matching the input's naming
   pattern with a `_Cleaned` suffix, and share it with `present_files`.
4. In the chat reply, keep it short — this is a routine weekly deliverable,
   not a new explanation each time. Lead with a compact bullet summary of
   what changed and what's worth a look (pull this straight from the
   script's notes output): rows removed as offsetting pairs, any discounts
   or comps, any standalone unmatched cancellation, and which day(s) got
   flagged "Review" in the Daily Summary tab — plus *why* (usually a
   cluster of Row 9 bookings or a refund spike, not an error).

### What the script does, if you need to explain it or adjust something by hand

- **Row identity**: a row is a real transaction only if `Order Number` is
  populated — the export inserts blank rows and day-header rows (only
  `Event Date` filled) as visual separators; both get dropped.
- **Event Date vs Transaction Date**: `Event Date` is the day of use (the
  beach reservation date) — this is what everything gets grouped/summed by.
  `Transaction Date` is when that line was actually booked/canceled, and can
  be weeks earlier. The same `Order Number` + `Item Id` can legitimately
  appear under more than one `Event Date` (multi-day bookings) — a
  cancellation in one day's block does not cancel the same item in another
  day's block.
- **Offsetting pairs** ("remove Booked/Canceled lines that offset each
  other"): group by (`Order Number`, `Item Id`, `Event Date`); if exactly
  one `Booked` and one `Canceled` row share that key and their `Product
  Total` values are exact opposites, both rows are a net-$0 wash and get
  removed. A `Canceled` row with no matching `Booked` row anywhere in the
  pull is a **real, standalone refund** — keep it in the totals, but flag it
  by name/date/amount in the notes; it's usually a genuine data anomaly
  worth a source-system check, not something to silently absorb.
- **Add-On vs Set**: `Product Information` starting with "Additional" (e.g.
  "Additional Chair", "Additional Umbrella", "Additional Table") is an
  Add-On; everything else (`Row N Set`, `Front Row Beach Set`) is a Set.
  This is computed with an in-sheet formula on the Cleaned Data tab
  (`Item Type` column), not hardcoded, so it stays correct if new product
  names show up.
- **Discounts**: check the literal `Discounts` column first (often empty —
  say so plainly rather than treating "no discounts" as an incomplete
  answer). Separately flag any $0.00-priced Set/Front-Row booking as a
  comp — related, but not the same thing, so don't conflate the two in the
  notes.
- **"Before tax and fees"** = `Product Price` alone (excludes `Product
  Service Charge` and `Product Tax`). "After tax" for Add-Ons = `Product
  Total` (price + service charge + tax).
- **Outlier flag**: `|z-score| > 1` on "Total Sales After Add-Ons" across
  the week's days. Before treating a flagged day as a problem, check the
  Row 9 (Big Umbrella) column and the refund columns for that day first —
  a Row 9 cluster or a refund spike is the far more common explanation.
  **Row 9 = the Orange Oversize Luxury Umbrella, ~$200/set** — a premium
  line roughly 3–4x a standard set's price, so even 3–4 bookings will swing
  a day's total noticeably. If the resort's premium/high-ticket row number
  ever changes, update `ROW9_PATTERN` near the top of `build_report.py`.
- **Tab layout**: Daily Summary (first — formulas + 2 charts: Add-On sales
  before/after tax per day, and Refunds per day computed from *every*
  original Canceled row, not just the ones left after offset-pair removal),
  Cleaned Data (all original columns + Item Type), Add-Ons (just Add-On
  rows, with a totals row), All Cancellations (every Canceled row, for
  refund tracking/audit).
- **Style**: Arial, `$#,##0.00` currency format, dark-teal bold header row,
  frozen header + autofilter on every tab, formulas (not hardcoded sums) —
  match this if extending the workbook by hand.

## Part 2 — Cross-referencing reservation-grid screenshots (when provided)

The person sometimes sends mobile screenshots of the live ipoolside.com
booking grid for one date and asks whether "the names match the document."

1. **Identify the target date** from the screenshot's column header (e.g.
   "Tue 8/25/26") — screenshots may show different filters (a location/row
   filter like "Henderson Beach Resort Private Beach", "Front Row...", or a
   specific product like "Orange Oversize Luxury Umbrella") and colored
   cells (yellow = named/assigned, gray = empty, purple/orange =
   unavailable).
2. **Extract every name shown**, with its Row/Set (or Front Row Set)
   number. Names appear as `H: Lastname` (hotel guest) or `G: Lastname`
   (outside guest), sometimes with a `PAID (CC)` suffix.
3. **It is normal for multiple screenshots of the same date/row-range to
   show different, non-overlapping names for the same Set number** — the
   grid can hold more than one legitimate booking per physical set (e.g. an
   AM and a PM slot). Don't treat this as a screenshot error; aggregate
   every name across all screenshots given for that date instead of picking
   one screenshot as "correct."
4. **Cross-reference** each extracted last name against the `Guest Name`
   column on the Cleaned Data tab, filtered to that `Event Date` (use the
   *cleaned*, active rows — a name that only shows up as a fully-offset
   Booked/Canceled pair correctly won't appear on the live grid either).
5. **Report**: confirm the overall match plainly first. Then call out, by
   exception, anything that needed a second look — a screenshot name with
   no matching booking that date, or a probable **source-data typo**: check
   whether the same guest (trace by `Order Number`) is spelled differently
   on other dates in the same file before flagging something as a real
   mismatch, since the grid and the report pull from the same system and
   spelling slips are more common than a genuinely missing booking. An
   empty/purple cell in the screenshot with no matching active booking is
   expected, not a bug, if the raw (uncleaned) data shows that item was
   booked and then canceled.
6. Keep the chat reply short and exception-first — a full name-by-name
   table isn't needed when everything matches; lead with the answer.

## Notes

- This skill assumes the export's column schema stays stable (33 columns,
  header on row 1: `Property Name, Order Number, Item Id, Status,
  Transaction Date, Booked On Date, Guest Name, Room, Confirmation, Booking
  Operator, Event Date, Category Group, Category, Product Code, Last Action
  At, Product Information, Quantity, Product Price, Product Service Charge,
  Product Tax, Product Total, Product Ccy, Payment Origination, Payment
  Type, Auth Code, Payment Amount, Paid Service Charge, Paid Tax, Payment
  Total, Payment Ccy, Payment Ref, Rel Payment Ref, Discounts`). If a new
  export doesn't match this, say so before running the script rather than
  forcing it through.
- If the person asks for something beyond this standing treatment (a new
  cut of the data, a different chart, a different date range), just do it
  directly — this skill covers the routine baseline, not a ceiling.
