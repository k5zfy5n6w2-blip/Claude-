#!/usr/bin/env python3
"""
Henderson Beach Resort — weekly rev_pay_report cleanup.

Usage:
    python build_report.py <input.xlsx> [output.xlsx]

Applies the standard treatment to a raw "rev_pay_report" export:
  1. Drops the blank/day-header separator rows the export tool inserts.
  2. Removes Booked/Canceled row pairs that exactly offset each other
     (same Order Number + Item Id + Event Date, opposite Product Total) —
     these are net-$0 "wash" transactions and just add noise.
  3. Flags any standalone Canceled row that has NO matching Booked row
     anywhere in the pull (a real, unexplained refund worth a second look).
  4. Classifies every remaining line as "Set" or "Add-On" (anything whose
     Product Information starts with "Additional").
  5. Checks the Discounts column for entries, and separately flags any
     $0.00-priced Set/Front-Row booking (a comp) since those often get
     asked about alongside "discounts".
  6. Builds a 4-tab workbook:
       - Daily Summary  (first tab — SUMIFS-driven, two charts, outlier
         flags, and a dynamic Notes section)
       - Cleaned Data   (all surviving rows, original columns + Item Type)
       - Add-Ons        (just the Add-On rows, with a totals row)
       - All Cancellations (every original Canceled row, for refund tracking)

Known product note: "Row 9" = the Orange Oversize Luxury Umbrella (~$200/
set) — a premium line that alone can make a day's total look like an
outlier. Update ROW9_PATTERN below if the resort's premium row changes.
"""
import sys
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference

ROW9_PATTERN = "Row 9*"  # SUMIFS wildcard match on Product Information

ORIG_COLS = ['Property Name', 'Order Number', 'Item Id', 'Status', 'Transaction Date', 'Booked On Date',
             'Guest Name', 'Room', 'Confirmation', 'Booking Operator', 'Event Date', 'Category Group',
             'Category', 'Product Code', 'Last Action At', 'Product Information', 'Quantity', 'Product Price',
             'Product Service Charge', 'Product Tax', 'Product Total', 'Product Ccy', 'Payment Origination',
             'Payment Type', 'Auth Code', 'Payment Amount', 'Paid Service Charge', 'Paid Tax', 'Payment Total',
             'Payment Ccy', 'Payment Ref', 'Rel Payment Ref', 'Discounts']

FONT = 'Arial'
HEADER_FILL = PatternFill('solid', fgColor='1F4E5F')
HEADER_FONT = Font(name=FONT, bold=True, color='FFFFFF', size=10)
BODY_FONT = Font(name=FONT, size=10)
BOLD = Font(name=FONT, bold=True, size=10)
TITLE_FONT = Font(name=FONT, bold=True, size=13, color='1F4E5F')
NOTE_FONT = Font(name=FONT, italic=True, size=9, color='555555')
FLAG_FONT = Font(name=FONT, bold=True, size=10, color='B00000')
MONEY_FMT = '$#,##0.00'
DATE_FMT = 'mm/dd/yy'


def load_and_clean(input_path):
    df = pd.read_excel(input_path, sheet_name=0, header=0)
    tx = df[df['Order Number'].notna()].copy().reset_index(drop=True)
    tx['prod_type'] = tx['Product Information'].astype(str).str.replace(r'\s*-\s*\d+$', '', regex=True)
    tx['is_addon'] = tx['prod_type'].str.startswith('Additional')

    grp_cols = ['Order Number', 'Item Id', 'Event Date']
    matched_idx, standalone_canceled = [], []
    for _, g in tx.groupby(grp_cols):
        statuses = set(g['Status'])
        if len(g) == 2 and statuses == {'Booked', 'Canceled'}:
            b = g[g['Status'] == 'Booked'].iloc[0]
            c = g[g['Status'] == 'Canceled'].iloc[0]
            if abs(b['Product Total'] + c['Product Total']) < 0.01:
                matched_idx.extend(g.index.tolist())
                continue
        if len(g) == 1 and g.iloc[0]['Status'] == 'Canceled':
            standalone_canceled.extend(g.index.tolist())

    cleaned = tx.drop(index=matched_idx).reset_index(drop=True)
    standalone_rows = tx.loc[standalone_canceled]
    return tx, cleaned, len(matched_idx), standalone_rows


def build_workbook(tx, cleaned, n_matched_rows, standalone_rows, output_path):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Cleaned Data"
    headers = ORIG_COLS + ['Item Type']
    ws1.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws1.cell(row=1, column=c)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal='center')

    date_cols = {5, 6, 11}
    money_cols = {18, 19, 20, 21, 26, 27, 28, 29}
    prod_info_letter = get_column_letter(ORIG_COLS.index('Product Information') + 1)

    for i, row in cleaned[ORIG_COLS].iterrows():
        r = i + 2
        ws1.append(list(row.values))
        for c in date_cols:
            ws1.cell(row=r, column=c).number_format = DATE_FMT
        for c in money_cols:
            ws1.cell(row=r, column=c).number_format = MONEY_FMT
        for c in range(1, len(ORIG_COLS) + 1):
            ws1.cell(row=r, column=c).font = BODY_FONT
        it_cell = ws1.cell(row=r, column=len(ORIG_COLS) + 1)
        it_cell.value = f'=IF(ISNUMBER(SEARCH("Additional",{prod_info_letter}{r})),"Add-On","Set")'
        it_cell.font = BODY_FONT

    last_row1 = len(cleaned) + 1
    ws1.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row1}"
    ws1.freeze_panes = "A2"
    for idx, w in enumerate([22,12,10,10,12,12,18,8,14,10,12,32,10,12,20,22,9,10,10,9,10,9,10,10,10,10,10,9,10,10,10,14,9,9], start=1):
        ws1.column_dimensions[get_column_letter(idx)].width = w

    # ---- Add-Ons ----
    ws2 = wb.create_sheet("Add-Ons")
    ao_headers = ['Event Date','Guest Name','Room','Order Number','Item Id','Product Information',
                  'Quantity','Product Price','Product Service Charge','Product Tax','Product Total','Payment Origination']
    ws2.append(ao_headers)
    for c in range(1, len(ao_headers) + 1):
        cell = ws2.cell(row=1, column=c)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
    addons = cleaned[cleaned['is_addon']][ao_headers].reset_index(drop=True)
    for i, row in addons.iterrows():
        r = i + 2
        ws2.append(list(row.values))
        ws2.cell(row=r, column=1).number_format = DATE_FMT
        for c in [8, 9, 10, 11]:
            ws2.cell(row=r, column=c).number_format = MONEY_FMT
        for c in range(1, len(ao_headers) + 1):
            ws2.cell(row=r, column=c).font = BODY_FONT
    total_row2 = len(addons) + 2
    ws2.cell(row=total_row2, column=6, value="TOTAL").font = BOLD
    for c, col_letter in [(8, 'H'), (9, 'I'), (10, 'J'), (11, 'K')]:
        cell = ws2.cell(row=total_row2, column=c, value=f"=SUM({col_letter}2:{col_letter}{total_row2-1})")
        cell.font, cell.number_format = BOLD, MONEY_FMT
    ws2.auto_filter.ref = f"A1:L{len(addons)+1}"
    ws2.freeze_panes = "A2"
    for idx, w in enumerate([12,20,8,12,10,24,9,11,11,10,11,16], start=1):
        ws2.column_dimensions[get_column_letter(idx)].width = w

    # ---- All Cancellations ----
    ws3 = wb.create_sheet("All Cancellations")
    ac_headers = ['Event Date','Guest Name','Order Number','Item Id','Product Information','Product Total','Rel Payment Ref']
    ws3.append(ac_headers)
    for c in range(1, len(ac_headers) + 1):
        cell = ws3.cell(row=1, column=c)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
    canc = tx[tx['Status'] == 'Canceled'][ac_headers].sort_values('Event Date').reset_index(drop=True)
    for i, row in canc.iterrows():
        r = i + 2
        ws3.append(list(row.values))
        ws3.cell(row=r, column=1).number_format = DATE_FMT
        ws3.cell(row=r, column=6).number_format = MONEY_FMT
        for c in range(1, len(ac_headers) + 1):
            ws3.cell(row=r, column=c).font = BODY_FONT
    total_row3 = len(canc) + 2
    ws3.cell(row=total_row3, column=5, value="TOTAL REFUNDED").font = BOLD
    cell = ws3.cell(row=total_row3, column=6, value=f"=SUM(F2:F{total_row3-1})")
    cell.font, cell.number_format = BOLD, MONEY_FMT
    ws3.auto_filter.ref = f"A1:G{len(canc)+1}"
    ws3.freeze_panes = "A2"
    for idx, w in enumerate([12,26,12,10,24,11,14], start=1):
        ws3.column_dimensions[get_column_letter(idx)].width = w

    # ---- Daily Summary ----
    ws = wb.create_sheet("Daily Summary", 0)
    period_start = pd.to_datetime(cleaned['Event Date']).min().strftime('%a %m/%d/%y')
    period_end = pd.to_datetime(cleaned['Event Date']).max().strftime('%a %m/%d/%y')
    ws['A1'] = "Henderson Beach Resort — Weekly Rev/Pay Report Summary"
    ws['A1'].font = TITLE_FONT
    ws['A2'] = f"Period: {period_start} – {period_end}"
    ws['A2'].font = Font(name=FONT, size=10, italic=True)

    headers = ['Event Date','Day','Sets Sales\n(Before Tax/Fees)','Add-On Sales\n(Before Tax/Fees)',
               'Total Sales\nBefore Add-Ons','Total Sales\nAfter Add-Ons','Add-On Sales\n(After Tax)',
               'Row 9 (Big Umbrella)\nSales','Refund $\n(All Cancellations)','Refund\nCount','Flag']
    start_row = 4
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    days = sorted(pd.to_datetime(cleaned['Event Date']).dt.date.unique())
    first_data_row = start_row + 1
    for i, d in enumerate(days):
        r = first_data_row + i
        ws.cell(row=r, column=1, value=d).number_format = 'mm/dd/yy'
        ws.cell(row=r, column=2, value=f'=TEXT(A{r},"ddd")')
        ws.cell(row=r, column=3, value=f'=SUMIFS(\'Cleaned Data\'!R:R,\'Cleaned Data\'!K:K,A{r},\'Cleaned Data\'!AH:AH,"Set")')
        ws.cell(row=r, column=4, value=f'=SUMIFS(\'Cleaned Data\'!R:R,\'Cleaned Data\'!K:K,A{r},\'Cleaned Data\'!AH:AH,"Add-On")')
        ws.cell(row=r, column=5, value=f'=C{r}')
        ws.cell(row=r, column=6, value=f'=C{r}+D{r}')
        ws.cell(row=r, column=7, value=f'=SUMIFS(\'Cleaned Data\'!U:U,\'Cleaned Data\'!K:K,A{r},\'Cleaned Data\'!AH:AH,"Add-On")')
        ws.cell(row=r, column=8, value=f'=SUMIFS(\'Cleaned Data\'!R:R,\'Cleaned Data\'!K:K,A{r},\'Cleaned Data\'!P:P,"{ROW9_PATTERN}")')
        ws.cell(row=r, column=9, value=f"=-SUMIFS('All Cancellations'!F:F,'All Cancellations'!A:A,A{r})")
        ws.cell(row=r, column=10, value=f"=COUNTIFS('All Cancellations'!A:A,A{r})")
        for c in range(1, 11):
            ws.cell(row=r, column=c).font = BODY_FONT
        for c in [3, 4, 5, 6, 7, 8, 9]:
            ws.cell(row=r, column=c).number_format = MONEY_FMT

    last_data_row = first_data_row + len(days) - 1
    for i in range(len(days)):
        r = first_data_row + i
        ws.cell(row=r, column=11,
                value=f'=IF(ABS((F{r}-AVERAGE($F${first_data_row}:$F${last_data_row}))/STDEV($F${first_data_row}:$F${last_data_row}))>1,"Review","")')
        ws.cell(row=r, column=11).font = FLAG_FONT
        ws.cell(row=r, column=11).alignment = Alignment(horizontal='center')

    total_row = last_data_row + 1
    ws.cell(row=total_row, column=1, value="WEEK TOTAL").font = BOLD
    for c in [3, 4, 5, 6, 7, 8, 9, 10]:
        col_letter = get_column_letter(c)
        cell = ws.cell(row=total_row, column=c, value=f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})")
        cell.font = BOLD
        if c != 10:
            cell.number_format = MONEY_FMT

    # ---- Dynamic notes ----
    discounts_n = int(tx['Discounts'].notna().sum())
    comps = cleaned[(~cleaned['is_addon']) & (cleaned['Product Price'] == 0)]
    notes = ["Notes:"]
    if discounts_n:
        notes.append(f"\u2022 Discounts column: {discounts_n} line-item discount(s) recorded this week \u2014 see 'Cleaned Data', filter the Discounts column.")
    else:
        notes.append("\u2022 Discounts column: no line-item discounts recorded this week.")
    if len(comps):
        notes.append(f"\u2022 {len(comps)} booking(s) priced at $0.00 (comped) \u2014 see 'Cleaned Data', filter Product Price = 0.")
    notes.append(f"\u2022 {n_matched_rows} rows ({n_matched_rows//2} matched pairs) removed from source as offsetting Booked/Canceled lines (net $0 revenue impact).")
    if len(standalone_rows):
        for _, row in standalone_rows.iterrows():
            notes.append(f"\u2022 Cancellation with NO matching Booked line anywhere in this pull: {row['Guest Name']}, {pd.to_datetime(row['Event Date']).strftime('%m/%d')}, ${row['Product Total']:.2f} \u2014 kept in totals; worth a source-system check.")
    notes.append("\u2022 Check the 'Flag' column above \u2014 a \"Review\" day is often explained by a cluster of Row 9 (big umbrella) bookings or a refund spike, not a data error. Cross-check columns H (Row 9 Sales) and I/J (Refunds) before assuming something's wrong.")

    note_row = total_row + 2
    for i, n in enumerate(notes):
        cell = ws.cell(row=note_row + i, column=1, value=n)
        cell.font = BOLD if i == 0 else NOTE_FONT
        if i > 0:
            ws.merge_cells(f'A{note_row+i}:K{note_row+i}')

    widths = [11,7,13,13,13,13,13,15,13,9,10]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.row_dimensions[start_row].height = 32

    chart_row = note_row + len(notes) + 2
    chart1 = LineChart()
    chart1.title = "Add-On Sales per Day (Before vs After Tax)"
    chart1.style = 2
    chart1.y_axis.title, chart1.x_axis.title = 'Sales ($)', 'Event Date'
    chart1.add_data(Reference(ws, min_col=4, max_col=4, min_row=start_row, max_row=last_data_row), titles_from_data=True)
    chart1.add_data(Reference(ws, min_col=7, max_col=7, min_row=start_row, max_row=last_data_row), titles_from_data=True)
    chart1.set_categories(Reference(ws, min_col=1, max_col=1, min_row=first_data_row, max_row=last_data_row))
    chart1.width, chart1.height = 16, 9
    ws.add_chart(chart1, f"A{chart_row}")

    chart2 = BarChart()
    chart2.type = "col"
    chart2.title = "Refunds per Day (All Cancellations)"
    chart2.style = 10
    chart2.y_axis.title, chart2.x_axis.title = 'Refund Amount ($)', 'Event Date'
    chart2.add_data(Reference(ws, min_col=9, max_col=9, min_row=start_row, max_row=last_data_row), titles_from_data=True)
    chart2.set_categories(Reference(ws, min_col=1, max_col=1, min_row=first_data_row, max_row=last_data_row))
    chart2.width, chart2.height = 16, 9
    ws.add_chart(chart2, f"L{chart_row}")

    ws.sheet_view.showGridLines = False
    wb.save(output_path)
    return notes


def main():
    if len(sys.argv) < 2:
        print("Usage: python build_report.py <input.xlsx> [output.xlsx]")
        sys.exit(1)
    input_path = sys.argv[1]
    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        stem = input_path.rsplit('/', 1)[-1].rsplit('.', 1)[0]
        stem = stem.replace('_-_EXCEL', '').rstrip('_-')
        output_path = f"{stem}_Cleaned.xlsx"

    tx, cleaned, n_matched_rows, standalone_rows = load_and_clean(input_path)
    notes = build_workbook(tx, cleaned, n_matched_rows, standalone_rows, output_path)

    print(f"Saved: {output_path}")
    print(f"Source rows: {len(tx)}  |  Cleaned rows: {len(cleaned)}  |  Removed (offsetting): {n_matched_rows}")
    print("\n".join(notes))
    print("\nNEXT STEP (required): run scripts/recalc.py from the xlsx skill against the output file,")
    print("then fix anything it flags before delivering the file.")


if __name__ == "__main__":
    main()
