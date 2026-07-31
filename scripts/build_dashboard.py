import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.worksheet.table import Table, TableStyleInfo

SRC = '/mnt/user-data/uploads/Distance_Education.csv'
OUT = '/home/claude/Distance_Education_Dashboard.xlsx'

df = pd.read_csv(SRC, encoding='latin1')

# ---------- styling constants ----------
FONT_NAME = 'Arial'
NAVY = '1F3864'
BLUE = '2E75B6'
LIGHT_BLUE = 'DCE6F1'
GREY = 'F2F2F2'
WHITE = 'FFFFFF'
GOLD = 'BF8F00'

header_fill = PatternFill('solid', fgColor=NAVY)
header_font = Font(name=FONT_NAME, size=11, bold=True, color=WHITE)
title_font = Font(name=FONT_NAME, size=18, bold=True, color=NAVY)
subtitle_font = Font(name=FONT_NAME, size=11, italic=True, color='595959')
kpi_label_font = Font(name=FONT_NAME, size=10, bold=True, color='595959')
kpi_value_font = Font(name=FONT_NAME, size=20, bold=True, color=NAVY)
section_font = Font(name=FONT_NAME, size=13, bold=True, color=NAVY)
thin = Side(style='thin', color='BFBFBF')
border = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()

# =====================================================================
# SHEET 1: Raw Data
# =====================================================================
ws_raw = wb.active
ws_raw.title = 'Raw Data'

cols = list(df.columns)
for j, c in enumerate(cols, start=1):
    cell = ws_raw.cell(row=1, column=j, value=c)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws_raw.freeze_panes = 'A2'
ws_raw.row_dimensions[1].height = 32

for i, row in enumerate(df.itertuples(index=False), start=2):
    for j, val in enumerate(row, start=1):
        c = ws_raw.cell(row=i, column=j, value=val)
        c.font = Font(name=FONT_NAME, size=10)

n_rows = len(df) + 1
# column widths
widths = {'LEA_STATE':9,'LEA_STATE_NAME':16,'LEAID':10,'LEA_NAME':30,'LEA_ADDRESS':26,
          'LEA_CITY':16,'LEA_ZIP':9,'CJJ':7,'LEA_DISTED_IND':10}
for j, c in enumerate(cols, start=1):
    ws_raw.column_dimensions[get_column_letter(j)].width = widths.get(c, 11)

tab = Table(displayName='RawData', ref=f'A1:{get_column_letter(len(cols))}{n_rows}')
tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
ws_raw.add_table(tab)

# Note about sentinel value
note_row = n_rows + 2
ws_raw.cell(row=note_row, column=1, value='Note: -9 = data not applicable / not reported (district does not offer distance education, per LEA_DISTED_IND = "No").').font = Font(name=FONT_NAME, size=9, italic=True, color='808080')
ws_raw.cell(row=note_row+1, column=1, value='Source: U.S. Department of Education, Office for Civil Rights (CRDC) — Distance Education Enrollment by LEA.').font = Font(name=FONT_NAME, size=9, italic=True, color='808080')

col_letter = {c: get_column_letter(j) for j, c in enumerate(cols, start=1)}
print('Column letters:', col_letter)
print('n_rows', n_rows)

# =====================================================================
# SHEET 2: State Summary  (formula-driven from Raw Data)
# =====================================================================
ws_sum = wb.create_sheet('State Summary')

states = df[['LEA_STATE', 'LEA_STATE_NAME']].drop_duplicates().sort_values('LEA_STATE_NAME').reset_index(drop=True)
n_states = len(states)

headers = [
    'State', 'State Name', 'Total LEAs', 'LEAs Offering Distance Ed', '% LEAs Offering',
    'Male Enrollment', 'Female Enrollment', 'Total Enrollment',
    'Hispanic', 'American Indian/AK Native', 'Asian', 'Native HI/Pacific Isl.',
    'Black', 'White', 'Two or More Races',
    'LEP Enrollment', 'IDEA (Disability) Enrollment',
    '% Female', '% LEP of Total', '% IDEA of Total'
]
for j, h in enumerate(headers, start=1):
    cell = ws_sum.cell(row=1, column=j, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws_sum.freeze_panes = 'A2'
ws_sum.row_dimensions[1].height = 40

def rd(colname):
    return f"'Raw Data'!{col_letter[colname]}:{col_letter[colname]}"

first_data_row = 2
for i, row in states.iterrows():
    r = first_data_row + i
    ws_sum.cell(row=r, column=1, value=row['LEA_STATE'])
    ws_sum.cell(row=r, column=2, value=row['LEA_STATE_NAME'].title())
    A = f'A{r}'
    ws_sum.cell(row=r, column=3, value=f'=COUNTIF({rd("LEA_STATE")},{A})')
    ws_sum.cell(row=r, column=4, value=f'=COUNTIFS({rd("LEA_STATE")},{A},{rd("LEA_DISTED_IND")},"Yes")')
    ws_sum.cell(row=r, column=5, value=f'=IFERROR(D{r}/C{r},0)')
    ws_sum.cell(row=r, column=6, value=f'=SUMIFS({rd("TOT_DISTEDENR_M")},{rd("LEA_STATE")},{A},{rd("TOT_DISTEDENR_M")},">=0")')
    ws_sum.cell(row=r, column=7, value=f'=SUMIFS({rd("TOT_DISTEDENR_F")},{rd("LEA_STATE")},{A},{rd("TOT_DISTEDENR_F")},">=0")')
    ws_sum.cell(row=r, column=8, value=f'=F{r}+G{r}')

    def race_formula(mcol, fcol, A=A):
        m = f'SUMIFS({rd(mcol)},{rd("LEA_STATE")},{A},{rd(mcol)},">=0")'
        f = f'SUMIFS({rd(fcol)},{rd("LEA_STATE")},{A},{rd(fcol)},">=0")'
        return f'={m}+{f}'
    ws_sum.cell(row=r, column=9, value=race_formula('LEA_DISTEDENR_HI_M', 'LEA_DISTEDENR_HI_F'))
    ws_sum.cell(row=r, column=10, value=race_formula('LEA_DISTEDENR_AM_M', 'LEA_DISTEDENR_AM_F'))
    ws_sum.cell(row=r, column=11, value=race_formula('LEA_DISTEDENR_AS_M', 'LEA_DISTEDENR_AS_F'))
    ws_sum.cell(row=r, column=12, value=race_formula('LEA_DISTEDENR_HP_M', 'LEA_DISTEDENR_HP_F'))
    ws_sum.cell(row=r, column=13, value=race_formula('LEA_DISTEDENR_BL_M', 'LEA_DISTEDENR_BL_F'))
    ws_sum.cell(row=r, column=14, value=race_formula('LEA_DISTEDENR_WH_M', 'LEA_DISTEDENR_WH_F'))
    ws_sum.cell(row=r, column=15, value=race_formula('LEA_DISTEDENR_TR_M', 'LEA_DISTEDENR_TR_F'))
    ws_sum.cell(row=r, column=16, value=race_formula('LEA_DISTEDENR_LEP_M', 'LEA_DISTEDENR_LEP_F'))
    ws_sum.cell(row=r, column=17, value=race_formula('LEA_DISTEDENR_IDEA_M', 'LEA_DISTEDENR_IDEA_F'))
    ws_sum.cell(row=r, column=18, value=f'=IFERROR(G{r}/H{r},0)')
    ws_sum.cell(row=r, column=19, value=f'=IFERROR(P{r}/H{r},0)')
    ws_sum.cell(row=r, column=20, value=f'=IFERROR(Q{r}/H{r},0)')

    for j in range(1, 21):
        c = ws_sum.cell(row=r, column=j)
        c.font = Font(name=FONT_NAME, size=10)
        c.border = border
        if j == 1:
            c.alignment = Alignment(horizontal='center')
        if j in (5, 18, 19, 20):
            c.number_format = '0.0%'
        if j in (3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17):
            c.number_format = '#,##0'

last_data_row = first_data_row + n_states - 1
total_row = last_data_row + 1

ws_sum.cell(row=total_row, column=1, value='TOTAL').font = Font(name=FONT_NAME, size=10, bold=True)
ws_sum.cell(row=total_row, column=2, value='United States').font = Font(name=FONT_NAME, size=10, bold=True)
for j in [3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    col = get_column_letter(j)
    c = ws_sum.cell(row=total_row, column=j, value=f'=SUM({col}{first_data_row}:{col}{last_data_row})')
    c.font = Font(name=FONT_NAME, size=10, bold=True)
    c.number_format = '#,##0'
    c.fill = PatternFill('solid', fgColor=LIGHT_BLUE)
ws_sum.cell(row=total_row, column=5, value=f'=IFERROR(D{total_row}/C{total_row},0)').number_format = '0.0%'
ws_sum.cell(row=total_row, column=18, value=f'=IFERROR(G{total_row}/H{total_row},0)').number_format = '0.0%'
ws_sum.cell(row=total_row, column=19, value=f'=IFERROR(P{total_row}/H{total_row},0)').number_format = '0.0%'
ws_sum.cell(row=total_row, column=20, value=f'=IFERROR(Q{total_row}/H{total_row},0)').number_format = '0.0%'
for j in [1, 2, 5, 18, 19, 20]:
    c = ws_sum.cell(row=total_row, column=j)
    c.font = Font(name=FONT_NAME, size=10, bold=True)
    c.fill = PatternFill('solid', fgColor=LIGHT_BLUE)

sum_widths = [8, 22, 11, 13, 13, 13, 13, 14, 11, 15, 10, 14, 10, 10, 13, 12, 15, 10, 12, 12]
for j, w in enumerate(sum_widths, start=1):
    ws_sum.column_dimensions[get_column_letter(j)].width = w

ws_sum.conditional_formatting.add(
    f'H{first_data_row}:H{last_data_row}',
    DataBarRule(start_type='min', end_type='max', color=BLUE)
)
ws_sum.conditional_formatting.add(
    f'E{first_data_row}:E{last_data_row}',
    ColorScaleRule(start_type='min', start_color='F8696B', end_type='max', end_color='63BE7B')
)

tab2 = Table(displayName='StateSummary', ref=f'A1:{get_column_letter(len(headers))}{last_data_row}')
tab2.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
ws_sum.add_table(tab2)

# Hidden helper columns for tie-break ranking (used by Dashboard charts)
ws_sum['V1'] = 'Enroll_TB'
ws_sum['W1'] = 'Offer_TB'
for j in ('V', 'W'):
    ws_sum[f'{j}1'].font = Font(name=FONT_NAME, size=9, italic=True, color='808080')
for i in range(n_states):
    r = first_data_row + i
    ws_sum.cell(row=r, column=22, value=f'=H{r}+ROW()/10000000')   # V: enrollment tiebreak
    ws_sum.cell(row=r, column=23, value=f'=E{r}+ROW()/10000000')   # W: % offering tiebreak
ws_sum.column_dimensions['V'].hidden = True
ws_sum.column_dimensions['W'].hidden = True

SUM_SHEET = 'State Summary'
print('State Summary rows', first_data_row, last_data_row, 'total row', total_row)

wb.save(OUT)
print('State Summary sheet done')

# =====================================================================
# SHEET 3: Dashboard
# =====================================================================
ws_dash = wb.create_sheet('Dashboard')
wb.move_sheet('Dashboard', offset=-2)  # put Dashboard first
ws_dash.sheet_view.showGridLines = False

# Title
ws_dash.merge_cells('B2:M2')
ws_dash['B2'] = 'Distance Education Enrollment — National Dashboard'
ws_dash['B2'].font = title_font
ws_dash.merge_cells('B3:M3')
ws_dash['B3'] = 'U.S. Department of Education, Office for Civil Rights (CRDC) — District-Level Distance Education Enrollment'
ws_dash['B3'].font = subtitle_font

# ---- KPI cards ----
kpi_defs = [
    ('Total Districts (LEAs)', f"='{SUM_SHEET}'!C{total_row}", '#,##0'),
    ('Districts Offering Distance Ed', f"='{SUM_SHEET}'!D{total_row}", '#,##0'),
    ('% Districts Offering', f"='{SUM_SHEET}'!E{total_row}", '0.0%'),
    ('Total Students in Distance Ed', f"='{SUM_SHEET}'!H{total_row}", '#,##0'),
    ('% Female Enrollment', f"='{SUM_SHEET}'!R{total_row}", '0.0%') if False else ('% Female Enrollment', f"='{SUM_SHEET}'!R{total_row}", '0.0%'),
    ('% LEP Students', f"='{SUM_SHEET}'!S{total_row}", '0.0%'),
]
# fix: correct column letters for % Female(R), % LEP(S), % IDEA(T) per State Summary layout
kpi_defs = [
    ('Total Districts (LEAs)', f"='{SUM_SHEET}'!C{total_row}", '#,##0'),
    ('Districts Offering Distance Ed', f"='{SUM_SHEET}'!D{total_row}", '#,##0'),
    ('% Districts Offering', f"='{SUM_SHEET}'!E{total_row}", '0.0%'),
    ('Total Students in Distance Ed', f"='{SUM_SHEET}'!H{total_row}", '#,##0'),
    ('% Female Enrollment', f"='{SUM_SHEET}'!R{total_row}", '0.0%'),
    ('% LEP Students', f"='{SUM_SHEET}'!S{total_row}", '0.0%'),
]

card_col_start = 2  # column B
card_width = 2  # each card spans 2 columns
row_top = 5
row_bot = 8
for idx, (label, formula, fmt) in enumerate(kpi_defs):
    c0 = card_col_start + idx * (card_width + 0)
    col_l = get_column_letter(c0)
    col_r = get_column_letter(c0 + 1)
    ws_dash.merge_cells(f'{col_l}{row_top}:{col_r}{row_top+1}')
    cell = ws_dash[f'{col_l}{row_top}']
    cell.value = label
    cell.font = kpi_label_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.fill = PatternFill('solid', fgColor=GREY)
    ws_dash.merge_cells(f'{col_l}{row_top+2}:{col_r}{row_bot}')
    vcell = ws_dash[f'{col_l}{row_top+2}']
    vcell.value = formula
    vcell.font = kpi_value_font
    vcell.number_format = fmt
    vcell.alignment = Alignment(horizontal='center', vertical='center')
    vcell.fill = PatternFill('solid', fgColor=GREY)
    for rr in range(row_top, row_bot+1):
        for cc in (c0, c0+1):
            ws_dash.cell(row=rr, column=cc).border = border

for idx in range(len(kpi_defs)):
    c0 = card_col_start + idx * 2
    ws_dash.column_dimensions[get_column_letter(c0)].width = 12
    ws_dash.column_dimensions[get_column_letter(c0+1)].width = 12

# ---- Helper table: Top 15 states by Total Enrollment ----
top_n = 15
th_row = 11
ws_dash.cell(row=th_row, column=2, value='Top 15 States — Distance Ed Enrollment').font = section_font
hdr_row = th_row + 1
ws_dash.cell(row=hdr_row, column=2, value='State')
ws_dash.cell(row=hdr_row, column=3, value='Enrollment')
for cc in (2, 3):
    ws_dash.cell(row=hdr_row, column=cc).font = header_font
    ws_dash.cell(row=hdr_row, column=cc).fill = header_fill
for k in range(1, top_n + 1):
    r = hdr_row + k
    tb = f"LARGE('{SUM_SHEET}'!$V${first_data_row}:$V${last_data_row},{k})"
    ws_dash.cell(row=r, column=2,
                 value=f"=INDEX('{SUM_SHEET}'!$B${first_data_row}:$B${last_data_row},MATCH({tb},'{SUM_SHEET}'!$V${first_data_row}:$V${last_data_row},0))")
    ws_dash.cell(row=r, column=3,
                 value=f"=INDEX('{SUM_SHEET}'!$H${first_data_row}:$H${last_data_row},MATCH({tb},'{SUM_SHEET}'!$V${first_data_row}:$V${last_data_row},0))")
    ws_dash.cell(row=r, column=3).number_format = '#,##0'
    for cc in (2, 3):
        ws_dash.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=10)
        ws_dash.cell(row=r, column=cc).border = border
top15_first = hdr_row + 1
top15_last = hdr_row + top_n

# ---- Helper table: Top 15 states by % Offering ----
th2_col = 5  # column E
ws_dash.cell(row=th_row, column=th2_col, value='Top 15 States — % Districts Offering Distance Ed').font = section_font
ws_dash.cell(row=hdr_row, column=th2_col, value='State')
ws_dash.cell(row=hdr_row, column=th2_col+1, value='% Offering')
for cc in (th2_col, th2_col+1):
    ws_dash.cell(row=hdr_row, column=cc).font = header_font
    ws_dash.cell(row=hdr_row, column=cc).fill = header_fill
for k in range(1, top_n + 1):
    r = hdr_row + k
    tb = f"LARGE('{SUM_SHEET}'!$W${first_data_row}:$W${last_data_row},{k})"
    ws_dash.cell(row=r, column=th2_col,
                 value=f"=INDEX('{SUM_SHEET}'!$B${first_data_row}:$B${last_data_row},MATCH({tb},'{SUM_SHEET}'!$W${first_data_row}:$W${last_data_row},0))")
    ws_dash.cell(row=r, column=th2_col+1,
                 value=f"=INDEX('{SUM_SHEET}'!$E${first_data_row}:$E${last_data_row},MATCH({tb},'{SUM_SHEET}'!$W${first_data_row}:$W${last_data_row},0))")
    ws_dash.cell(row=r, column=th2_col+1).number_format = '0.0%'
    for cc in (th2_col, th2_col+1):
        ws_dash.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=10)
        ws_dash.cell(row=r, column=cc).border = border
pct15_first = hdr_row + 1
pct15_last = hdr_row + top_n

# ---- Helper table: National demographic breakdown (for pie chart) ----
demo_col = 8  # column H
ws_dash.cell(row=th_row, column=demo_col, value='National Enrollment by Race/Ethnicity').font = section_font
demo_labels = ['Hispanic', 'American Indian/AK Native', 'Asian', 'Native HI/Pacific Isl.', 'Black', 'White', 'Two or More Races']
demo_sumcols = ['I', 'J', 'K', 'L', 'M', 'N', 'O']
ws_dash.cell(row=hdr_row, column=demo_col, value='Group')
ws_dash.cell(row=hdr_row, column=demo_col+1, value='Students')
for cc in (demo_col, demo_col+1):
    ws_dash.cell(row=hdr_row, column=cc).font = header_font
    ws_dash.cell(row=hdr_row, column=cc).fill = header_fill
for k, (lbl, sc) in enumerate(zip(demo_labels, demo_sumcols), start=1):
    r = hdr_row + k
    ws_dash.cell(row=r, column=demo_col, value=lbl)
    ws_dash.cell(row=r, column=demo_col+1, value=f"='{SUM_SHEET}'!{sc}{total_row}")
    ws_dash.cell(row=r, column=demo_col+1).number_format = '#,##0'
    for cc in (demo_col, demo_col+1):
        ws_dash.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=10)
        ws_dash.cell(row=r, column=cc).border = border
demo_first = hdr_row + 1
demo_last = hdr_row + len(demo_labels)

for j in range(2, 11):
    ws_dash.column_dimensions[get_column_letter(j)].width = max(ws_dash.column_dimensions[get_column_letter(j)].width or 0, 13)

# ---- Charts ----
# 1) Bar chart: Top 15 states by enrollment
bar1 = BarChart()
bar1.type = 'bar'
bar1.style = 10
bar1.title = 'Top 15 States by Enrollment'
bar1.y_axis.title = None
bar1.x_axis.title = None
bar1.legend = None
data = Reference(ws_dash, min_col=3, min_row=hdr_row, max_row=top15_last)
cats = Reference(ws_dash, min_col=2, min_row=top15_first, max_row=top15_last)
bar1.add_data(data, titles_from_data=True)
bar1.set_categories(cats)
bar1.height = 9
bar1.width = 15
s = bar1.series[0]
s.graphicalProperties.solidFill = BLUE
bar1.gapWidth = 40
chart_row = th_row + top_n + 5
ws_dash.add_chart(bar1, f'B{chart_row}')

# 2) Bar chart: Top 15 states by % offering
bar2 = BarChart()
bar2.type = 'bar'
bar2.style = 10
bar2.title = '% Offering Distance Ed'
bar2.legend = None
data2 = Reference(ws_dash, min_col=6, min_row=hdr_row, max_row=pct15_last)
cats2 = Reference(ws_dash, min_col=5, min_row=pct15_first, max_row=pct15_last)
bar2.add_data(data2, titles_from_data=True)
bar2.set_categories(cats2)
bar2.height = 9
bar2.width = 15
bar2.series[0].graphicalProperties.solidFill = GOLD
bar2.gapWidth = 40
ws_dash.add_chart(bar2, f'H{chart_row}')

# 3) Pie chart: national demographic breakdown
pie = PieChart()
pie.title = 'Enrollment by Race/Ethnicity'
data3 = Reference(ws_dash, min_col=demo_col+1, min_row=hdr_row, max_row=demo_last)
cats3 = Reference(ws_dash, min_col=demo_col, min_row=demo_first, max_row=demo_last)
pie.add_data(data3, titles_from_data=True)
pie.set_categories(cats3)
pie.height = 9
pie.width = 15
pie.dataLabels = DataLabelList()
pie.dataLabels.showPercent = True
pie.dataLabels.showCatName = False
pie.dataLabels.showVal = False
pie.dataLabels.showSerName = False
pie.dataLabels.showLegendKey = False
ws_dash.add_chart(pie, f'N{chart_row}')

ws_dash.sheet_properties.tabColor = NAVY
ws_sum.sheet_properties.tabColor = BLUE
ws_raw.sheet_properties.tabColor = '808080'

wb._sheets = [ws_dash, ws_sum, ws_raw]
wb.active = 0

# widen a couple Dashboard columns used purely as chart anchors/spacing
ws_dash.column_dimensions['A'].width = 2

# Print setup
ws_dash.page_setup.orientation = 'landscape'
ws_dash.page_setup.fitToWidth = 1
ws_dash.page_setup.fitToHeight = 0
ws_dash.sheet_properties.pageSetUpPr.fitToPage = True
ws_dash.print_area = 'A1:N45'

ws_sum.page_setup.orientation = 'landscape'
ws_sum.page_setup.fitToWidth = 1
ws_sum.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print('Charts added, sheets reordered')