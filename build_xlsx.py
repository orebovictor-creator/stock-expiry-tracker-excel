import csv, math
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.properties import PageSetupProperties

D = 'data/'
OUT = 'Stock_and_Expiry_Tracker.xlsx'
rd = lambda n: list(csv.DictReader(open(D + n)))
products, batches, sales = rd('products.csv'), rd('batches.csv'), rd('sales_90d.csv')
BRANCHES = list(dict.fromkeys(s['Branch'] for s in sales))
CATS = list(dict.fromkeys(p['Category'] for p in products))
AS_OF = date(2026, 12, 14)

F = lambda **k: Font(name='Arial', **k)
INK, MUTED, BLUE, ORANGE, RED, GREY, NAVY = '1A1A1A', '666666', '2A78D6', 'EB6834', 'B42318', '9AA5B1', '14264A'
fill = lambda c: PatternFill('solid', fgColor=c)
thin = Side(style='thin', color='D9D9D9')
under = Border(bottom=thin)
NUM, PCT, DATE = '#,##0', '0.0%', 'd mmm yyyy'

wb = Workbook()
db = wb.active; db.title = 'Dashboard'
sc = wb.create_sheet('Stock_check'); bt = wb.create_sheet('Batches'); sl = wb.create_sheet('Sales_90d')
pr = wb.create_sheet('Products'); ab = wb.create_sheet('About')

# ---------- named settings (cells on the Dashboard) ----------
for name, ref in (('BranchPick', '$C$5'), ('AsOf', '$F$5'), ('SlowDays', '$I$5'), ('SafetyDays', '$K$5'), ('ReviewDays', '$M$5')):
    wb.defined_names[name] = DefinedName(name, attr_text=f'Dashboard!{ref}')

def plain(ws, header, rows, widths, fmts):
    ws.append(header)
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.font = F(size=10, bold=c.row == 1)
            if c.row > 1 and c.column in fmts: c.number_format = fmts[c.column]
    for i, w in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = 'A2'

def style_header(ws, ncols, color=NAVY):
    for c in range(1, ncols + 1):
        cell = ws.cell(1, c); cell.font = F(size=10, bold=True, color='FFFFFF'); cell.fill = fill(color)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 32

# ---------- data tabs ----------
plain(pr, ['SKU', 'Product', 'Category', 'Unit cost (KES)', 'Price (KES)', 'Shelf life (days)', 'Lead time (days)'],
      [[p['SKU'], p['Product'], p['Category'], float(p['UnitCost']), float(p['Price']), int(p['ShelfLifeDays']), int(p['LeadTimeDays'])] for p in products],
      [8, 24, 22, 12, 12, 12, 12], {4: NUM, 5: NUM})
NP = pr.max_row
plain(sl, ['Branch', 'SKU', 'Units sold, last 90 days', 'Sales, last 90 days (KES)'],
      [[s['Branch'], s['SKU'], int(s['UnitsSold90d']), int(s['Revenue90d'])] for s in sales], [16, 8, 14, 16], {3: NUM, 4: NUM})
NS = sl.max_row
NB = len(batches) + 1
NK = len(sales) + 1                     # Stock_check has one row per sales line

# ---------- Stock_check (one row per branch and product) ----------
sc_head = ['Key', 'Branch', 'SKU', 'Product', 'Category', 'Unit cost', 'Price', 'Lead time (days)', 'Units sold, 90 days', 'Sales, 90 days (KES)',
           'ABC class', 'Average sales a day', 'On hand (all batches)', 'Expired units', 'Units that will expire unsold', 'Good units',
           'Days of cover', 'Status', 'Stock value (cost)', 'Expired value', 'At-risk value', 'Slow stock value', 'Healthy value',
           'Suggested order (units)', 'Sales at risk a day (KES)', 'In dashboard filter', 'Act-now score', 'Reorder score']
sc.append(sc_head)
rng = lambda sh, col, n: f'{sh}!${col}$2:${col}${n}'
for i, s in enumerate(sales, 2):
    r = i
    sc.append([f'=B{r}&"|"&C{r}', s['Branch'], s['SKU'],
        f'=INDEX({rng("Products","B",NP)},MATCH(C{r},{rng("Products","A",NP)},0))',
        f'=INDEX({rng("Products","C",NP)},MATCH(C{r},{rng("Products","A",NP)},0))',
        f'=INDEX({rng("Products","D",NP)},MATCH(C{r},{rng("Products","A",NP)},0))',
        f'=INDEX({rng("Products","E",NP)},MATCH(C{r},{rng("Products","A",NP)},0))',
        f'=INDEX({rng("Products","G",NP)},MATCH(C{r},{rng("Products","A",NP)},0))',
        f'=SUMIFS({rng("Sales_90d","C",NS)},{rng("Sales_90d","A",NS)},B{r},{rng("Sales_90d","B",NS)},C{r})',
        f'=I{r}*G{r}',
        f'=IF(SUMIF($J$2:$J${NK},">"&J{r})/SUM($J$2:$J${NK})<0.8,"A",IF(SUMIF($J$2:$J${NK},">"&J{r})/SUM($J$2:$J${NK})<0.95,"B","C"))',
        f'=I{r}/90',
        f'=SUMIFS({rng("Batches","G",NB)},{rng("Batches","H",NB)},A{r})',
        f'=SUMIFS({rng("Batches","O",NB)},{rng("Batches","H",NB)},A{r})',
        f'=SUMIFS({rng("Batches","N",NB)},{rng("Batches","H",NB)},A{r})',
        f'=M{r}-N{r}-O{r}',
        f'=IF(L{r}=0,IF(P{r}>0,999,0),MIN(999,ROUND(P{r}/L{r},2)))',
        f'=IF(AND(L{r}=0,P{r}>0),"Dead",IF(AND(L{r}>0,Q{r}<H{r}+SafetyDays),"Reorder",IF(Q{r}>SlowDays,"Slow","Healthy")))',
        f'=M{r}*F{r}', f'=N{r}*F{r}', f'=O{r}*F{r}',
        f'=IF(OR(R{r}="Slow",R{r}="Dead"),P{r}*F{r},0)',
        f'=S{r}-T{r}-U{r}-V{r}',
        f'=IF(R{r}="Reorder",MAX(0,ROUNDUP(L{r}*(H{r}+SafetyDays+ReviewDays)-P{r},0)),0)',
        f'=IF(R{r}="Reorder",L{r}*G{r},0)',
        f'=IF(OR(BranchPick="All branches",B{r}=BranchPick),1,0)',
        f'=IF(AND(Z{r}=1,T{r}+U{r}>0),T{r}+U{r}+ROW()/1000000,0)',
        f'=IF(AND(Z{r}=1,Y{r}>0),Y{r}+ROW()/1000000,0)'])
fm = {6: NUM, 7: NUM, 10: NUM, 12: '0.0', 13: NUM, 14: NUM, 15: NUM, 16: NUM, 17: '0', 19: NUM, 20: NUM, 21: NUM, 22: NUM, 23: NUM, 24: NUM, 25: NUM, 27: '0.00', 28: '0.00'}
for row in sc.iter_rows(min_row=2):
    for c in row:
        c.font = F(size=10)
        if c.column in fm: c.number_format = fm[c.column]
style_header(sc, len(sc_head))
for i, w in enumerate([16, 14, 7, 22, 20, 9, 9, 9, 11, 12, 7, 10, 11, 9, 12, 9, 9, 9, 12, 11, 11, 11, 11, 11, 12, 9, 10, 10]):
    sc.column_dimensions[sc.cell(1, i + 1).column_letter].width = w
sc.freeze_panes = 'E2'; sc.auto_filter.ref = f'A1:AB{NK}'
for col, color in (('Status', None),):
    pass
sc.conditional_formatting.add(f'R2:R{NK}', FormulaRule(formula=['R2="Reorder"'], fill=fill('FCE4D6')))
sc.conditional_formatting.add(f'R2:R{NK}', FormulaRule(formula=['OR(R2="Slow",R2="Dead")'], fill=fill('E4E8EE')))
sc.conditional_formatting.add(f'N2:N{NK}', FormulaRule(formula=['N2>0'], fill=fill('F8D3CD')))
sc.conditional_formatting.add(f'O2:O{NK}', FormulaRule(formula=['O2>0'], fill=fill('FCE4D6')))

# ---------- Batches ----------
b_head = ['Batch', 'Branch', 'SKU', 'Product', 'Received', 'Expiry', 'Units', 'Key', 'Days to expiry', 'Status',
          'Average sales a day', 'Units ahead (sell first)', 'Units sold before expiry', 'Units that will expire unsold', 'Expired units']
bt.append(b_head)
for i, b in enumerate(batches, 2):
    r = i
    bt.append([b['BatchID'], b['Branch'], b['SKU'],
        f'=INDEX({rng("Products","B",NP)},MATCH(C{r},{rng("Products","A",NP)},0))',
        date.fromisoformat(b['Received']), date.fromisoformat(b['Expiry']), int(b['Units']),
        f'=B{r}&"|"&C{r}', f'=F{r}-AsOf', f'=IF(I{r}<0,"Expired","Live")',
        f'=INDEX({rng("Stock_check","L",NK)},MATCH(H{r},{rng("Stock_check","A",NK)},0))',
        f'=SUMIFS($G$2:$G${NB},$H$2:$H${NB},H{r},$F$2:$F${NB},"<"&F{r},$F$2:$F${NB},">="&AsOf)'
        f'+SUMIFS($G$2:$G${NB},$H$2:$H${NB},H{r},$F$2:$F${NB},F{r},$A$2:$A${NB},"<"&A{r})',
        f'=IF(I{r}<0,0,MAX(0,MIN(G{r},I{r}*K{r}-L{r})))',
        f'=IF(I{r}<0,0,G{r}-M{r})', f'=IF(I{r}<0,G{r},0)'])
bf = {5: DATE, 6: DATE, 7: NUM, 9: '0', 11: '0.0', 12: '#,##0', 13: '#,##0', 14: '#,##0', 15: NUM}
for row in bt.iter_rows(min_row=2):
    for c in row:
        c.font = F(size=10)
        if c.column in bf: c.number_format = bf[c.column]
        if c.column == 13: c.number_format = '#,##0.0'
        if c.column == 14: c.number_format = '#,##0.0'
style_header(bt, len(b_head))
for i, w in enumerate([8, 14, 7, 22, 12, 12, 8, 16, 9, 9, 10, 11, 11, 12, 9]): bt.column_dimensions[bt.cell(1, i + 1).column_letter].width = w
bt.freeze_panes = 'D2'; bt.auto_filter.ref = f'A1:O{NB}'
bt.conditional_formatting.add(f'J2:J{NB}', FormulaRule(formula=['J2="Expired"'], fill=fill('F8D3CD')))
for ws in (pr, sl):
    style_header(ws, ws.max_column); ws.auto_filter.ref = ws.dimensions

# ---------- Dashboard ----------
db.sheet_view.showGridLines = False
db.column_dimensions['A'].width = 2; db.column_dimensions['B'].width = 24
for L in 'CDEFGHIJKLMN': db.column_dimensions[L].width = 12.8

def put(ref, value, font=None, fmt=None, align=None, fl=None, border=None):
    c = db[ref]; c.value = value; c.font = font or F(size=10, color=INK)
    if fmt: c.number_format = fmt
    if align: c.alignment = Alignment(horizontal=align, vertical='center')
    if fl: c.fill = fl
    if border: c.border = border
    return c

for L in 'BCDEFGHIJKLMN': db[f'{L}2'].fill = fill(NAVY); db[f'{L}3'].fill = fill(NAVY)
put('B2', 'Stock and expiry tracker', F(size=18, bold=True, color='FFFFFF'), fl=fill(NAVY), align='left')
put('B3', '="Convenience-store chain, four branches, KES at cost. "&BranchPick&", stock as at "&TEXT(AsOf,"d mmm yyyy")&". Made-up data."',
    F(size=10, color='D6E0F5'), fl=fill(NAVY))
db.row_dimensions[2].height = 28

inp = fill('FFF2CC')
def setting(label_ref, label, ref, value, fmt=None, merge=None):
    put(label_ref, label, F(size=10, bold=True), align='right')
    put(ref, value, F(size=11, bold=True, color='0000FF'), fmt=fmt, fl=inp, align='center')
    if merge: db[merge.split(':')[1]].fill = inp; db.merge_cells(merge)
setting('B5', 'Branch', 'C5', 'All branches', merge='C5:D5')
setting('E5', 'Stock as at', 'F5', AS_OF, DATE, merge='F5:G5')
setting('H5', 'Slow (days)', 'I5', 90)
setting('J5', 'Safety (days)', 'K5', 3)
setting('L5', 'Review (days)', 'M5', 7)
db.row_dimensions[5].height = 20
for ref, dv in (('C5', DataValidation(type='list', formula1='"All branches,' + ','.join(BRANCHES) + '"', allow_blank=False)),
                ('F5', DataValidation(type='date', operator='between', formula1='46023', formula2='46752')),
                ('I5', DataValidation(type='whole', operator='between', formula1='30', formula2='365')),
                ('K5', DataValidation(type='whole', operator='between', formula1='0', formula2='30')),
                ('M5', DataValidation(type='whole', operator='between', formula1='1', formula2='30'))):
    dv.showErrorMessage = True; db.add_data_validation(dv); dv.add(ref)
put('B6', 'Change the yellow cells. Everything below follows them. Slow = days of cover above this number. Safety and review days add to the lead time when working out what to order. Details are on the About tab.', F(size=9, italic=True, color=MUTED))
put('B10', '="Across all branches: "&INDEX($B$27:$B$30,MATCH(MAX($H$27:$H$30),$H$27:$H$30,0))&" has the most stock not working ("&TEXT(MAX($H$27:$H$30),"0%")&" of its stock value). "'
    '&INDEX($B$27:$B$30,MATCH(MAX($I$27:$I$30),$I$27:$I$30,0))&" has the most lines to reorder ("&MAX($I$27:$I$30)&"), with KES "'
    '&TEXT(INDEX($J$27:$J$30,MATCH(MAX($I$27:$I$30),$I$27:$I$30,0)),"#,##0")&" of sales at risk each day."',
    F(size=11, bold=True, color=NAVY), align='left')
db['B10'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
db.merge_cells('B10:N10'); db.row_dimensions[10].height = 32

SC = {k: rng('Stock_check', c, NK) for k, c in zip(
    ['branch', 'cat', 'status', 'stock', 'exp', 'risk', 'slow', 'healthy', 'order', 'daily', 'filter', 'product', 'abc', 'cover', 'actscore', 'ordscore', 'expu', 'riskuo', 'orderu'],
    ['B', 'E', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'D', 'K', 'Q', 'AA', 'AB', 'N', 'O', 'X'])}
tot_stock = f'SUMIFS({SC["stock"]},{SC["filter"]},1)'
kpis = [('Stock value (KES)', f'={tot_stock}', NUM),
        ('Expired, write off now', f'=SUMIFS({SC["exp"]},{SC["filter"]},1)', NUM),
        ('Will expire unsold', f'=SUMIFS({SC["risk"]},{SC["filter"]},1)', NUM),
        ('Slow and dead stock', f'=SUMIFS({SC["slow"]},{SC["filter"]},1)', NUM),
        ('Share of stock working', f'=IFERROR(SUMIFS({SC["healthy"]},{SC["filter"]},1)/{tot_stock},0)', PCT),
        ('Lines to reorder now', f'=COUNTIFS({SC["filter"]},1,{SC["status"]},"Reorder")', NUM)]
tile = fill('EEF2FA')
for (label, formula, fmt), (a, b) in zip(kpis, ('BC', 'DE', 'FG', 'HI', 'JK', 'LM')):
    for L in (a, b): db[f'{L}8'].fill = tile; db[f'{L}9'].fill = tile
    put(f'{a}8', label, F(size=9, color=MUTED), fl=tile, align='center'); db.merge_cells(f'{a}8:{b}8')
    put(f'{a}9', formula, F(size=18, bold=True, color=NAVY), fmt=fmt, fl=tile, align='center'); db.merge_cells(f'{a}9:{b}9')
db.row_dimensions[9].height = 32
db['D9'].font = F(size=18, bold=True, color=RED); db['F9'].font = F(size=18, bold=True, color=ORANGE)

head = lambda ref, text: put(ref, text, F(size=12, bold=True, color=NAVY))
def table_head(top, left, heads, first_left=True):
    for i, h in enumerate(heads):
        L = chr(ord(left) + i)
        put(f'{L}{top}', h, F(size=9, bold=True, color=MUTED), border=Border(bottom=Side(style='medium', color=NAVY)),
            align='left' if (i == 0 and first_left) else 'right')
        db[f'{L}{top}'].alignment = Alignment(horizontal='left' if (i == 0 and first_left) else 'right', vertical='center', wrap_text=True)
    db.row_dimensions[top].height = 26

# Branch comparison (always all branches)
head('B11', 'Where the stock money sits, by branch (KES at cost)')
head('H11', 'Stock not working, by product category (follows the branch choice)')
head('B25', 'Branch comparison')
table_head(26, 'B', ['Branch', 'Stock value', 'Healthy', 'Slow and dead', 'Will expire unsold', 'Expired', 'Not working', 'Lines to reorder', 'Sales at risk a day'])
for i, br in enumerate(BRANCHES + ['All branches']):
    r = 27 + i; allr = br == 'All branches'
    f = F(size=10, bold=allr, color=INK)
    put(f'B{r}', br, f, border=under)
    cond = '' if allr else f',{SC["branch"]},$B{r}'
    def sm(k, extra=cond): return f'SUMIFS({SC[k]},{SC["stock"]},">=0"{extra})'
    put(f'C{r}', '=' + sm('stock'), f, NUM, border=under)
    put(f'D{r}', '=' + sm('healthy'), f, NUM, border=under)
    put(f'E{r}', '=' + sm('slow'), f, NUM, border=under)
    put(f'F{r}', '=' + sm('risk'), f, NUM, border=under)
    put(f'G{r}', '=' + sm('exp'), f, NUM, border=under)
    put(f'H{r}', f'=IFERROR(1-D{r}/C{r},0)', f, PCT, border=under)
    put(f'I{r}', f'=COUNTIFS({SC["status"]},"Reorder"{cond})', f, NUM, border=under)
    put(f'J{r}', '=' + sm('daily'), f, NUM, border=under)
db.conditional_formatting.add('H27:H30', FormulaRule(formula=['H27>=0.3'], fill=fill('F8D3CD')))
db.conditional_formatting.add('H27:H30', FormulaRule(formula=['H27<0.1'], fill=fill('D5EBD3')))
db.conditional_formatting.add('B27:J30', FormulaRule(formula=['$B27=BranchPick'], fill=fill('FFF2CC')))
put('B32', 'Not working = expired, will expire unsold, or slow and dead stock, as a share of stock value. Red at 30% or more, green below 10%.', F(size=8, italic=True, color=MUTED))

# Category table (follows branch)
head('B34', 'Product categories')
table_head(35, 'B', ['Category', 'Stock value', 'Expired', 'Will expire unsold', 'Slow and dead', 'Not working', 'Lines to reorder'])
for i, cat in enumerate(CATS + ['All categories']):
    r = 36 + i; allr = cat == 'All categories'
    f = F(size=10, bold=allr, color=INK)
    put(f'B{r}', cat, f, border=under)
    cond = '' if allr else f',{SC["cat"]},$B{r}'
    def sm2(k): return f'SUMIFS({SC[k]},{SC["filter"]},1{cond})'
    put(f'C{r}', '=' + sm2('stock'), f, NUM, border=under)
    put(f'D{r}', '=' + sm2('exp'), f, NUM, border=under)
    put(f'E{r}', '=' + sm2('risk'), f, NUM, border=under)
    put(f'F{r}', '=' + sm2('slow'), f, NUM, border=under)
    put(f'G{r}', f'=IFERROR(1-{sm2("healthy")}/C{r},0)', f, PCT, border=under)
    put(f'H{r}', f'=COUNTIFS({SC["filter"]},1,{SC["status"]},"Reorder"{cond})', f, NUM, border=under)
last_cat = 36 + len(CATS) - 1
db.conditional_formatting.add(f'G36:G{last_cat}', FormulaRule(formula=['G36>=0.3'], fill=fill('F8D3CD')))

# Top 10 lists
LT = 36 + len(CATS) + 3          # heading row of the lists
head(f'B{LT}', 'Act now: biggest write-offs and expiry losses (top 10)')
head(f'I{LT}', 'Reorder now: biggest daily sales at risk (top 10)')
table_head(LT + 1, 'B', ['Product', 'Branch', 'Expired units', 'Will expire unsold', 'Value (KES)'])
table_head(LT + 1, 'I', ['Product', '', 'Branch', 'Class', 'Cover (days)', 'Order units'], first_left=True)
db.merge_cells(f'I{LT+1}:J{LT+1}')
for k in range(1, 11):
    r = LT + 1 + k
    sA = f'LARGE({SC["actscore"]},{k})'
    mA = f'MATCH({sA},{SC["actscore"]},0)'
    put(f'B{r}', f'=IF({sA}>0,INDEX({SC["product"]},{mA}),"")', border=under)
    put(f'C{r}', f'=IF({sA}>0,INDEX({SC["branch"]},{mA}),"")', border=under)
    put(f'D{r}', f'=IF({sA}>0,INDEX({SC["expu"]},{mA}),"")', fmt=NUM, border=under)
    put(f'E{r}', f'=IF({sA}>0,INDEX({SC["riskuo"]},{mA}),"")', fmt='#,##0', border=under)
    put(f'F{r}', f'=IF({sA}>0,INDEX({SC["exp"]},{mA})+INDEX({SC["risk"]},{mA}),"")', fmt=NUM, border=under)
    sB = f'LARGE({SC["ordscore"]},{k})'
    mB = f'MATCH({sB},{SC["ordscore"]},0)'
    put(f'I{r}', f'=IF({sB}>0,INDEX({SC["product"]},{mB}),"")', border=under); db[f'J{r}'].border = under; db.merge_cells(f'I{r}:J{r}')
    put(f'K{r}', f'=IF({sB}>0,INDEX({SC["branch"]},{mB}),"")', border=under)
    put(f'L{r}', f'=IF({sB}>0,INDEX({SC["abc"]},{mB}),"")', border=under, align='right')
    put(f'M{r}', f'=IF({sB}>0,INDEX({SC["cover"]},{mB}),"")', fmt='0.0', border=under)
    put(f'N{r}', f'=IF({sB}>0,INDEX({SC["orderu"]},{mB}),"")', fmt=NUM, border=under)
put(f'B{LT+12}', 'Class A lines make most of the sales. Cover is days of good stock left at the current sales rate. Order units cover lead time, safety and review days.',
    F(size=8, italic=True, color=MUTED))

# Charts
def bar_chart(cats, data_cols, colors, top, left_cell, w, h, title_rows, stacked=True, horizontal=True):
    ch = BarChart(); ch.type = 'bar' if horizontal else 'col'; ch.grouping = 'stacked'; ch.overlap = 100
    ch.height, ch.width = h, w
    for col, color in zip(data_cols, colors):
        ch.add_data(Reference(db, min_col=col, min_row=title_rows[0], max_row=title_rows[1]), titles_from_data=True)
        ch.series[-1].graphicalProperties.solidFill = color
        ch.series[-1].graphicalProperties.line.solidFill = 'FFFFFF'
    ch.set_categories(Reference(db, min_col=2, min_row=title_rows[0] + 1, max_row=title_rows[1]))
    ch.gapWidth = 55; ch.roundedCorners = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.x_axis.scaling.orientation = 'maxMin'; ch.y_axis.crosses = 'max'
    ch.y_axis.number_format = '#,##0,"K"'
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill='E6E6E6'))
    ch.legend.position = 'b'; ch.legend.overlay = False
    db.add_chart(ch, left_cell)
bar_chart(None, [4, 5, 6, 7], (BLUE, GREY, ORANGE, RED), None, 'B12', 15.6, 6.6, (26, 30))
bar_chart(None, [4, 5, 6], (RED, ORANGE, GREY), None, 'H12', 15.6, 6.6, (35, 35 + len(CATS)))
# the first chart reads Healthy, Slow, Will expire unsold, Expired (columns D..G)
db.print_area = f'A1:N{LT+12}'
db.page_setup.orientation = 'portrait'; db.page_setup.paperSize = 9
db.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
db.page_setup.fitToWidth = 1; db.page_setup.fitToHeight = 1
db.page_margins.left = db.page_margins.right = db.page_margins.top = db.page_margins.bottom = 0.25

# Branch headers in the two lists read better left-aligned
for ref in (f'C{LT+1}', f'K{LT+1}'):
    db[ref].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
db.column_dimensions['H'].width = 13.5; db.column_dimensions['I'].width = 13.5

# ---------- About ----------
ab.sheet_view.showGridLines = False
ab.column_dimensions['A'].width = 26; ab.column_dimensions['B'].width = 105
about = [
 ('Stock and expiry tracker', None, 'title'),
 ('What it is', 'An Excel workbook that shows a small chain where stock money is stuck: goods that have expired, goods that will expire before they sell, goods that sell too slowly, and goods about to run out. It works for any shop, pharmacy or petrol station that has batch expiry dates and 90 days of sales.', ''),
 ('The business problem', 'A four-branch convenience-store chain in Kenya has KES 1.7 million of stock at cost and no single view of how much of it is working. The manager wants to know what to write off, what to mark down, what to stop ordering, and what to order today.', ''),
 ('The data', 'Made up for a portfolio project. No real company, brand or customer is used. 52 products, 4 branches, 431 stock batches with expiry dates, and 90 days of sales. The data was built with four realistic problems in it: over-ordering of milk, eggs and bread at Mombasa Road; slow household and personal care lines at Thika Road; fast sellers running short at Kisumu; and expired batches still on the books at Nakuru.', ''),
 ('How to use it', 'On the Dashboard tab, change the yellow cells: branch, stock date, and the slow, safety and review days. Every number, list and chart follows them. To use your own data, replace the rows on the Products, Sales_90d and Batches tabs, then add one row per branch and product on Stock_check (copy the last row down).', ''),
 ('', None, 'gap'),
 ('How each figure is worked out', None, 'section'),
 ('Expired', 'Units in a batch whose expiry date is before the stock date. Value at cost. These should be pulled and written off.', ''),
 ('Will expire unsold', 'Batches are sold oldest expiry first. A batch can sell (days left x average sales a day) minus the units ahead of it. Whatever is more than that will still be on the shelf at expiry. This is the money to act on first, by marking down, moving or returning stock.', ''),
 ('Slow and dead', 'Good units (not expired and not at risk) that cover more days of sales than the Slow setting. Dead means stock with no sales in 90 days.', ''),
 ('Healthy', 'The rest of the stock value.', ''),
 ('Days of cover', 'Good units divided by average sales a day, from the last 90 days.', ''),
 ('Reorder', 'A line is flagged when its days of cover are below lead time plus safety days. Suggested order = average sales a day x (lead time + safety + review days) minus good units, rounded up.', ''),
 ('ABC class', 'A lines make the first 80% of sales value across the chain, B the next 15%, C the last 5%.', ''),
 ('Not working', '(Expired + will expire unsold + slow and dead) divided by stock value.', ''),
 ('', None, 'gap'),
 ('What it shows at the default settings (14 Dec 2026)', None, 'section'),
 ('Overall', 'Stock is worth KES 1,690,886 at cost. KES 597,301 (35%) is not working: KES 26,306 expired, KES 188,050 will expire unsold and KES 382,945 is slow stock.', ''),
 ('Thika Road', '53% of its stock is not working, almost all of it slow stock. Toilet paper alone holds KES 153,400 (about 180 days of cover), then washing powder, bath soap and deodorant. Stop reordering these until cover falls below 90 days.', ''),
 ('Mombasa Road', '30% not working, all of it dairy, egg and bakery lines that will expire unsold (KES 135,816). The orders for these lines are bigger than the branch can sell before they expire.', ''),
 ('Nakuru', 'The only branch with expired stock on the books: KES 26,306, led by 47 units of cooking oil (KES 12,220). These should be written off and the stock count corrected.', ''),
 ('Kisumu', '20 lines are below their safety level, including 11 class A lines. About KES 14,900 of sales a day are at risk, which is more than the other three branches together.', ''),
 ('', None, 'gap'),
 ('Limits', None, 'section'),
 ('Assumptions', 'Sales are taken as flat over 90 days, with no seasonality, promotions or price changes. Lead times are fixed. Stock that will expire unsold could still be cleared with a markdown, so the figure is a risk, not a loss. The made-up data shows the method only, so the figures say nothing about any real business.', ''),
 ('Checks', 'Every line on Stock_check and every dashboard total was recalculated in Python from the raw tables, and all 208 lines matched. The workbook has no macros, links or add-ins.', ''),
 ('Author', 'Victor Orebo, data analyst, Nairobi. sites.google.com/view/victororebo', ''),
]
for i, (a, b, kind) in enumerate(about, 1):
    ca = ab.cell(i, 1, a); cb = ab.cell(i, 2, b)
    ca.font = F(size=16 if kind == 'title' else 11 if kind == 'section' else 10, bold=kind in ('title', 'section') or bool(b), color=NAVY if kind in ('title', 'section') else INK)
    cb.font = F(size=10); cb.alignment = Alignment(wrap_text=True, vertical='top'); ca.alignment = Alignment(vertical='top', wrap_text=True)
    if b: ab.row_dimensions[i].height = max(15, 14 * math.ceil(len(b) / 112))

wb.properties.creator = 'Victor Orebo'; wb.properties.title = 'Stock and expiry tracker'
wb.save(OUT)
print('saved', OUT, 'lines', NK - 1, 'batches', NB - 1, 'list heading row', LT)
