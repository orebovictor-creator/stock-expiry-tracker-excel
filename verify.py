"""Independent check: rebuild every Stock_check figure from the CSV files in plain Python
and compare with the values Excel calculated. Run after recalculating the workbook."""
import csv, math, collections, sys
from datetime import date
from openpyxl import load_workbook

AS_OF, SLOW, SAFETY, REVIEW = date(2026, 12, 14), 90, 3, 7
rd = lambda n: list(csv.DictReader(open('data/' + n)))
P = {p['SKU']: p for p in rd('products.csv')}
sales = rd('sales_90d.csv'); batches = rd('batches.csv')

by = collections.defaultdict(list)
for b in batches: by[(b['Branch'], b['SKU'])].append(b)
total_rev = sum(int(s['Revenue90d']) for s in sales)
rows = {}
for s in sales:
    br, sku = s['Branch'], s['SKU']; p = P[sku]
    cost, price, lead = float(p['UnitCost']), float(p['Price']), int(p['LeadTimeDays'])
    sold = int(s['UnitsSold90d']); daily = sold / 90
    bs = sorted(by[(br, sku)], key=lambda b: (b['Expiry'], b['BatchID']))
    expired = risk = onhand = 0; ahead = 0
    for b in bs:
        u = int(b['Units']); onhand += u
        days = (date.fromisoformat(b['Expiry']) - AS_OF).days
        if days < 0:
            expired += u
        else:
            sold_before = max(0, min(u, days * daily - ahead))
            risk += u - sold_before; ahead += u
    good = onhand - expired - risk
    cover = (999 if good > 0 else 0) if daily == 0 else min(999, round(good / daily + 1e-12, 2))
    if daily == 0 and good > 0: status = 'Dead'
    elif daily > 0 and cover < lead + SAFETY: status = 'Reorder'
    elif cover > SLOW: status = 'Slow'
    else: status = 'Healthy'
    stock, ev, rv = onhand * cost, expired * cost, risk * cost
    slow = good * cost if status in ('Slow', 'Dead') else 0
    order = max(0, math.ceil(round(daily * (lead + SAFETY + REVIEW) - good, 9))) if status == 'Reorder' else 0
    rows[(br, sku)] = dict(onhand=onhand, expired=expired, risk=risk, good=good, cover=cover, status=status,
                           stock=stock, ev=ev, rv=rv, slow=slow, healthy=stock - ev - rv - slow, order=order,
                           daily_risk=daily * price if status == 'Reorder' else 0, rev=int(s['Revenue90d']))

wb = load_workbook('Stock_and_Expiry_Tracker.xlsx', data_only=True)
sc = wb['Stock_check']
bad = 0; n = 0
for r in sc.iter_rows(min_row=2, values_only=True):
    key = (r[1], r[2]); e = rows[key]; n += 1
    got = dict(onhand=r[12], expired=r[13], risk=r[14], good=r[15], cover=r[16], status=r[17], stock=r[18], ev=r[19],
               rv=r[20], slow=r[21], healthy=r[22], order=r[23], daily_risk=r[24])
    for k, v in got.items():
        ok = (v == e[k]) if isinstance(e[k], str) else abs((v or 0) - e[k]) < 1e-6
        if not ok:
            bad += 1; print('MISMATCH', key, k, 'excel', v, 'python', e[k])
print(f'Stock_check: {n} lines compared, {bad} mismatches')

# dashboard totals at default settings (All branches)
db = wb['Dashboard']
tot = lambda k: sum(v[k] for v in rows.values())
checks = [('Stock value', db['B9'].value, tot('stock')), ('Expired', db['D9'].value, tot('ev')), ('Will expire unsold', db['F9'].value, tot('rv')),
          ('Slow and dead', db['H9'].value, tot('slow')),
          ('Share working', db['J9'].value, tot('healthy') / tot('stock')),
          ('Lines to reorder', db['L9'].value, sum(1 for v in rows.values() if v['status'] == 'Reorder'))]
for name, got, exp in checks:
    ok = abs(got - exp) < 1e-6; bad += 0 if ok else 1
    print(f'{name:22s} excel {got:>16,.4f}   python {exp:>16,.4f}   {"OK" if ok else "MISMATCH"}')
print('\nBranch comparison (Excel):')
for r in range(27, 32):
    print([db.cell(r, c).value if not isinstance(db.cell(r, c).value, float) else round(db.cell(r, c).value, 3) for c in range(2, 11)])
print('\nPython by branch:')
for br in ['Thika Road', 'Mombasa Road', 'Nakuru', 'Kisumu']:
    sel = [v for k, v in rows.items() if k[0] == br]
    print(br, round(sum(v['stock'] for v in sel)), round(sum(v['healthy'] for v in sel)), round(sum(v['slow'] for v in sel)),
          round(sum(v['rv'] for v in sel)), round(sum(v['ev'] for v in sel)), sum(1 for v in sel if v['status'] == 'Reorder'), round(sum(v['daily_risk'] for v in sel)))
sys.exit(1 if bad else 0)
