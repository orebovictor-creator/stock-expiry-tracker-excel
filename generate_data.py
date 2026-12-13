"""Made-up data for the stock and expiry tracker.

A four-branch convenience-store chain in Kenya. No real company, brand or
customer is used. Run: python3 generate_data.py   (seeded, same output every time)
"""
import csv, math, random
from datetime import date, timedelta

random.seed(2026)
AS_OF = date(2026, 12, 14)
OUT = 'data/'

# name, category, unit cost, price, shelf life (days), supplier lead time (days), units sold per day at a base branch
P = [
 ('Fresh milk 500ml', 'Dairy and eggs', 42, 55, 7, 2, 22), ('Fresh milk 1L', 'Dairy and eggs', 80, 105, 7, 2, 14),
 ('Yoghurt 250ml', 'Dairy and eggs', 35, 50, 21, 3, 12), ('Yoghurt 500ml', 'Dairy and eggs', 62, 85, 21, 3, 6),
 ('Eggs tray of 30', 'Dairy and eggs', 400, 480, 25, 3, 3.5), ('Butter 250g', 'Dairy and eggs', 210, 260, 90, 5, 1.5),
 ('Cheese slices 200g', 'Dairy and eggs', 190, 245, 120, 5, 1.2),
 ('Bread white 400g', 'Bakery', 50, 65, 4, 1, 25), ('Bread brown 400g', 'Bakery', 55, 70, 4, 1, 12),
 ('Buns pack of 6', 'Bakery', 60, 80, 4, 1, 5), ('Cake slices pack', 'Bakery', 45, 65, 6, 2, 4),
 ('Mandazi pack', 'Bakery', 30, 45, 3, 1, 6),
 ('Bottled water 500ml', 'Beverages', 14, 25, 365, 3, 40), ('Bottled water 1.5L', 'Beverages', 35, 55, 365, 3, 12),
 ('Soda 500ml', 'Beverages', 38, 55, 180, 4, 30), ('Soda 2L', 'Beverages', 90, 125, 180, 4, 8),
 ('Juice 1L', 'Beverages', 110, 150, 120, 5, 6), ('Energy drink 300ml', 'Beverages', 60, 90, 240, 5, 7),
 ('Tea bags 100s', 'Beverages', 180, 235, 540, 7, 2), ('Coffee sachets pack', 'Beverages', 120, 165, 365, 7, 1.5),
 ('Crisps 50g', 'Snacks', 25, 40, 150, 5, 20), ('Biscuits 100g', 'Snacks', 30, 45, 240, 5, 14),
 ('Chocolate bar', 'Snacks', 45, 70, 300, 7, 8), ('Peanuts 100g', 'Snacks', 30, 45, 240, 5, 6),
 ('Chewing gum', 'Snacks', 10, 20, 540, 7, 10), ('Sweets bag', 'Snacks', 35, 55, 360, 7, 5),
 ('Cereal bar', 'Snacks', 40, 60, 180, 7, 4),
 ('Maize flour 2kg', 'Cooking and staples', 150, 185, 180, 4, 16), ('Wheat flour 2kg', 'Cooking and staples', 160, 195, 180, 4, 7),
 ('Rice 1kg', 'Cooking and staples', 140, 175, 540, 5, 6), ('Sugar 1kg', 'Cooking and staples', 150, 185, 540, 4, 12),
 ('Cooking oil 1L', 'Cooking and staples', 260, 320, 360, 5, 9), ('Cooking oil 3L', 'Cooking and staples', 720, 850, 360, 5, 3),
 ('Salt 500g', 'Cooking and staples', 25, 40, 720, 5, 5), ('Tomato paste 70g', 'Cooking and staples', 25, 35, 540, 7, 6),
 ('Laundry soap bar', 'Household', 60, 85, 720, 7, 6), ('Washing powder 1kg', 'Household', 230, 295, 720, 7, 2.5),
 ('Dish soap 500ml', 'Household', 110, 150, 720, 7, 2), ('Toilet paper 4 rolls', 'Household', 130, 175, 1000, 7, 5),
 ('Bleach 750ml', 'Household', 90, 125, 720, 7, 1.5), ('Matches', 'Household', 10, 15, 1000, 7, 8),
 ('Batteries AA 4 pack', 'Household', 80, 130, 720, 10, 2), ('Light bulb', 'Household', 150, 220, 1000, 10, 0.6),
 ('Bath soap', 'Personal care', 45, 65, 720, 7, 9), ('Toothpaste 100ml', 'Personal care', 95, 135, 720, 7, 4),
 ('Toothbrush', 'Personal care', 40, 65, 1000, 7, 3), ('Shampoo 200ml', 'Personal care', 160, 220, 720, 7, 2.2),
 ('Body lotion 250ml', 'Personal care', 180, 250, 720, 7, 1.5), ('Sanitary pads 10s', 'Personal care', 90, 130, 720, 7, 3.5),
 ('Deodorant spray', 'Personal care', 190, 270, 720, 10, 1), ('Razor blades 5 pack', 'Personal care', 60, 95, 1000, 10, 1.2),
 ('Nappies 20s', 'Personal care', 550, 720, 1000, 10, 0.8),
]
BRANCHES = {'Thika Road': 1.25, 'Mombasa Road': 1.0, 'Nakuru': 0.8, 'Kisumu': 0.7}
DAIRY_BAKERY = ('Dairy and eggs', 'Bakery')
SLOW_CATS = ('Household', 'Personal care')

products = [(f'P{i+1:03d}', *row[:6]) for i, row in enumerate(P)]
base = {f'P{i+1:03d}': row[6] for i, row in enumerate(P)}
prod = {p[0]: p for p in products}

sales, batches = [], []
bid = 0
slow_pick = set(random.sample([p[0] for p in products if p[2] in SLOW_CATS], 6))
nakuru_expired = set(random.sample([p[0] for p in products], 9))

for br, f in BRANCHES.items():
    for sku, name, cat, cost, price, shelf, lead in products:
        rate = base[sku] * f * random.uniform(0.9, 1.1)
        units90 = max(0, round(rate * 90 * random.uniform(0.94, 1.06)))
        sales.append((br, sku, units90, round(units90 * price)))
        daily = units90 / 90
        normal = lead + random.uniform(4, 10)          # healthy days of cover
        cover = normal
        if br == 'Mombasa Road' and cat in DAIRY_BAKERY and shelf <= 25:
            cover = normal * random.uniform(2.6, 4.2)          # over-ordering of short-life goods
        elif br == 'Thika Road' and sku in slow_pick:
            cover = random.uniform(115, 190)                    # slow movers overstocked
        elif br == 'Kisumu' and base[sku] >= 8:
            cover = random.uniform(max(0.5, lead - 2.5), lead + 0.8)   # fast movers run short
        elif br == 'Nakuru' and cat == 'Snacks' and random.random() < 0.5:
            cover = normal * random.uniform(1.8, 2.6)
        total = max(0, round(daily * cover))
        if total == 0 and daily > 0.25:
            total = 1
        if total == 0:
            continue
        nb = 1 if total < 4 else random.choice([1, 2, 2, 3])
        cuts = sorted(random.sample(range(1, total), nb - 1)) if nb > 1 else []
        parts = [b - a for a, b in zip([0] + cuts, cuts + [total])]
        max_age = min(shelf * 0.6, 40 if shelf < 400 else 120)
        ages = sorted((random.uniform(0, max_age) for _ in parts), reverse=True)   # oldest first
        for units, age in zip(parts, ages):
            age = int(age)
            if shelf <= 7:
                age = min(age, shelf - 1)
            recv = AS_OF - timedelta(days=age)
            exp = recv + timedelta(days=shelf + random.randint(-1, 2) if shelf > 7 else shelf)
            bid += 1
            batches.append([f'B{bid:04d}', br, sku, recv.isoformat(), exp.isoformat(), units])
        if br == 'Nakuru' and sku in nakuru_expired:      # old batch still on the books after expiry
            bid += 1
            ago = random.randint(3, 45)
            exp = AS_OF - timedelta(days=ago)
            recv = exp - timedelta(days=shelf)
            units = max(2, round(daily * random.uniform(3, 9)))
            batches.append([f'B{bid:04d}', br, sku, recv.isoformat(), exp.isoformat(), units])

with open(OUT + 'products.csv', 'w', newline='') as fh:
    w = csv.writer(fh); w.writerow(['SKU', 'Product', 'Category', 'UnitCost', 'Price', 'ShelfLifeDays', 'LeadTimeDays']); w.writerows(products)
with open(OUT + 'batches.csv', 'w', newline='') as fh:
    w = csv.writer(fh); w.writerow(['BatchID', 'Branch', 'SKU', 'Received', 'Expiry', 'Units']); w.writerows(batches)
with open(OUT + 'sales_90d.csv', 'w', newline='') as fh:
    w = csv.writer(fh); w.writerow(['Branch', 'SKU', 'UnitsSold90d', 'Revenue90d']); w.writerows(sales)
print(len(products), 'products,', len(batches), 'batches,', len(sales), 'sales lines; as of', AS_OF)
