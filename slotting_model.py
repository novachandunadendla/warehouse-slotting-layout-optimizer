"""
Warehouse Slotting & Layout Optimizer
By Nova Chandu Nadendla

Problem:
  In many warehouses fast-moving SKUs sit far from the packing /
  dispatch area, so pickers walk further than they need to.
  At YQN Logistics I allocate storage locations for incoming goods;
  at Kohli Polymers I restructured a disorganised storage area to
  improve material flow. This model does that allocation
  systematically, using ABC velocity analysis.

Method (basic, explainable in an interview):
  1. Rank SKUs by daily picks (velocity) -> ABC class:
       A = top 20% of SKUs by picks, B = next 30%, C = rest.
  2. Zones by distance from dispatch (one-way):
       Near = 5 m, Mid = 15 m, Far = 30 m.
  3. BEFORE: SKUs are in their current (simulated, mostly random) zones.
     AFTER:  A -> Near, B -> Mid, C -> Far.
  4. Travel per day = picks x 2 x distance (go and return).
     Time = travel / walking speed (1.2 m/s, a normal warehouse
     walking speed with a trolley / PDA in hand).
  5. Compare BEFORE vs AFTER: total metres, total minutes, % saved.

Data is SIMULATED and anonymised — not real YQN / Kohli data.

Run:
  python3 slotting_model.py
  -> prints the before/after summary
  -> creates warehouse_slotting.xlsx in this folder
"""
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(7)  # deterministic
WALK_SPEED_M_PER_S = 1.2
ZONES = {"Near": 5, "Mid": 15, "Far": 30}
ZONE_COLOUR = {"Near": "E2F2EF", "Mid": "FDF3E0", "Far": "FCE4E4"}

PRODUCTS = [
    ("Electronics Accessories", "Phone Case"), ("Electronics Accessories", "USB Cable"),
    ("Electronics Accessories", "Wireless Earbuds"), ("Home Goods", "Storage Box"),
    ("Home Goods", "LED Lamp"), ("Apparel", "T-Shirt"), ("Apparel", "Hoodie"),
    ("Toys", "Building Blocks"), ("Toys", "Plush Toy"), ("Beauty", "Lip Balm"),
    ("Beauty", "Face Cream"), ("Home Goods", "Kitchen Organiser"),
    ("Apparel", "Socks Pack"), ("Toys", "Puzzle Set"), ("Electronics Accessories", "Power Bank"),
]

# --- Generate 40 simulated SKUs with a realistic velocity spread ---
# A few SKUs are picked a lot, most are picked rarely (Pareto-like).
skus = []
for i in range(40):
    category, product = PRODUCTS[i % len(PRODUCTS)]
    # Pareto-like picks: first SKUs in the list are the fast movers.
    base = max(1, int(120 * (0.88 ** i) + random.randint(0, 8)))
    picks = base if i < 30 else random.randint(1, 6)
    weight = round(random.uniform(0.2, 4.5), 1)
    # BEFORE: current location is mostly random (the "disorganised" starting point)
    current_zone = random.choice(["Near", "Mid", "Mid", "Far", "Far", "Far"])
    skus.append({"sku": f"SKU-{2001 + i}", "product": f"{product} {i // len(PRODUCTS) + 1}",
                 "category": category, "picks": picks, "weight": weight,
                 "current_zone": current_zone})

# ABC by picks, descending
ranked = sorted(skus, key=lambda s: s["picks"], reverse=True)
n = len(ranked)
for idx, s in enumerate(ranked):
    if idx < int(n * 0.20):
        s["abc"] = "A"
    elif idx < int(n * 0.50):
        s["abc"] = "B"
    else:
        s["abc"] = "C"
    s["optimal_zone"] = {"A": "Near", "B": "Mid", "C": "Far"}[s["abc"]]
    s["moves"] = s["current_zone"] != s["optimal_zone"]

def travel(skus_list, zone_key):
    """Total metres walked per day for the given zone assignment."""
    return sum(s["picks"] * 2 * ZONES[s[zone_key]] for s in skus_list)

before_m = travel(skus, "current_zone")
after_m = travel(skus, "optimal_zone")
before_min = before_m / WALK_SPEED_M_PER_S / 60
after_min = after_m / WALK_SPEED_M_PER_S / 60
saved_m = before_m - after_m
saved_min = before_min - after_min
pct = saved_m / before_m * 100 if before_m else 0
moves = sum(1 for s in skus if s["moves"])
total_picks = sum(s["picks"] for s in skus)

print("=== Warehouse Slotting — simulated, 40 SKUs ===")
print(f"Total picks per day:        {total_picks}")
print(f"SKUs to relocate:           {moves} of {n}")
print(f"Travel BEFORE:              {before_m:,.0f} m/day  ({before_min:.1f} min/day walking)")
print(f"Travel AFTER (slotted):     {after_m:,.0f} m/day  ({after_min:.1f} min/day walking)")
print(f"Saved:                      {saved_m:,.0f} m/day  ({saved_min:.1f} min/day, {pct:.1f}%)")
print(f"Saved per working week (5 days): {saved_m * 5 / 1000:.1f} km, {saved_min * 5 / 60:.1f} hours")
print("Note: time is walking time only — picking, scanning and packing time is unchanged.")

# --- Build Excel workbook ---
wb = Workbook()
NAVY = "0F2A44"
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=14)
SUB_FONT = Font(name="Calibri", color="3D556B", size=10)
THIN = Side(style="thin", color="D3DDE5")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def header_row(ws, headers):
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 32

# Sheet 1: SKU_Data
ws = wb.active
ws.title = "SKU_Data"
header_row(ws, ["SKU", "Product", "Category", "Picks / Day", "Weight (kg)",
                "ABC Class", "Current Zone", "Optimal Zone", "Relocate?",
                "Travel Before (m/day)", "Travel After (m/day)"])
for s in ranked:
    ws.append([s["sku"], s["product"], s["category"], s["picks"], s["weight"],
               s["abc"], s["current_zone"], s["optimal_zone"],
               "YES" if s["moves"] else "No",
               f"=D{ws.max_row + 1}*2*{ZONES[s['current_zone']]}",
               f"=D{ws.max_row + 1}*2*{ZONES[s['optimal_zone']]}"])
    r = ws.max_row
    for cell in ws[r]:
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=r, column=8).fill = PatternFill("solid", fgColor=ZONE_COLOUR[s["optimal_zone"]])
for i, w in enumerate([11, 24, 24, 12, 12, 11, 13, 13, 11, 19, 18], start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:K{len(ranked) + 1}"

# Sheet 2: Before_vs_After
ws2 = wb.create_sheet("Before_vs_After")
ws2.merge_cells("A1:C1")
ws2["A1"] = "Before vs After Slotting — SIMULATED DATA"
ws2["A1"].font = TITLE_FONT
ws2.merge_cells("A2:C2")
ws2["A2"] = "Walking time only (1.2 m/s). Picking, scanning and packing time is unchanged."
ws2["A2"].font = SUB_FONT
header_row(ws2, ["", "", ""])  # placeholder, replaced below
ws2.delete_rows(3)
ws2.append(["Metric", "Before (current layout)", "After (ABC slotting)"])
for c in range(1, 4):
    cell = ws2.cell(row=3, column=c)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.border = BORDER
comparison = [
    ("Total picks / day", total_picks, total_picks),
    ("Travel (m / day)", before_m, after_m),
    ("Walking time (min / day)", round(before_min, 1), round(after_min, 1)),
    ("Travel (km / week, 5 days)", round(before_m * 5 / 1000, 1), round(after_m * 5 / 1000, 1)),
    ("Walking time (hours / week)", round(before_min * 5 / 60, 1), round(after_min * 5 / 60, 1)),
    ("SKUs to relocate", "-", moves),
]
for name, b, a in comparison:
    ws2.append([name, b, a])
    for cell in ws2[ws2.max_row]:
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")
    ws2.cell(row=ws2.max_row, column=1).alignment = Alignment(horizontal="left")
    ws2.cell(row=ws2.max_row, column=1).font = Font(bold=True)
r = ws2.max_row + 2
ws2.cell(row=r, column=1, value=f"Result: {pct:.1f}% less walking — {saved_m:,.0f} m saved per day "
                                f"({saved_min:.1f} minutes), by moving {moves} SKUs.").font = Font(bold=True, color=NAVY)
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
ws2.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws2.row_dimensions[r].height = 30
ws2.column_dimensions["A"].width = 30
ws2.column_dimensions["B"].width = 24
ws2.column_dimensions["C"].width = 24

# Sheet 3: Layout_Map — simple zone grid (text map, not to scale)
ws3 = wb.create_sheet("Layout_Map")
ws3.merge_cells("A1:D1")
ws3["A1"] = "Warehouse layout — zones by distance from Dispatch (not to scale)"
ws3["A1"].font = TITLE_FONT
ws3.merge_cells("A2:D2")
ws3["A2"] = "BEFORE: fast movers are scattered. AFTER: A-items Near, B-items Mid, C-items Far."
ws3["A2"].font = SUB_FONT
for zone, dist in [("Near — 5 m from Dispatch (A-items)", "A"), ("Mid — 15 m (B-items)", "B"), ("Far — 30 m (C-items)", "C")]:
    pass
layout_rows = [
    ["DISPATCH / PACKING  --->", "", "", ""],
    ["NEAR (5 m) — A-items", ", ".join(s["sku"] for s in ranked if s["abc"] == "A") or "—", "", ""],
    ["MID (15 m) — B-items", ", ".join(s["sku"] for s in ranked if s["abc"] == "B") or "—", "", ""],
    ["FAR (30 m) — C-items", ", ".join(s["sku"] for s in ranked if s["abc"] == "C") or "—", "", ""],
]
for row in layout_rows:
    ws3.append(row)
    for cell in ws3[ws3.max_row]:
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.font = Font(bold=True) if cell.column == 1 else Font(size=10)
    ws3.row_dimensions[ws3.max_row].height = 42
ws3.column_dimensions["A"].width = 30
ws3.column_dimensions["B"].width = 90
ws3.column_dimensions["C"].width = 10
ws3.column_dimensions["D"].width = 10
# Colour the zone rows (rows 4=Near, 5=Mid, 6=Far)
for r, colour in [(4, "E2F2EF"), (5, "FDF3E0"), (6, "FCE4E4")]:
    for c in range(1, 5):
        ws3.cell(row=r, column=c).fill = PatternFill("solid", fgColor=colour)

wb.save("warehouse_slotting.xlsx")
print("Built warehouse_slotting.xlsx")
