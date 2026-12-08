# Warehouse Slotting & Layout Optimizer

**By Nova Chandu Nadendla** — MSc Technical Logistics, Universität Duisburg-Essen
Team Lead – Inbound & Outbound Operations, YQN Logistics, Dormagen

> **All data in this project is SIMULATED and anonymised.** It is not real
> YQN Logistics or Kohli Polymers company data. It is modelled on the kind
> of storage-allocation and layout work described below.

## The problem

Fast-moving SKUs are often stored far from packing / dispatch, so
pickers walk further than they need to — every day, on every order.

At YQN Logistics I allocate storage locations for incoming goods so
stock is quickly locatable and warehouse space is used well. At Kohli
Polymers I restructured a disorganised storage area, improving
accessibility, material flow and workflow efficiency. This project
does that allocation systematically instead of by habit.

## Method

ABC velocity analysis — a standard logistics-systems method from
Chandu's MSc coursework (Logistics Systems, Material Flow):

1. Rank SKUs by picks per day → **ABC class**
   - A = top 20% of SKUs by picks
   - B = next 30%
   - C = the rest
2. Zones by one-way distance from dispatch:
   - **Near = 5 m, Mid = 15 m, Far = 30 m**
3. **Before:** SKUs in their current (simulated, mostly scattered) zones.
   **After:** A → Near, B → Mid, C → Far.
4. Travel per day = picks × 2 × distance (go and return).
   Walking time = travel ÷ 1.2 m/s (normal warehouse walking speed
   with a trolley / PDA in hand).
5. Compare before vs after.

Picking, scanning and packing time is unchanged — only walking time
is counted, so the saving is honest and explainable.

## Simulated result (seed 7, reproducible)

- 40 SKUs, **1,109 picks per day** (team total, not per person)
- **25 of 40 SKUs** need to move to their optimal zone
- Travel **before: 43,020 m/day** (597.5 min walking, team total)
- Travel **after: 23,890 m/day** (331.8 min walking, team total)
- **Saved: 19,130 m/day — 44.5% less walking**
  - 265.7 minutes per day, 22.1 hours per 5-day week, team total
  - 95.7 km less walking per week, team total

The 44.5% figure is large because the simulated "before" layout is
deliberately scattered, like the disorganised storage area at Kohli
before it was restructured. In a real warehouse the saving would be
smaller — the point here is the *method*, and that the model shows
its working.

## Tools used

- Microsoft Excel (proficient) — model, formulas, layout map
- Python (basic) — `random` + `openpyxl` to generate the data and
  build the workbook reproducibly
- Coursework: Logistics Systems, Material Flow, Operations Planning

## Files

| File | What it is |
|---|---|
| `warehouse_slotting.xlsx` | The workbook. Open it in Excel / LibreOffice. |
| `slotting_model.py` | Generates the simulated data, does the ABC analysis, builds the workbook. |
| `README.md` | This file. |

### Workbook sheets

- **SKU_Data** — 40 SKUs, picks/day, ABC class, current vs optimal
  zone, relocate? (YES/No), and live travel formulas per SKU.
- **Before_vs_After** — total travel and walking time before vs after,
  per day and per week.
- **Layout_Map** — zone map (not to scale): Near = A-items, Mid =
  B-items, Far = C-items, with the SKU lists per zone.

## How to run it (2-minute demo)

```bash
cd warehouse-slotting-layout-optimizer
python3 slotting_model.py
```

Then open `warehouse_slotting.xlsx`:
1. Show **Before_vs_After** — 44.5% less walking, 19,130 m saved/day.
2. Open **SKU_Data**, filter "Relocate? = YES" — those 25 SKUs are
   the actual move list for a weekend re-slotting.
3. Explain the trade-off you would check in real life: heavy items
   (weight is in the data) should not go on high shelves even if they
   are A-items, and seasonal fast movers need re-slotting again.

## Skills demonstrated

Material Flow, Storage Location Allocation, Process Optimization,
ABC Analysis, Warehouse Layout, Microsoft Excel, Python.
