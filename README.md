# 🥗 Healthy Lifestyle Planner — Weekly Plan Generator

A desktop GUI application built with Python and Tkinter that lets users build a personalised weekly healthy lifestyle plan by selecting sports, food plans, and activities — then export it in multiple formats.

---

## How to Run

**Requirements:**
```bash
pip install openpyxl
```
Tkinter is included in the standard Python library — no extra install needed.

```bash
python HealthyLifestyle.py
```

---

## How to Use

1. **Import** your Excel file (`.xlsx`) containing three columns — Sports (A), Food Plans (B), Activities (C)
2. **Select a category** from the dropdown (Sports / Food Plans / Activities)
3. **Add items** manually from the left listbox to the right selected listbox, or hit **Randomize** to auto-pick 7 items per category
4. **Enter a week number** and choose an export format
5. **Export** your weekly plan as `.txt`, `.xlsx`, or `.json`

---

## Features

- **Excel import** — loads Sports, Food Plans, and Activities from columns A, B, C of any `.xlsx` file using `openpyxl`
- **Category dropdown** — switch between the three categories; the listbox updates accordingly
- **Manual selection** — add/delete individual items to/from your weekly plan (max 7 per category)
- **Randomize** — auto-selects 7 random items per category across all three at once (requires at least 7 items per category)
- **Live text preview** — the text widget updates in real time as you add, delete, or randomize
- **Multi-format export** — saves the weekly plan as:
  - `.txt` — plain text
  - `.xlsx` — structured spreadsheet with Day 1–7 as rows and categories as columns
  - `.json` — nested JSON with categories as keys and items as arrays
- **Week-numbered filenames** — exported files are named `HealthyLifeStyleForWeekN` automatically

---

## Expected Excel Input Format

| A (Sports)   | B (Food Plans) | C (Activities) |
|---|---|---|
| Swimming     | Salad          | Yoga           |
| Running      | Grilled Chicken| Meditation     |
| ...          | ...            | ...            |

---

## Project Structure

```
HealthyLifestyle.py       # Single-file application — all logic and GUI in one HealthyLifestyle class
data.xlsx                 # Sample input file with Sports, Food Plans, and Activities
HealthyLifeStyleForWeek1.txt    # Sample exported text plan
HealthyLifeStyleForWeek1.xlsx   # Sample exported Excel plan
HealthyLifeStyleForWeek1.json   # Sample exported JSON plan
```

---
