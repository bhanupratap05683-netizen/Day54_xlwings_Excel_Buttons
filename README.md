# Day 54 – xlwings: Excel Buttons

**Phase 4 | 84-Day Python & Excel Roadmap**

## What This Does

Four Python functions connected to clickable Excel buttons. Each button triggers a live Python script that reads from and writes back to the open Excel workbook — no manual code execution required.

| Button | Function | Action |
|---|---|---|
| Refresh Prices | `refresh_prices()` | Updates Column E with new stock prices |
| Highlight Gains | `highlight_gains()` | Colors P&L green (profit) / red (loss) |
| Export Report | `export_report()` | Saves timestamped snapshot Excel file |
| Reset Prices | `reset_prices()` | Restores Column E to original buy prices |

## Files

```
day54_buttons.py          # All 4 button functions (main logic)
day54_setup_buttons.py    # One-time script to add buttons to Excel via COM API
Day54_xlwings_Buttons.xlsx # Practice sheet: Stock Portfolio with 8 Indian stocks
```

## Concepts Covered

- `xw.Book.caller()` — captures the workbook that triggered the button click
- `sheet.range().value` — read/write cell values from Python
- `sheet.range().color` — set background color with RGB tuple
- VBA `RunPython` macro — the bridge between Excel button and Python function
- `xw.Book()` — create a new workbook from within a button-triggered function

## How to Run

**Step 1:** Install xlwings
```bash
pip install xlwings
```

**Step 2:** Set up xlwings Quick Start (first time only)
```bash
xlwings quickstart day54_project
```

**Step 3:** Add buttons to Excel
```bash
python day54_setup_buttons.py
```

**Step 4:** Open `Day54_xlwings_Buttons.xlsx` → click any button → Python runs automatically.

**Test standalone logic (no Excel needed):**
```bash
python day54_buttons.py
```

## Manual VBA Setup (if COM API fails)

Open Excel → `ALT+F11` → Insert Module → paste:

```vba
Sub RefreshPrices()
    RunPython "import day54_buttons; day54_buttons.refresh_prices()"
End Sub
```

Then: Insert → Shapes → Rectangle → Right Click → Assign Macro → select `RefreshPrices`.

## Portfolio Connection

> Day 78 Financial Dashboard uses button-triggered Python to refresh live API data into Excel. Today's pattern (button → RunPython → Python function → Excel update) is the exact same architecture used in that final project.
