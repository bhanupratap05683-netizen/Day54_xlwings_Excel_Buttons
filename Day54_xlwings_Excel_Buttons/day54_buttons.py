"""
Day 54 - xlwings: Excel Buttons
Concept: Create Python functions that run when Excel buttons are clicked.
Each function here is assigned to a button inside Excel via VBA RunPython macro.
"""

import xlwings as xw
from datetime import datetime
import random  # Simulates live price fetch (replace with real API on Day 61)


# ─────────────────────────────────────────────────────────
# CONCEPT 1: xw.Book.caller()
# When a button is clicked in Excel, xlwings passes the workbook
# that triggered the event. Book.caller() captures that reference.
# This means you don't hardcode the file path - Excel tells Python
# which file called it. That's the key to button-driven automation.
# ─────────────────────────────────────────────────────────

def refresh_prices():
    """
    BUTTON 1: Refresh Prices
    Updates Column E (Current Price) with new simulated prices.
    In real use: replace random with an API call (Day 61).
    """
    wb = xw.Book.caller()           # Get the workbook that clicked the button
    sheet = wb.sheets['Stock Portfolio']

    # Original buy prices (to simulate realistic movement ±5%)
    buy_prices = [2450, 1520, 1680, 3800, 425, 7100, 3200, 10500]

    print("Refreshing prices...")
    for i, buy in enumerate(buy_prices):
        row = i + 5  # Data starts at row 5
        # Simulate ±5% price movement
        change = random.uniform(-0.05, 0.05)
        new_price = round(buy * (1 + change), 2)
        sheet.range(f'E{row}').value = new_price  # Write to Column E

    print(f"Prices refreshed at {datetime.now().strftime('%H:%M:%S')}")


# ─────────────────────────────────────────────────────────
# CONCEPT 2: sheet.range().color
# xlwings lets you set background color using an RGB tuple.
# You read a cell value, apply business logic (profit/loss),
# then paint the cell accordingly. This is conditional formatting
# done dynamically from Python - far more powerful than Excel's
# built-in conditional formatting because you can use any Python logic.
# ─────────────────────────────────────────────────────────

def highlight_gains():
    """
    BUTTON 2: Highlight Gains
    Colors P&L column (H): green if profit, red if loss, white if zero.
    """
    wb = xw.Book.caller()
    sheet = wb.sheets['Stock Portfolio']

    GREEN = (198, 239, 206)   # Light green - standard profit color
    RED   = (255, 199, 206)   # Light red   - standard loss color
    WHITE = (255, 255, 255)

    for row in range(5, 13):  # Rows 5 to 12 (8 stocks)
        pnl = sheet.range(f'H{row}').value  # Read P&L value

        if pnl is None:
            continue
        elif pnl > 0:
            sheet.range(f'H{row}').color = GREEN
        elif pnl < 0:
            sheet.range(f'H{row}').color = RED
        else:
            sheet.range(f'H{row}').color = WHITE

    print("Gains highlighted successfully.")


# ─────────────────────────────────────────────────────────
# CONCEPT 3: Writing to a new workbook from a button click
# You can create/save entirely new Excel files triggered by a button.
# This is how you build "Export Report" buttons in real finance tools.
# xw.Book() creates a new blank workbook in memory.
# ─────────────────────────────────────────────────────────

def export_report():
    """
    BUTTON 3: Export Report
    Takes a snapshot of current portfolio data → saves as new timestamped Excel file.
    """
    wb = xw.Book.caller()
    sheet = wb.sheets['Stock Portfolio']

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_path = f'Portfolio_Snapshot_{timestamp}.xlsx'

    # Read the full data range (headers + 8 rows of stocks + total)
    data = sheet.range('A4:I13').value  # Returns list of lists

    # Create new workbook for the report
    report_wb = xw.Book()
    report_sheet = report_wb.sheets[0]
    report_sheet.name = 'Snapshot'

    # Write headers and data
    report_sheet.range('A1').value = f'Portfolio Snapshot - {datetime.now().strftime("%d %b %Y %H:%M")}'
    report_sheet.range('A3').value = data  # Pastes entire 2D list at once

    # Save and close
    report_wb.save(output_path)
    report_wb.close()

    print(f"Report exported: {output_path}")


# ─────────────────────────────────────────────────────────
# CONCEPT 4: Reset function
# Buttons can also undo/reset state. This writes original
# hardcoded buy prices back to Column E.
# ─────────────────────────────────────────────────────────

def reset_prices():
    """
    BUTTON 4: Reset
    Restores Column E to original buy prices.
    """
    wb = xw.Book.caller()
    sheet = wb.sheets['Stock Portfolio']

    original = [2450.00, 1520.00, 1680.00, 3800.00, 425.00, 7100.00, 3200.00, 10500.00]

    for i, price in enumerate(original):
        sheet.range(f'E{i + 5}').value = price
        sheet.range(f'H{i + 5}').color = None  # Clear highlight colors

    print("Prices reset to original buy prices.")


# ─────────────────────────────────────────────────────────
# STANDALONE TEST MODE
# Run this file directly (python day54_buttons.py) to test
# logic without needing the Excel button click.
# xw.Book.caller() only works when called FROM Excel.
# ─────────────────────────────────────────────────────────

if __name__ == '__main__':
    print("Running in standalone test mode (not from Excel button)")
    print("To test with buttons: open the Excel file → click a button")
    print()

    # Simulate what refresh_prices() does without Excel
    buy_prices = [2450, 1520, 1680, 3800, 425, 7100, 3200, 10500]
    print("Simulated new prices:")
    for i, buy in enumerate(buy_prices):
        change = random.uniform(-0.05, 0.05)
        new_price = round(buy * (1 + change), 2)
        pnl = new_price - buy
        symbol = "▲" if pnl > 0 else "▼"
        print(f"  Stock {i+1}: ₹{buy} → ₹{new_price}  {symbol} ₹{pnl:.2f}")
