"""
Day 54 - Button Setup Helper
Run this ONCE to add xlwings buttons to your Excel file programmatically.

IMPORTANT: This script uses Windows-only COM API (xlwings + win32com).
If you're on Windows: run this script once, then use the Excel file normally.
If you're on Mac: add buttons manually via Insert > Button in Excel.
"""

import xlwings as xw

# ─────────────────────────────────────────────────────────
# HOW BUTTONS WORK IN xlwings (THE CORE CONCEPT):
#
# Step 1: You write a Python function in day54_buttons.py
# Step 2: xlwings creates a VBA macro inside Excel that calls:
#           RunPython("import day54_buttons; day54_buttons.your_function()")
# Step 3: You assign that VBA macro to a button shape in Excel
# Step 4: User clicks button → VBA fires → Python runs → Excel updates
#
# The flow:  [Excel Button Click]
#                   ↓
#            [VBA Macro: RunPython("...")]
#                   ↓
#            [xlwings bridge]
#                   ↓
#            [Python function executes]
#                   ↓
#            [Results written back to Excel]
# ─────────────────────────────────────────────────────────


def setup_buttons():
    """
    Opens the Excel file and adds 4 buttons with correct macro assignments.
    Windows only - uses COM automation via xlwings.
    """
    wb = xw.Book('Day54_xlwings_Buttons.xlsx')
    sheet = wb.sheets['Stock Portfolio']

    # xlwings Quick Start: adds xlwings VBA module to workbook
    # This is REQUIRED - it installs the RunPython macro infrastructure
    # Without this, clicking the button does nothing
    xw.apps.active.api.Run("xlwings.InitializePy")

    # Button positions (left, top, width, height) in Excel points
    buttons_config = [
        {
            'name':    'btn_refresh',
            'label':   '▶ Refresh Prices',
            'macro':   "import day54_buttons; day54_buttons.refresh_prices()",
            'left':    10, 'top': 370, 'width': 140, 'height': 28,
        },
        {
            'name':    'btn_highlight',
            'label':   '🎨 Highlight Gains',
            'macro':   "import day54_buttons; day54_buttons.highlight_gains()",
            'left':    160, 'top': 370, 'width': 140, 'height': 28,
        },
        {
            'name':    'btn_export',
            'label':   '📤 Export Report',
            'macro':   "import day54_buttons; day54_buttons.export_report()",
            'left':    310, 'top': 370, 'width': 140, 'height': 28,
        },
        {
            'name':    'btn_reset',
            'label':   '↩ Reset Prices',
            'macro':   "import day54_buttons; day54_buttons.reset_prices()",
            'left':    460, 'top': 370, 'width': 140, 'height': 28,
        },
    ]

    for cfg in buttons_config:
        # Add button shape using Excel's COM API
        btn = sheet.api.Buttons.Add(cfg['left'], cfg['top'], cfg['width'], cfg['height'])
        btn.Text = cfg['label']
        btn.Name = cfg['name']

        # Assign the VBA macro (auto-created by xlwings Quick Start)
        # This is the RunPython call that bridges Excel → Python
        btn.OnAction = f'RunPython ("{cfg["macro"]}")'

    wb.save()
    print("4 buttons added successfully to Stock Portfolio sheet.")
    print("Click any button in Excel to run the linked Python function.")


# ─────────────────────────────────────────────────────────
# MANUAL VBA ALTERNATIVE (if setup_buttons() doesn't work)
# Open Excel → ALT+F11 → Insert Module → paste this:
#
# Sub RefreshPrices()
#     RunPython "import day54_buttons; day54_buttons.refresh_prices()"
# End Sub
#
# Sub HighlightGains()
#     RunPython "import day54_buttons; day54_buttons.highlight_gains()"
# End Sub
#
# Sub ExportReport()
#     RunPython "import day54_buttons; day54_buttons.export_report()"
# End Sub
#
# Sub ResetPrices()
#     RunPython "import day54_buttons; day54_buttons.reset_prices()"
# End Sub
#
# Then: Insert > Shapes > Rectangle → right click → Assign Macro
# ─────────────────────────────────────────────────────────


if __name__ == '__main__':
    print("Run setup_buttons() to add buttons to your Excel file.")
    print("NOTE: This requires xlwings Quick Start to be run first.")
    print("Command: xlwings quickstart day54_project")
    print()
    setup_buttons()
