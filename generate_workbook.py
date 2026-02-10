#!/usr/bin/env python3
"""
PBI Wealth & Lifestyle Optimiser v1.0
Generates a dynamic Excel workbook for Australian PBI employees.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from openpyxl.chart import (
    AreaChart, PieChart, BarChart, Reference, Series
)
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.worksheet.datavalidation import DataValidation
from copy import copy

# ──────────────────────────────────────────────────────────────
# Style constants
# ──────────────────────────────────────────────────────────────
NAVY = "1B2A4A"
TEAL = "00838F"
GOLD = "F9A825"
LIGHT_GREY = "F5F5F5"
WHITE = "FFFFFF"
GREEN_FILL = "E8F5E9"
RED_FILL = "FFEBEE"

header_font = Font(name="Calibri", bold=True, size=12, color=WHITE)
title_font = Font(name="Calibri", bold=True, size=14, color=NAVY)
section_font = Font(name="Calibri", bold=True, size=11, color=TEAL)
input_font = Font(name="Calibri", size=11)
value_font = Font(name="Calibri", size=11, bold=True)
currency_fmt = '#,##0'
currency_fmt_neg = '#,##0;[Red]-#,##0'
pct_fmt = '0.00%'
dollar_fmt = '$#,##0'
dollar_fmt_dec = '$#,##0.00'

navy_fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
teal_fill = PatternFill(start_color=TEAL, end_color=TEAL, fill_type="solid")
gold_fill = PatternFill(start_color=GOLD, end_color=GOLD, fill_type="solid")
light_fill = PatternFill(start_color=LIGHT_GREY, end_color=LIGHT_GREY, fill_type="solid")
green_fill = PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid")
white_fill = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")

thin_border = Border(
    left=Side(style='thin', color='CCCCCC'),
    right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),
    bottom=Side(style='thin', color='CCCCCC'),
)


def apply_style(ws, row, col, font=None, fill=None, alignment=None,
                border=None, number_format=None):
    cell = ws.cell(row=row, column=col)
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if border:
        cell.border = border
    if number_format:
        cell.number_format = number_format
    return cell


def style_range(ws, row_start, row_end, col_start, col_end, **kwargs):
    for r in range(row_start, row_end + 1):
        for c in range(col_start, col_end + 1):
            apply_style(ws, r, c, **kwargs)


# ──────────────────────────────────────────────────────────────
# Sheet 4: Assumptions_CSV
# ──────────────────────────────────────────────────────────────
def build_assumptions_csv(wb):
    ws = wb.create_sheet("Assumptions_CSV")
    csv_data = [
        ["Category", "Parameter", "Value", "Description"],
        ["Tax_Rates", "Bracket_1_Limit", 18200, "Tax Free Threshold"],
        ["Tax_Rates", "Bracket_2_Limit", 45000, "16% Rate Threshold"],
        ["Tax_Rates", "Bracket_3_Limit", 135000, "30% Rate Threshold"],
        ["Tax_Rates", "Bracket_4_Limit", 190000, "37% Rate Threshold"],
        ["Tax_Rates", "Rate_1", 0.00, "Rate for 0-18200"],
        ["Tax_Rates", "Rate_2", 0.16, "Rate for 18201-45000"],
        ["Tax_Rates", "Rate_3", 0.30, "Rate for 45001-135000"],
        ["Tax_Rates", "Rate_4", 0.37, "Rate for 135001-190000"],
        ["Tax_Rates", "Rate_5", 0.45, "Rate for 190001+"],
        ["Tax_Rates", "Medicare_Levy", 0.02, "Standard Levy"],
        ["FBT_PBI", "Exemption_Cap_Gross", 30000, "Standard PBI Cap"],
        ["FBT_PBI", "Meal_Ent_Cap_Gross", 5000, "Meal Entertainment"],
        ["FBT_PBI", "Gross_Up_Type2", 1.8868, "Non-GST Gross Up"],
        ["Land_Tax_QLD", "Threshold", 600000, "Individual Threshold"],
        ["Land_Tax_QLD", "Base_Tax", 500, "Tax at Threshold"],
        ["Land_Tax_QLD", "Rate_Above", 0.010, "1.0 cents per dollar"],
        ["Land_Tax_NSW", "Threshold", 1075000, "Frozen 2025 Threshold"],
        ["Land_Tax_NSW", "Base_Tax", 100, "Tax at Threshold"],
        ["Land_Tax_NSW", "Rate_Above", 0.016, "1.6 cents per dollar"],
        ["Land_Tax_VIC", "Threshold", 300000, "Investment Threshold (Simplified)"],
        ["Land_Tax_VIC", "Base_Tax", 1350, "Base + COVID Flat"],
        ["Land_Tax_VIC", "Rate_Above", 0.004, "Includes COVID surcharge approx"],
        ["Land_Tax_ACT", "Threshold", 0, "No Tax Free Threshold"],
        ["Land_Tax_ACT", "Base_Tax", 1500, "Fixed Charge approx"],
        ["Land_Tax_ACT", "Rate_Above", 0.0114, "Average Rate approx"],
        ["Stamp_Duty", "QLD_Rate_800k", 21850, "Duty on $800k inv"],
        ["Stamp_Duty", "NSW_Rate_800k", 30412, "Duty on $800k inv"],
        ["Stamp_Duty", "VIC_Rate_800k", 43070, "Duty on $800k inv"],
        ["Stamp_Duty", "ACT_Rate_800k", 22158, "Duty on $800k inv"],
        ["EV_Lease", "Atto3_Annual_Cost", 14000, "Pre-tax deduction estimate"],
        ["EV_Lease", "Seal_Annual_Cost", 18000, "Pre-tax deduction estimate"],
        ["Battery", "STC_Zone_Rating", 1.155, "Zone 3 Multiplier"],
        ["Battery", "STC_Price", 37.00, "Market Price per STC"],
        ["Battery", "Deeming_Pre_May", 5, "Years"],
        ["Battery", "Deeming_Post_May", 4, "Years"],
    ]
    for r_idx, row_data in enumerate(csv_data, 1):
        for c_idx, val in enumerate(row_data, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    # Header styling
    for c in range(1, 5):
        apply_style(ws, 1, c, font=header_font, fill=navy_fill,
                     alignment=Alignment(horizontal='center'))
    # Auto-width
    for col in range(1, 5):
        ws.column_dimensions[get_column_letter(col)].width = 22
    return ws


# ──────────────────────────────────────────────────────────────
# Sheet 3: Ref_Data
# ──────────────────────────────────────────────────────────────
def build_ref_data(wb):
    ws = wb.create_sheet("Ref_Data")

    # ── Tax Brackets Table ──
    ws.cell(row=1, column=1, value="INCOME TAX BRACKETS 2025-26")
    apply_style(ws, 1, 1, font=title_font)
    ws.merge_cells('A1:E1')
    headers = ["Bracket", "Lower", "Upper", "Rate", "Base Tax"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h)
        apply_style(ws, 2, c, font=header_font, fill=navy_fill,
                     alignment=Alignment(horizontal='center'))
    brackets = [
        [1, 0, 18200, 0.00, 0],
        [2, 18201, 45000, 0.16, 0],
        [3, 45001, 135000, 0.30, 4288],
        [4, 135001, 190000, 0.37, 31288],
        [5, 190001, 9999999, 0.45, 51638],
    ]
    for r_idx, bdata in enumerate(brackets, 3):
        for c_idx, val in enumerate(bdata, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
            if c_idx in (2, 3, 5):
                apply_style(ws, r_idx, c_idx, number_format=currency_fmt)
            elif c_idx == 4:
                apply_style(ws, r_idx, c_idx, number_format=pct_fmt)

    # ── FBT PBI Constants ──
    ws.cell(row=9, column=1, value="FBT / PBI CONSTANTS")
    apply_style(ws, 9, 1, font=title_font)
    ws.merge_cells('A9:C9')
    fbt_data = [
        ["PBI Gross-Up Cap", 30000],
        ["Meal Ent Cap", 5000],
        ["Type 2 Gross-Up Rate", 1.8868],
        ["Medicare Levy Rate", 0.02],
        ["Medicare Threshold", 31279],
        ["Div 293 Threshold", 250000],
        ["Div 293 Rate", 0.15],
        ["Super Guarantee Rate", 0.12],
    ]
    for c in [1, 2]:
        apply_style(ws, 10, c, font=header_font, fill=teal_fill,
                     alignment=Alignment(horizontal='center'))
    ws.cell(row=10, column=1, value="Parameter")
    ws.cell(row=10, column=2, value="Value")
    for r_idx, (param, val) in enumerate(fbt_data, 11):
        ws.cell(row=r_idx, column=1, value=param)
        ws.cell(row=r_idx, column=2, value=val)

    # ── Land Tax Table ──
    ws.cell(row=20, column=1, value="LAND TAX BY STATE")
    apply_style(ws, 20, 1, font=title_font)
    ws.merge_cells('A20:E20')
    lt_headers = ["State", "Threshold", "Base Tax", "Rate Above", "Notes"]
    for c, h in enumerate(lt_headers, 1):
        ws.cell(row=21, column=c, value=h)
        apply_style(ws, 21, c, font=header_font, fill=navy_fill,
                     alignment=Alignment(horizontal='center'))
    lt_data = [
        ["QLD", 600000, 500, 0.010, "Individual threshold"],
        ["NSW", 1075000, 100, 0.016, "Frozen 2025"],
        ["VIC", 300000, 1350, 0.004, "Incl COVID surcharge"],
        ["ACT", 0, 1500, 0.0114, "No threshold, avg rate"],
    ]
    for r_idx, row_d in enumerate(lt_data, 22):
        for c_idx, val in enumerate(row_d, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
            if c_idx in (2, 3):
                apply_style(ws, r_idx, c_idx, number_format=currency_fmt)
            elif c_idx == 4:
                apply_style(ws, r_idx, c_idx, number_format='0.000%')

    # ── Stamp Duty Table ──
    ws.cell(row=28, column=1, value="STAMP DUTY (on $800k)")
    apply_style(ws, 28, 1, font=title_font)
    ws.merge_cells('A28:C28')
    for c, h in enumerate(["State", "Duty Amount"], 1):
        ws.cell(row=29, column=c, value=h)
        apply_style(ws, 29, c, font=header_font, fill=teal_fill,
                     alignment=Alignment(horizontal='center'))
    sd_data = [["QLD", 21850], ["NSW", 30412], ["VIC", 43070], ["ACT", 22158]]
    for r_idx, (st, val) in enumerate(sd_data, 30):
        ws.cell(row=r_idx, column=1, value=st)
        ws.cell(row=r_idx, column=2, value=val)
        apply_style(ws, r_idx, 2, number_format=currency_fmt)

    # ── EV Lease Costs ──
    ws.cell(row=36, column=1, value="EV NOVATED LEASE COSTS")
    apply_style(ws, 36, 1, font=title_font)
    ws.merge_cells('A36:C36')
    for c, h in enumerate(["Vehicle", "Annual Cost"], 1):
        ws.cell(row=37, column=c, value=h)
        apply_style(ws, 37, c, font=header_font, fill=navy_fill,
                     alignment=Alignment(horizontal='center'))
    ws.cell(row=38, column=1, value="BYD Atto 3")
    ws.cell(row=38, column=2, value=14000)
    ws.cell(row=39, column=1, value="BYD Seal")
    ws.cell(row=39, column=2, value=18000)
    apply_style(ws, 38, 2, number_format=currency_fmt)
    apply_style(ws, 39, 2, number_format=currency_fmt)

    # ── Battery STC ──
    ws.cell(row=42, column=1, value="BATTERY STC REBATE")
    apply_style(ws, 42, 1, font=title_font)
    ws.merge_cells('A42:C42')
    for c, h in enumerate(["Parameter", "Value"], 1):
        ws.cell(row=43, column=c, value=h)
        apply_style(ws, 43, c, font=header_font, fill=teal_fill,
                     alignment=Alignment(horizontal='center'))
    batt_data = [
        ["STC Zone Rating", 1.155],
        ["STC Price ($/STC)", 37.00],
        ["Deeming (pre May 2026)", 5],
        ["Deeming (post May 2026)", 4],
    ]
    for r_idx, (p, v) in enumerate(batt_data, 44):
        ws.cell(row=r_idx, column=1, value=p)
        ws.cell(row=r_idx, column=2, value=v)

    # ── Growth / Other Assumptions ──
    ws.cell(row=50, column=1, value="GROWTH ASSUMPTIONS")
    apply_style(ws, 50, 1, font=title_font)
    ws.merge_cells('A50:C50')
    for c, h in enumerate(["Parameter", "Value"], 1):
        ws.cell(row=51, column=c, value=h)
        apply_style(ws, 51, c, font=header_font, fill=navy_fill,
                     alignment=Alignment(horizontal='center'))
    growth = [
        ["Property Growth (p.a.)", 0.05],
        ["Rental Yield", 0.04],
        ["Property Costs (% of value p.a.)", 0.01],
        ["Salary Growth (p.a.)", 0.03],
        ["Inflation / CPI", 0.025],
        ["Super Return (p.a.)", 0.07],
        ["Cash/Offset Rate", 0.05],
    ]
    for r_idx, (p, v) in enumerate(growth, 52):
        ws.cell(row=r_idx, column=1, value=p)
        ws.cell(row=r_idx, column=2, value=v)
        apply_style(ws, r_idx, 2, number_format=pct_fmt)

    # Column widths
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 24
    return ws


# ──────────────────────────────────────────────────────────────
# Sheet 2: Calc_Engine
# ──────────────────────────────────────────────────────────────
def build_calc_engine(wb):
    ws = wb.create_sheet("Calc_Engine")

    # Reference shortcuts - Dashboard inputs will be at known cells
    # Dashboard!C4 = Salary, C6 = PBI Toggle, C8 = Mortgage Mode
    # Dashboard!C10 = Property Price, C12 = State, C14 = EV Config
    # Dashboard!C16 = Battery Date, C18 = Interest Rate
    # Dashboard!C20 = Battery Size kWh

    years = list(range(2026, 2036))  # FY2026 to FY2035 = 10 years
    num_years = len(years)

    # Column layout: A = labels, B..K = FY2026..FY2035
    # ── Header Row ──
    ws.cell(row=1, column=1, value="CALCULATION ENGINE")
    apply_style(ws, 1, 1, font=Font(name="Calibri", bold=True, size=16, color=NAVY))
    ws.merge_cells('A1:K1')

    # Year headers in row 2
    ws.cell(row=2, column=1, value="Line Item")
    apply_style(ws, 2, 1, font=header_font, fill=navy_fill,
                 alignment=Alignment(horizontal='center'))
    for i, yr in enumerate(years):
        col = i + 2  # B=2, C=3, ... K=11
        ws.cell(row=2, column=col, value=f"FY{yr}")
        apply_style(ws, 2, col, font=header_font, fill=navy_fill,
                     alignment=Alignment(horizontal='center'))

    row = 3  # current row pointer

    def section_header(ws, row, title):
        ws.cell(row=row, column=1, value=title)
        apply_style(ws, row, 1, font=Font(name="Calibri", bold=True, size=11, color=WHITE),
                     fill=teal_fill)
        for c in range(2, num_years + 2):
            apply_style(ws, row, c, fill=teal_fill)
        return row + 1

    def label_row(ws, row, label):
        ws.cell(row=row, column=1, value=label)
        apply_style(ws, row, 1, font=Font(name="Calibri", size=10),
                     alignment=Alignment(indent=1))
        return row

    # Helper to get col letter for year index (0-based)
    def ycol(yr_idx):
        return get_column_letter(yr_idx + 2)

    # ════════════════════════════════════════════════════════════
    # SECTION 1: INCOME & PACKAGING
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "1. INCOME & SALARY PACKAGING")

    # Row 4: Gross Salary (grows 3% p.a.)
    r_salary = row
    label_row(ws, row, "Gross Salary")
    for i in range(num_years):
        col = ycol(i)
        if i == 0:
            ws.cell(row=row, column=i+2).value = f"=Dashboard!C4"
        else:
            prev = ycol(i - 1)
            ws.cell(row=row, column=i+2).value = f"={prev}{row}*(1+Ref_Data!B52)"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row 5: Super Guarantee (12% of salary)
    r_super = row
    label_row(ws, row, "Super Guarantee (12%)")
    for i in range(num_years):
        col = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={ycol(i)}{r_salary}*Ref_Data!B18"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row 6: Living Expense Packaging Deduction
    r_living = row
    label_row(ws, row, "Living Exp Packaging Deduction")
    for i in range(num_years):
        ws.cell(row=row, column=i+2).value = (
            f'=IF(Dashboard!C6="Max Caps",Ref_Data!B11/Ref_Data!B13,0)'
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row 7: Meal Entertainment Deduction
    r_meal = row
    label_row(ws, row, "Meal Ent Packaging Deduction")
    for i in range(num_years):
        ws.cell(row=row, column=i+2).value = (
            f'=IF(Dashboard!C6="Max Caps",Ref_Data!B12/Ref_Data!B13,0)'
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row 8: Total Packaging Deductions
    r_pkg_total = row
    label_row(ws, row, "Total Packaging Deductions")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_living}+{c}{r_meal}"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row 9: Reportable Fringe Benefits
    r_rfb = row
    label_row(ws, row, "Reportable Fringe Benefits")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_pkg_total}*Ref_Data!B13"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # ════════════════════════════════════════════════════════════
    # SECTION 2: NOVATED LEASE (EV)
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "2. NOVATED LEASE (EV FBT EXEMPT)")

    # Row: EV Pre-tax Deduction
    r_ev_deduct = row
    label_row(ws, row, "EV Pre-Tax Lease Deduction")
    for i in range(num_years):
        # EV cost: 0 EVs=0, 1 EV=14000, 2 EVs=14000+18000
        ws.cell(row=row, column=i+2).value = (
            f'=IF(Dashboard!C14="2 EVs (Atto3 + Seal)",'
            f'Ref_Data!B38+Ref_Data!B39,'
            f'IF(Dashboard!C14="1 EV (Atto3)",Ref_Data!B38,0))'
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: FBT on EVs (exempt for PBI + EV = $0)
    r_ev_fbt = row
    label_row(ws, row, "FBT on EV Lease (Exempt)")
    for i in range(num_years):
        ws.cell(row=row, column=i+2).value = 0
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # ════════════════════════════════════════════════════════════
    # SECTION 3: TAX CALCULATION
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "3. TAX CALCULATION")

    # Row: Taxable Income
    r_taxable = row
    label_row(ws, row, "Taxable Income")
    for i in range(num_years):
        c = ycol(i)
        # Taxable = Gross - Packaging - EV deduction
        ws.cell(row=row, column=i+2).value = (
            f"=MAX(0,{c}{r_salary}-{c}{r_pkg_total}-{c}{r_ev_deduct})"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: PAYG Tax  (progressive brackets via nested formulas)
    r_payg = row
    label_row(ws, row, "PAYG Income Tax")
    for i in range(num_years):
        c = ycol(i)
        ti = f"{c}{r_taxable}"
        # Build bracket formula referencing Ref_Data
        formula = (
            f"=IF({ti}<=18200,0,"
            f"IF({ti}<=45000,({ti}-18200)*0.16,"
            f"IF({ti}<=135000,4288+({ti}-45000)*0.30,"
            f"IF({ti}<=190000,31288+({ti}-135000)*0.37,"
            f"51638+({ti}-190000)*0.45))))"
        )
        ws.cell(row=row, column=i+2).value = formula
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Medicare Levy
    r_medicare = row
    label_row(ws, row, "Medicare Levy (2%)")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = (
            f"=IF({c}{r_taxable}>31279,{c}{r_taxable}*0.02,0)"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Div 293 Tax
    r_div293 = row
    label_row(ws, row, "Division 293 Tax")
    for i in range(num_years):
        c = ycol(i)
        # Div293 income = taxable + RFB + super
        div293_inc = f"({c}{r_taxable}+{c}{r_rfb}+{c}{r_super})"
        ws.cell(row=row, column=i+2).value = (
            f"=IF({div293_inc}>250000,"
            f"MIN(({div293_inc}-250000)*0.15,{c}{r_super}*0.15),0)"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Total Tax
    r_total_tax = row
    label_row(ws, row, "Total Tax Liability")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = (
            f"={c}{r_payg}+{c}{r_medicare}+{c}{r_div293}"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
        apply_style(ws, row, i+2, font=Font(bold=True, color="CC0000"))
    row += 1

    # Row: Net After-Tax Income
    r_net_income = row
    label_row(ws, row, "Net After-Tax Income")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = (
            f"={c}{r_salary}-{c}{r_pkg_total}-{c}{r_ev_deduct}-{c}{r_total_tax}"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
        apply_style(ws, row, i+2, font=Font(bold=True, color="006600"))
    row += 1

    # ════════════════════════════════════════════════════════════
    # SECTION 4: PROPERTY CASHFLOW
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "4. PROPERTY CASHFLOW (Investment)")

    # Row: Property Value (grows 5% p.a.)
    r_prop_val = row
    label_row(ws, row, "Property Value")
    for i in range(num_years):
        if i == 0:
            ws.cell(row=row, column=i+2).value = "=Dashboard!C10"
        else:
            prev = ycol(i - 1)
            ws.cell(row=row, column=i+2).value = f"={prev}{row}*(1+Ref_Data!B52)"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Land Value (60% of property value)
    r_land_val = row
    label_row(ws, row, "Land Value (60% of Property)")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_prop_val}*0.6"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Gross Rental Income (4% yield)
    r_rent = row
    label_row(ws, row, "Gross Rental Income")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_prop_val}*Ref_Data!B53"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Property Costs (1% of value)
    r_prop_costs = row
    label_row(ws, row, "Property Costs (1% of value)")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_prop_val}*Ref_Data!B54"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Mortgage Balance (IO assumed, starting at 80% LVR)
    r_mortgage = row
    label_row(ws, row, "Mortgage Balance (IO)")
    for i in range(num_years):
        if i == 0:
            ws.cell(row=row, column=i+2).value = "=Dashboard!C10*0.8"
        else:
            # IO loan - balance stays same unless extra repayments
            prev = ycol(i - 1)
            ws.cell(row=row, column=i+2).value = f"={prev}{row}"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Interest Expense
    r_interest = row
    label_row(ws, row, "Interest Expense")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_mortgage}*Dashboard!C18"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Land Tax
    r_land_tax = row
    label_row(ws, row, "Land Tax (State-Based)")
    for i in range(num_years):
        c = ycol(i)
        lv = f"{c}{r_land_val}"
        # State-based lookup using nested IFs
        formula = (
            f'=IF(Dashboard!C12="QLD",'
            f'IF({lv}<600000,0,500+({lv}-600000)*0.01),'
            f'IF(Dashboard!C12="NSW",'
            f'IF({lv}<1075000,0,100+({lv}-1075000)*0.016),'
            f'IF(Dashboard!C12="VIC",'
            f'IF({lv}<300000,0,1975+{lv}*0.004),'
            f'IF(Dashboard!C12="ACT",'
            f'1500+{lv}*0.0114,0))))'
        )
        ws.cell(row=row, column=i+2).value = formula
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Net Rental Cashflow
    r_net_rent = row
    label_row(ws, row, "Net Rental Cashflow")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = (
            f"={c}{r_rent}-{c}{r_prop_costs}-{c}{r_interest}-{c}{r_land_tax}"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Property Equity
    r_prop_equity = row
    label_row(ws, row, "Property Equity")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_prop_val}-{c}{r_mortgage}"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
        apply_style(ws, row, i+2, font=Font(bold=True))
    row += 1

    # ════════════════════════════════════════════════════════════
    # SECTION 5: BATTERY STC REBATE
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "5. BATTERY STC REBATE")

    r_batt_size = row
    label_row(ws, row, "Battery Size (kWh)")
    for i in range(num_years):
        ws.cell(row=row, column=i+2).value = "=Dashboard!C20"
        apply_style(ws, row, i+2, number_format='#,##0')
    row += 1

    r_deeming = row
    label_row(ws, row, "Deeming Period (Years)")
    for i in range(num_years):
        ws.cell(row=row, column=i+2).value = (
            '=IF(Dashboard!C16<DATE(2026,5,1),5,4)'
        )
    row += 1

    r_stc_rebate = row
    label_row(ws, row, "STC Rebate Value")
    for i in range(num_years):
        c = ycol(i)
        # Rebate only applies in year 1
        if i == 0:
            ws.cell(row=row, column=i+2).value = (
                f"={c}{r_batt_size}*Ref_Data!B44*{c}{r_deeming}*Ref_Data!B45"
            )
        else:
            ws.cell(row=row, column=i+2).value = 0
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # ════════════════════════════════════════════════════════════
    # SECTION 6: STAMP DUTY (one-off in Year 1)
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "6. STAMP DUTY (Year 1 Only)")

    r_stamp = row
    label_row(ws, row, "Stamp Duty Paid")
    for i in range(num_years):
        if i == 0:
            ws.cell(row=row, column=i+2).value = (
                f'=IF(Dashboard!C12="QLD",21850,'
                f'IF(Dashboard!C12="NSW",30412,'
                f'IF(Dashboard!C12="VIC",43070,'
                f'IF(Dashboard!C12="ACT",22158,0))))'
            )
        else:
            ws.cell(row=row, column=i+2).value = 0
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # ════════════════════════════════════════════════════════════
    # SECTION 7: NET DISPOSABLE INCOME & WEALTH ACCUMULATION
    # ════════════════════════════════════════════════════════════
    row = section_header(ws, row, "7. NET DISPOSABLE INCOME & WEALTH")

    # Row: Packaging Cashflow Benefit (returned to employee)
    r_pkg_benefit = row
    label_row(ws, row, "Packaging Cashflow Benefit")
    for i in range(num_years):
        c = ycol(i)
        # The benefit is the packaging amount + tax saved on it
        ws.cell(row=row, column=i+2).value = f"={c}{r_pkg_total}"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Net Disposable Income (Optimised)
    r_ndi_opt = row
    label_row(ws, row, "Net Disposable Income (Optimised)")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = (
            f"={c}{r_net_income}+{c}{r_pkg_benefit}+{c}{r_net_rent}"
            f"+{c}{r_stc_rebate}-{c}{r_stamp}"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
        apply_style(ws, row, i+2, font=Font(bold=True, size=11, color="006600"))
    row += 1

    # Row: Status Quo NDI (no packaging, no EV, no property)
    r_ndi_sq = row
    label_row(ws, row, "Net Disposable Income (Status Quo)")
    for i in range(num_years):
        c = ycol(i)
        sal = f"{c}{r_salary}"
        # Tax on full salary (no deductions)
        formula = (
            f"={sal}-"
            f"IF({sal}<=18200,0,"
            f"IF({sal}<=45000,({sal}-18200)*0.16,"
            f"IF({sal}<=135000,4288+({sal}-45000)*0.30,"
            f"IF({sal}<=190000,31288+({sal}-135000)*0.37,"
            f"51638+({sal}-190000)*0.45))))"
            f"-IF({sal}>31279,{sal}*0.02,0)"
        )
        ws.cell(row=row, column=i+2).value = formula
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: "The Gap" (difference)
    r_gap = row
    label_row(ws, row, '"The Gap" (Optimised - Status Quo)')
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = f"={c}{r_ndi_opt}-{c}{r_ndi_sq}"
        apply_style(ws, row, i+2, number_format=dollar_fmt)
        apply_style(ws, row, i+2, font=Font(bold=True, size=12, color=TEAL))
    row += 1

    # Row: Cash / Offset Balance (cumulative surplus)
    r_cash = row
    label_row(ws, row, "Cash / Offset Balance")
    for i in range(num_years):
        c = ycol(i)
        if i == 0:
            ws.cell(row=row, column=i+2).value = f"=MAX(0,{c}{r_gap})"
        else:
            prev = ycol(i - 1)
            ws.cell(row=row, column=i+2).value = (
                f"={prev}{row}*(1+Ref_Data!B58)+{c}{r_gap}"
            )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Super Balance (accumulating)
    r_super_bal = row
    label_row(ws, row, "Super Balance")
    for i in range(num_years):
        c = ycol(i)
        if i == 0:
            ws.cell(row=row, column=i+2).value = f"={c}{r_super}"
        else:
            prev = ycol(i - 1)
            ws.cell(row=row, column=i+2).value = (
                f"={prev}{row}*(1+Ref_Data!B57)+{c}{r_super}"
            )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
    row += 1

    # Row: Total Net Wealth
    r_total_wealth = row
    label_row(ws, row, "TOTAL NET WEALTH")
    for i in range(num_years):
        c = ycol(i)
        ws.cell(row=row, column=i+2).value = (
            f"={c}{r_prop_equity}+{c}{r_cash}+{c}{r_super_bal}"
        )
        apply_style(ws, row, i+2, number_format=dollar_fmt)
        apply_style(ws, row, i+2, font=Font(bold=True, size=12, color=NAVY))
    row += 1

    # Column widths
    ws.column_dimensions['A'].width = 36
    for i in range(num_years):
        ws.column_dimensions[get_column_letter(i + 2)].width = 16

    # Store key row references for Dashboard charts (in a comment-like cell)
    # We'll use named cells approach - store row numbers
    ws.cell(row=row + 2, column=1, value="KEY ROW REFERENCES (for Dashboard)")
    apply_style(ws, row + 2, 1, font=Font(italic=True, color="999999"))
    ref_rows = {
        "r_salary": r_salary,
        "r_total_tax": r_total_tax,
        "r_net_income": r_net_income,
        "r_prop_equity": r_prop_equity,
        "r_cash": r_cash,
        "r_super_bal": r_super_bal,
        "r_total_wealth": r_total_wealth,
        "r_gap": r_gap,
        "r_ndi_opt": r_ndi_opt,
        "r_ndi_sq": r_ndi_sq,
    }
    for idx, (key, val) in enumerate(ref_rows.items()):
        ws.cell(row=row + 3 + idx, column=1, value=key)
        ws.cell(row=row + 3 + idx, column=2, value=val)

    return ws, ref_rows


# ──────────────────────────────────────────────────────────────
# Sheet 1: Dashboard
# ──────────────────────────────────────────────────────────────
def build_dashboard(wb, ref_rows):
    ws = wb.create_sheet("Dashboard")

    # ── TITLE BANNER ──
    ws.merge_cells('A1:J1')
    ws.cell(row=1, column=1, value="PBI WEALTH & LIFESTYLE OPTIMISER v1.0")
    apply_style(ws, 1, 1, font=Font(name="Calibri", bold=True, size=18, color=WHITE),
                 fill=navy_fill, alignment=Alignment(horizontal='center', vertical='center'))
    ws.row_dimensions[1].height = 40
    for c in range(1, 11):
        apply_style(ws, 1, c, fill=navy_fill)

    ws.merge_cells('A2:J2')
    ws.cell(row=2, column=1, value="Australian PBI Employee Financial Modelling Tool  |  10-Year Horizon (FY2026-FY2035)")
    apply_style(ws, 2, 1, font=Font(name="Calibri", size=10, italic=True, color=WHITE),
                 fill=teal_fill, alignment=Alignment(horizontal='center'))
    for c in range(1, 11):
        apply_style(ws, 2, c, fill=teal_fill)

    # ── INPUT SECTION (Left: Columns A-D) ──
    ws.cell(row=3, column=1, value="USER INPUTS")
    apply_style(ws, 3, 1, font=section_font)
    ws.merge_cells('A3:D3')
    style_range(ws, 3, 3, 1, 4, fill=gold_fill)

    inputs = [
        (4, "Salary Base ($)", 171000, dollar_fmt),
        (6, "PBI Packaging?", "Max Caps", None),
        (8, "Mortgage Packaging Mode", "Fork A: Direct to Loan", None),
        (10, "Property Purchase Price ($)", 800000, dollar_fmt),
        (12, "Property State", "QLD", None),
        (14, "EV Fleet Config", "0 EVs", None),
        (16, "Battery Install Date", date(2026, 3, 1), 'YYYY-MM-DD'),
        (18, "Interest Rate (Investment)", 0.07, pct_fmt),
        (20, "Battery Size (kWh)", 50, '#,##0'),
    ]

    for row_num, label, default, fmt in inputs:
        ws.cell(row=row_num, column=1, value=label)
        apply_style(ws, row_num, 1, font=input_font,
                     alignment=Alignment(horizontal='right', vertical='center'))
        ws.merge_cells(f'A{row_num}:B{row_num}')
        ws.cell(row=row_num, column=3, value=default)
        apply_style(ws, row_num, 3, font=value_font, fill=light_fill, border=thin_border)
        if fmt:
            apply_style(ws, row_num, 3, number_format=fmt)

    # Data Validations
    dv_pbi = DataValidation(type="list", formula1='"Max Caps,None"', allow_blank=False)
    dv_pbi.error = "Please select Max Caps or None"
    dv_pbi.errorTitle = "Invalid Input"
    ws.add_data_validation(dv_pbi)
    dv_pbi.add(ws['C6'])

    dv_mort = DataValidation(type="list",
                              formula1='"Fork A: Direct to Loan,Fork B: General Expenses"',
                              allow_blank=False)
    ws.add_data_validation(dv_mort)
    dv_mort.add(ws['C8'])

    dv_state = DataValidation(type="list", formula1='"QLD,NSW,VIC,ACT"', allow_blank=False)
    ws.add_data_validation(dv_state)
    dv_state.add(ws['C12'])

    dv_ev = DataValidation(type="list",
                            formula1='"0 EVs,1 EV (Atto3),2 EVs (Atto3 + Seal)"',
                            allow_blank=False)
    ws.add_data_validation(dv_ev)
    dv_ev.add(ws['C14'])

    # ── SCENARIO MANAGER ──
    ws.cell(row=22, column=1, value="SCENARIO MANAGER")
    apply_style(ws, 22, 1, font=section_font)
    ws.merge_cells('A22:D22')
    style_range(ws, 22, 22, 1, 4, fill=gold_fill)
    ws.cell(row=23, column=1, value="Current Scenario:")
    ws.cell(row=23, column=3, value="Optimised")
    dv_scenario = DataValidation(type="list", formula1='"Baseline,Optimised"',
                                  allow_blank=False)
    ws.add_data_validation(dv_scenario)
    dv_scenario.add(ws['C23'])
    apply_style(ws, 23, 3, font=value_font, fill=light_fill, border=thin_border)

    ws.cell(row=24, column=1, value="Note:")
    ws.cell(row=24, column=2, value="Toggle inputs above to compare scenarios")
    apply_style(ws, 24, 2, font=Font(italic=True, size=9, color="666666"))

    # ── OUTPUT SECTION (Right: Columns F-J) ──
    ws.cell(row=3, column=6, value="HEADLINE METRICS")
    apply_style(ws, 3, 6, font=section_font)
    ws.merge_cells('F3:J3')
    style_range(ws, 3, 3, 6, 10, fill=gold_fill)

    rr = ref_rows

    # Year 1 Net Disposable Income (Optimised)
    ws.cell(row=4, column=6, value="Year 1 Net Disposable Income (Optimised)")
    apply_style(ws, 4, 6, font=Font(size=10))
    ws.merge_cells('F4:H4')
    ws.cell(row=4, column=9, value=f"=Calc_Engine!B{rr['r_ndi_opt']}")
    apply_style(ws, 4, 9, font=Font(bold=True, size=14, color="006600"),
                 number_format=dollar_fmt)
    ws.merge_cells('I4:J4')

    # Year 1 Status Quo NDI
    ws.cell(row=5, column=6, value="Year 1 Net Disposable Income (Status Quo)")
    apply_style(ws, 5, 6, font=Font(size=10))
    ws.merge_cells('F5:H5')
    ws.cell(row=5, column=9, value=f"=Calc_Engine!B{rr['r_ndi_sq']}")
    apply_style(ws, 5, 9, font=Font(bold=True, size=14, color="CC0000"),
                 number_format=dollar_fmt)
    ws.merge_cells('I5:J5')

    # "The Gap" Year 1
    ws.cell(row=7, column=6, value='"THE GAP" (Year 1 Cashflow Advantage)')
    apply_style(ws, 7, 6, font=Font(bold=True, size=11, color=TEAL))
    ws.merge_cells('F7:H7')
    ws.cell(row=7, column=9, value=f"=Calc_Engine!B{rr['r_gap']}")
    apply_style(ws, 7, 9, font=Font(bold=True, size=18, color=TEAL),
                 number_format=dollar_fmt)
    ws.merge_cells('I7:J7')
    style_range(ws, 7, 7, 6, 10, fill=green_fill, border=thin_border)

    # 10-Year Net Wealth
    ws.cell(row=9, column=6, value="10-Year Projected Net Wealth")
    apply_style(ws, 9, 6, font=Font(bold=True, size=11, color=NAVY))
    ws.merge_cells('F9:H9')
    ws.cell(row=9, column=9, value=f"=Calc_Engine!K{rr['r_total_wealth']}")
    apply_style(ws, 9, 9, font=Font(bold=True, size=18, color=NAVY),
                 number_format=dollar_fmt)
    ws.merge_cells('I9:J9')
    style_range(ws, 9, 9, 6, 10, fill=light_fill, border=thin_border)

    # Year 1 Total Tax
    ws.cell(row=11, column=6, value="Year 1 Total Tax Paid")
    apply_style(ws, 11, 6, font=Font(size=10))
    ws.merge_cells('F11:H11')
    ws.cell(row=11, column=9, value=f"=Calc_Engine!B{rr['r_total_tax']}")
    apply_style(ws, 11, 9, font=Font(bold=True, size=14, color="CC0000"),
                 number_format=dollar_fmt)
    ws.merge_cells('I11:J11')

    # Year 1 Salary
    ws.cell(row=12, column=6, value="Year 1 Gross Salary")
    apply_style(ws, 12, 6, font=Font(size=10))
    ws.merge_cells('F12:H12')
    ws.cell(row=12, column=9, value=f"=Calc_Engine!B{rr['r_salary']}")
    apply_style(ws, 12, 9, font=Font(bold=True, size=14),
                 number_format=dollar_fmt)
    ws.merge_cells('I12:J12')

    # ── WEALTH BREAKDOWN (Year 10) ──
    ws.cell(row=14, column=6, value="WEALTH BREAKDOWN (Year 10)")
    apply_style(ws, 14, 6, font=section_font)
    ws.merge_cells('F14:J14')
    style_range(ws, 14, 14, 6, 10, fill=gold_fill)

    ws.cell(row=15, column=6, value="Property Equity")
    ws.cell(row=15, column=9, value=f"=Calc_Engine!K{rr['r_prop_equity']}")
    apply_style(ws, 15, 9, number_format=dollar_fmt, font=Font(bold=True))
    ws.merge_cells('F15:H15')

    ws.cell(row=16, column=6, value="Cash / Offset Balance")
    ws.cell(row=16, column=9, value=f"=Calc_Engine!K{rr['r_cash']}")
    apply_style(ws, 16, 9, number_format=dollar_fmt, font=Font(bold=True))
    ws.merge_cells('F16:H16')

    ws.cell(row=17, column=6, value="Super Balance")
    ws.cell(row=17, column=9, value=f"=Calc_Engine!K{rr['r_super_bal']}")
    apply_style(ws, 17, 9, number_format=dollar_fmt, font=Font(bold=True))
    ws.merge_cells('F17:H17')

    # ════════════════════════════════════════════════════════════
    # CHARTS
    # ════════════════════════════════════════════════════════════

    # ── Chart 1: Wealth Stack (Stacked Area) ──
    chart1 = AreaChart()
    chart1.grouping = "stacked"
    chart1.title = "10-Year Wealth Stack"
    chart1.style = 10
    chart1.y_axis.title = "Value ($)"
    chart1.x_axis.title = "Financial Year"
    chart1.width = 22
    chart1.height = 13

    # Categories (year headers from Calc_Engine row 2)
    cats = Reference(wb["Calc_Engine"], min_col=2, max_col=11, min_row=2)

    # Property Equity series
    s1 = Reference(wb["Calc_Engine"], min_col=2, max_col=11,
                    min_row=rr['r_prop_equity'])
    chart1.add_data(s1, from_rows=True, titles_from_data=False)
    chart1.series[0].title = openpyxl.chart.series.SeriesLabel(v="Property Equity")

    # Cash/Offset series
    s2 = Reference(wb["Calc_Engine"], min_col=2, max_col=11,
                    min_row=rr['r_cash'])
    chart1.add_data(s2, from_rows=True, titles_from_data=False)
    chart1.series[1].title = openpyxl.chart.series.SeriesLabel(v="Cash / Offset")

    # Super Balance series
    s3 = Reference(wb["Calc_Engine"], min_col=2, max_col=11,
                    min_row=rr['r_super_bal'])
    chart1.add_data(s3, from_rows=True, titles_from_data=False)
    chart1.series[2].title = openpyxl.chart.series.SeriesLabel(v="Super Balance")

    chart1.set_categories(cats)
    ws.add_chart(chart1, "A26")

    # ── Chart 2: "The Gap" Bar Chart ──
    chart2 = BarChart()
    chart2.type = "col"
    chart2.title = '"The Gap" - Annual Cashflow Advantage'
    chart2.style = 10
    chart2.y_axis.title = "$ Advantage"
    chart2.x_axis.title = "Financial Year"
    chart2.width = 22
    chart2.height = 13

    gap_data = Reference(wb["Calc_Engine"], min_col=2, max_col=11,
                          min_row=rr['r_gap'])
    chart2.add_data(gap_data, from_rows=True, titles_from_data=False)
    chart2.series[0].title = openpyxl.chart.series.SeriesLabel(v="The Gap ($)")
    chart2.set_categories(cats)
    # Colour the bars teal
    chart2.series[0].graphicalProperties.solidFill = TEAL
    ws.add_chart(chart2, "A42")

    # ── Chart 3: Tax Leakage Pie Chart ──
    # We'll create a small helper data area for the pie chart
    ws.cell(row=58, column=6, value="Tax Paid (Yr 1)")
    ws.cell(row=58, column=7).value = f"=Calc_Engine!B{rr['r_total_tax']}"
    ws.cell(row=59, column=6, value="Wealth Retained (Yr 1)")
    ws.cell(row=59, column=7).value = f"=Calc_Engine!B{rr['r_net_income']}"

    chart3 = PieChart()
    chart3.title = "Year 1 Tax Leakage"
    chart3.style = 10
    chart3.width = 14
    chart3.height = 12

    labels = Reference(ws, min_col=6, min_row=58, max_row=59)
    pie_data = Reference(ws, min_col=7, min_row=58, max_row=59)
    chart3.add_data(pie_data, titles_from_data=False)
    chart3.set_categories(labels)

    # Colour slices
    slice_tax = DataPoint(idx=0)
    slice_tax.graphicalProperties.solidFill = "CC0000"
    chart3.series[0].data_points.append(slice_tax)
    slice_retain = DataPoint(idx=1)
    slice_retain.graphicalProperties.solidFill = "006600"
    chart3.series[0].data_points.append(slice_retain)

    chart3.dataLabels = DataLabelList()
    chart3.dataLabels.showPercent = True
    chart3.dataLabels.showVal = True
    chart3.dataLabels.numFmt = '$#,##0'

    ws.add_chart(chart3, "F26")

    # ── Column widths ──
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 26
    ws.column_dimensions['D'].width = 4
    ws.column_dimensions['E'].width = 2
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 14
    ws.column_dimensions['I'].width = 16
    ws.column_dimensions['J'].width = 14

    # Separator column
    ws.cell(row=3, column=5, value="")
    for r in range(1, 25):
        apply_style(ws, r, 5, fill=PatternFill(start_color="E0E0E0",
                     end_color="E0E0E0", fill_type="solid"))

    return ws


# ──────────────────────────────────────────────────────────────
# MAIN: Assemble Workbook
# ──────────────────────────────────────────────────────────────
def main():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Build sheets in dependency order
    build_assumptions_csv(wb)
    build_ref_data(wb)
    ws_calc, ref_rows = build_calc_engine(wb)
    build_dashboard(wb, ref_rows)

    # Reorder sheets: Dashboard first
    sheet_order = ["Dashboard", "Calc_Engine", "Ref_Data", "Assumptions_CSV"]
    for idx, name in enumerate(sheet_order):
        wb.move_sheet(name, offset=idx - wb.sheetnames.index(name))

    # Set Dashboard as active
    wb.active = wb.sheetnames.index("Dashboard")

    output_path = "/home/user/ClaudeWork/PBI_Wealth_Optimiser_v1.0.xlsx"
    wb.save(output_path)
    print(f"Workbook saved to: {output_path}")
    print(f"Sheets: {wb.sheetnames}")


if __name__ == "__main__":
    main()
