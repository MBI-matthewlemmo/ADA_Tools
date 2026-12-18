"""
ADA RAMP DESIGN WORKBOOK GENERATOR
Run once to create the Excel workbook. No user input needed during execution.
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

# Create workbook
wb = openpyxl.Workbook()
wb.remove(wb.active)

# ============================================================================
# SHEET 1: COVER & INSTRUCTIONS
# ============================================================================
ws1 = wb.create_sheet("START HERE", 0)
ws1.column_dimensions['A'].width = 50
ws1.column_dimensions['B'].width = 40

# Styling
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=14)
input_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                top=Side(style='thin'), bottom=Side(style='thin'))

# Title
ws1['A1'] = "ADA RAMP DESIGN WORKBOOK"
ws1['A1'].font = header_font
ws1['A1'].fill = header_fill
ws1.merge_cells('A1:B1')
ws1.row_dimensions[1].height = 25

# Instructions
row = 3
ws1[f'A{row}'] = "INSTRUCTIONS"
ws1[f'A{row}'].font = Font(bold=True, size=12)

instructions = [
    "1. Go to SITE CONDITIONS sheet",
    "2. Enter your measured field data (yellow cells)",
    "3. Go to DESIGN OPTIONS sheet",
    "4. All calculations auto-populate",
    "5. Review COMPLIANCE CHECKLIST",
    "6. Review COSTS sheet",
    "7. Print or export as needed",
]

for instruction in instructions:
    row += 1
    ws1[f'A{row}'] = instruction

row += 3
ws1[f'A{row}'] = "PROJECT INFORMATION (Enter Below)"
ws1[f'A{row}'].font = Font(bold=True, size=11)

project_info = [
    "Project Name:",
    "Location:",
    "Engineer Name:",
    "Date Prepared:",
]

for info_label in project_info:
    row += 1
    ws1[f'A{row}'] = info_label
    ws1[f'A{row}'].font = Font(bold=True)
    ws1[f'B{row}'].fill = input_fill
    ws1[f'B{row}'].border = border

# ============================================================================
# SHEET 2: SITE CONDITIONS
# ============================================================================
ws2 = wb.create_sheet("SITE CONDITIONS", 1)
ws2.column_dimensions['A'].width = 40
ws2.column_dimensions['B'].width = 20
ws2.column_dimensions['C'].width = 50

# Header
ws2['A1'] = "SITE CONDITIONS ANALYSIS"
ws2['A1'].font = header_font
ws2['A1'].fill = header_fill
ws2.merge_cells('A1:C1')
ws2.row_dimensions[1].height = 25

# Section header
row = 3
ws2[f'A{row}'] = "MEASURED PARAMETERS"
ws2[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
ws2[f'A{row}'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
ws2.merge_cells(f'A{row}:C{row}')

# Parameters table
params = [
    ("Curb Height (inches)", "", "Typical 6-8\""),
    ("Sidewalk Slope (%)", "", "Longitudinal"),
    ("Existing Grade (%)", "", "Adjacent street"),
    ("Available Ramp Space (feet)", "", "Horizontal"),
    ("Sidewalk Width (feet)", "", "Clear width"),
    ("Physical Constraints? (Yes/No)", "", "If yes, describe below"),
    ("Constraint Description", "", ""),
    ("Midblock Crossing? (Yes/No)", "", "Not at intersection"),
    ("Yield/Stop Control? (Yes/No)", "", "Vehicle requirement"),
    ("Climate Region", "", "Freeze-Thaw/Hot-Arid/Wet-Humid/Coastal/Mild"),
]

row = 4
for param, _, note in params:
    ws2[f'A{row}'] = param
    ws2[f'A{row}'].font = Font(bold=True)
    ws2[f'B{row}'].fill = input_fill
    ws2[f'B{row}'].border = border
    ws2[f'C{row}'] = note
    ws2[f'C{row}'].font = Font(italic=True, size=9)
    row += 1

# ============================================================================
# SHEET 3: DESIGN OPTIONS
# ============================================================================
ws3 = wb.create_sheet("DESIGN OPTIONS", 2)
ws3.column_dimensions['A'].width = 35
ws3.column_dimensions['B'].width = 20
ws3.column_dimensions['C'].width = 50

# Header
ws3['A1'] = "RAMP DESIGN CALCULATIONS"
ws3['A1'].font = header_font
ws3['A1'].fill = header_fill
ws3.merge_cells('A1:C1')
ws3.row_dimensions[1].height = 25

# Input section
row = 3
ws3[f'A{row}'] = "SELECT YOUR DESIGN SLOPE"
ws3[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
ws3[f'A{row}'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

row = 4
ws3[f'A{row}'] = "Design Slope Selection (%):"
ws3[f'A{row}'].font = Font(bold=True)
ws3[f'B{row}'].fill = input_fill
ws3[f'B{row}'].border = border
slope_row = row

# Ramp type selection
row = 6
ws3[f'A{row}'] = "Select Ramp Type:"
ws3[f'A{row}'].font = Font(bold=True)

ramp_dv = DataValidation(type="list", formula1='"Type 1: Perpendicular,Type 4: Parallel,Type 6: Intermediate Landing,Blended Transition"', allow_blank=False)
ramp_dv.showDropDown = True
ws3.add_data_validation(ramp_dv)
ramp_dv.add(f'B{row}')
ws3[f'B{row}'].fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
ws3[f'B{row}'].border = border

# Auto-calculated section
row = 9
ws3[f'A{row}'] = "AUTO-CALCULATED VALUES"
ws3[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
ws3[f'A{row}'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

calc_params = [
    ("Ramp Length (feet):", f"=IF('SITE CONDITIONS'!B4>0,('SITE CONDITIONS'!B4/12)/(B{slope_row}/100),0)"),
    ("Slope Ratio:", '=IF(B{slope_row}>0,"1:"&TEXT(100/B{slope_row},"0.0"),"Level")'),
    ("Feasibility:", f'=IF(B{slope_row}>=5,IF(B{slope_row}<=8.33,"FEASIBLE","EXCEEDS MAX"),"BELOW MIN")'),
    ("Landing Width (feet):", "4.0"),
    ("Landing Length (feet):", "4.0"),
    ("Cross Slope (%):", "2.0"),
    ("DWS Area (sq ft):", "8.0"),
]

row = 10
for label, value in calc_params:
    ws3[f'A{row}'] = label
    ws3[f'A{row}'].font = Font(bold=True)
    ws3[f'B{row}'] = value
    ws3[f'B{row}'].fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    ws3[f'B{row}'].border = border
    ws3[f'B{row}'].number_format = '0.00'
    row += 1

# ============================================================================
# SHEET 4: COMPLIANCE CHECKLIST
# ============================================================================
ws4 = wb.create_sheet("COMPLIANCE CHECKLIST", 3)
ws4.column_dimensions['A'].width = 70

ws4['A1'] = "ADA COMPLIANCE VERIFICATION"
ws4['A1'].font = header_font
ws4['A1'].fill = header_fill
ws4.merge_cells('A1:B1')

compliance_items = [
    "RUNNING SLOPE",
    "☐ Slope is between 5.0% and 8.33%",
    "☐ Slopes marked are MAXIMUM - used flattest practical slope",
    "☐ Ramp length does not exceed 15 feet",
    "",
    "LANDINGS",
    "☐ Landing minimum width: 4 feet",
    "☐ Landing minimum length: 4 feet (5 feet if constrained)",
    "☐ Landing slope: Maximum 2% (must be level)",
    "☐ Clear space 4'×4' beyond grade break",
    "",
    "CROSS SLOPE",
    "☐ Standard intersections: Maximum 2%",
    "☐ Midblock crossings: Can equal street grade",
    "☐ No yield/stop control: Maximum 5%",
    "",
    "FLARES (if perpendicular ramp)",
    "☐ Flare slopes: Maximum 10%",
    "☐ Flares extend to points where pedestrians cross",
    "",
    "DETECTABLE WARNING SURFACES (DWS)",
    "☐ DWS required at all curb ramps",
    "☐ Truncated dome pattern only",
    "☐ Dome diameter: 23-36mm (0.9-1.4 inches)",
    "☐ Dome height: 5mm (0.2 inches)",
    "☐ Dome spacing: 41-61mm center-to-center",
    "☐ Minimum depth: 24 inches in direction of travel",
    "☐ Width: Full ramp width (excluding flares)",
    "☐ Contrast: Light-on-dark or dark-on-light",
    "",
    "GENERAL",
    "☐ Grade breaks are flush (≤ 6mm discontinuity ideal)",
    "☐ Vertical discontinuities ≤ 13mm if beveled",
    "☐ Surface is firm, stable, slip-resistant",
    "☐ No trip hazards",
    "☐ Expansion joints sealed",
]

row = 3
for item in compliance_items:
    ws4[f'A{row}'] = item
    if item.startswith("☐"):
        ws4[f'A{row}'].fill = input_fill
    elif item.isupper() and item != "":
        ws4[f'A{row}'].font = Font(bold=True, color="FFFFFF")
        ws4[f'A{row}'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    row += 1

# ============================================================================
# SHEET 5: COSTS
# ============================================================================
ws5 = wb.create_sheet("COSTS", 4)
ws5.column_dimensions['A'].width = 40
ws5.column_dimensions['B'].width = 20
ws5.column_dimensions['C'].width = 50

ws5['A1'] = "COST ESTIMATION"
ws5['A1'].font = header_font
ws5['A1'].fill = header_fill
ws5.merge_cells('A1:C1')

row = 3
ws5[f'A{row}'] = "COST BREAKDOWN"
ws5[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
ws5[f'A{row}'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

cost_items = [
    ("Ramp Construction (concrete):", "[Calculate: ramp length × $300/ft]"),
    ("Detectable Warning Surfaces:", "[Calculate: 8 sq ft × $150/sq ft = $1,200]"),
    ("Site Preparation/Grading:", "[15% of ramp construction]"),
    ("Utilities/Drainage Work:", "[If needed - estimate per site]"),
    ("Contingency (20%):", "[Subtotal × 0.20]"),
    ("", ""),
    ("TOTAL ESTIMATED COST:", "[Sum of above]"),
]

row = 4
for label, value in cost_items:
    ws5[f'A{row}'] = label
    if label:
        ws5[f'A{row}'].font = Font(bold=True)
    if "TOTAL" in label:
        ws5[f'B{row}'].font = Font(bold=True, size=12)
        ws5[f'B{row}'].fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    else:
        ws5[f'B{row}'].fill = input_fill
    ws5[f'B{row}'].border = border
    ws5[f'B{row}'].value = value
    row += 1

row += 2
ws5[f'A{row}'] = "DWS MATERIAL OPTIONS"
ws5[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
ws5[f'A{row}'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

materials = [
    ("Concrete Pavers", "$48-80 per 8 sq ft", "15-20 year lifespan"),
    ("Brick Pavers", "$128 per 8 sq ft", "20-25 year lifespan"),
    ("Polymer/Composite", "$120-200 per 8 sq ft", "25-30 year lifespan"),
    ("Stainless Steel", "$240+ per 8 sq ft", "35+ year lifespan"),
]

row = 4
headers = ["Material", "Cost", "Durability"]
for col, header in enumerate(headers, 1):
    ws5.cell(row=row, column=col).value = header
    ws5.cell(row=row, column=col).font = Font(bold=True, color="FFFFFF")
    ws5.cell(row=row, column=col).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")

row += 1
for material, cost, durability in materials:
    ws5[f'A{row}'] = material
    ws5[f'B{row}'] = cost
    ws5[f'C{row}'] = durability
    row += 1

# Save workbook
filename = "ADA_Ramp_Design_Workbook.xlsx"
wb.save(filename)

print(f"\n{'='*70}")
print(f"✓ Excel workbook created: {filename}")
print(f"{'='*70}")
print("\nWorkbook contains 5 sheets:")
print("  1. START HERE - Instructions & project info")
print("  2. SITE CONDITIONS - Enter your field measurements")
print("  3. DESIGN OPTIONS - Auto-calculating design parameters")
print("  4. COMPLIANCE CHECKLIST - ADA verification items")
print("  5. COSTS - Cost estimation with DWS material options")
print("\nOpen the file and start entering data in SITE CONDITIONS sheet.")
print(f"{'='*70}\n")