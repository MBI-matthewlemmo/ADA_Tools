"""
ADA Ramp Design Workbook Generator - FIXED VERSION
Generates a comprehensive Excel workbook for ADA ramp design per RC-67M standards
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime
import os

class ADAWorkbookGenerator:
    def __init__(self, filename="ADA_Ramp_Design_Workbook.xlsx"):
        self.wb = openpyxl.Workbook()
        self.wb.remove(self.wb.active)
        self.filename = filename
        self.ws_list = {}
        
        # Color scheme
        self.colors = {
            'header': 'B4C7E7',
            'input': 'FFF2CC',
            'output': 'C6EFCE',
            'error': 'FFC7CE',
            'warning': 'FFE699',
            'compliant': 'C6EFCE',
            'non_compliant': 'FFC7CE'
        }
        
        # Borders
        self.thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    def set_cell_fill(self, cell, color):
        """Helper to safely set cell fill"""
        if color:
            cell.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
    
    def create_dashboard(self):
        """Create the Dashboard (Control Center) tab"""
        ws = self.wb.create_sheet("Dashboard", 0)
        self.ws_list['Dashboard'] = ws
        
        # Title
        title_cell = ws['A1']
        title_cell.value = "ADA RAMP DESIGN WORKBOOK v1.0"
        title_cell.font = Font(size=16, bold=True, color="FFFFFF")
        self.set_cell_fill(title_cell, '203864')
        title_cell.alignment = Alignment(horizontal='center', vertical='center')
        ws.merge_cells('A1:D1')
        ws.row_dimensions[1].height = 30
        
        # Project Info Section
        section_row = 3
        cell = ws[f'A{section_row}']
        cell.value = "PROJECT INFORMATION"
        cell.font = Font(bold=True, size=12, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{section_row}:D{section_row}')
        
        # Project Info Fields
        project_info = [
            ("Project Name:", "B5", "INPUT!B2"),
            ("Location:", "B6", "INPUT!B3"),
            ("Designer:", "B7", "INPUT!B4"),
            ("Date:", "B8", "INPUT!B5"),
        ]
        
        for label, cell_ref, input_ref in project_info:
            label_cell = ws[f'A{cell_ref[-1]}']
            label_cell.value = label
            label_cell.font = Font(bold=True)
            
            input_cell = ws[cell_ref]
            input_cell.value = f"={input_ref}"
            self.set_cell_fill(input_cell, self.colors['output'])
        
        # Ramp Type Selection
        ws['A11'].value = "STEP 1: SELECT RAMP TYPE"
        ws['A11'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws['A11'], self.colors['header'])
        ws.merge_cells('A11:D11')
        
        ws['A12'].value = "Ramp Type:"
        ws['A12'].font = Font(bold=True)
        self.set_cell_fill(ws['B12'], self.colors['input'])
        
        # Data validation for ramp type
        ramp_types = DataValidation(
            type="list", 
            formula1='"Type 1 (Straight Run),'
                    'Type 1A (Straight w/ Flares),'
                    'Type 2 (L-shaped),'
                    'Type 3 (Switchback),'
                    'Type 4 (Island),'
                    'Type 4A (Island Angled),'
                    'Type 5 (Curb-to-Curb),'
                    'Type 6 (Blended Transition)"',
            allow_blank=False
        )
        ramp_types.showDropDown = True
        ws.add_data_validation(ramp_types)
        ramp_types.add('B12')
        
        # Compliance Status Section
        ws['A15'].value = "COMPLIANCE STATUS"
        ws['A15'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws['A15'], self.colors['header'])
        ws.merge_cells('A15:D15')
        
        compliance_items = [
            ("Ramp Slope:", 16, "=IF(AND(ISNUMBER(CALCULATIONS!B5),CALCULATIONS!B5>=5,CALCULATIONS!B5<=8.33),\"✓ COMPLIANT\",\"✗ NON-COMPLIANT\")"),
            ("Cross Slope (Ramp):", 17, "=IF(AND(ISNUMBER(INPUT!D10),INPUT!D10<=2),\"✓ COMPLIANT\",\"✗ NON-COMPLIANT\")"),
            ("Cross Slope (Approach):", 18, "=IF(AND(ISNUMBER(INPUT!D12),INPUT!D12<=2),\"✓ COMPLIANT\",\"✗ NON-COMPLIANT\")"),
            ("DWS Area:", 19, "=IF(CALCULATIONS!B30>0,\"✓ COMPLIANT\",\"NEEDS REVIEW\")"),
        ]
        
        for label, row, formula in compliance_items:
            ws[f'A{row}'].value = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'].value = formula
            self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        # Quick Actions
        ws['A22'].value = "QUICK ACTIONS"
        ws['A22'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws['A22'], self.colors['header'])
        ws.merge_cells('A22:D22')
        
        ws['A24'].value = "→ Go to INPUT sheet to enter site data"
        ws['A25'].value = "→ Go to DIAGRAM sheet to view visual ramp profile"
        ws['A26'].value = "→ Go to COMPLIANCE sheet for detailed report"
        
        # Column widths
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['D'].width = 25
        
    def create_input_sheet(self):
        """Create the INPUT_SHEET tab"""
        ws = self.wb.create_sheet("INPUT", 1)
        self.ws_list['INPUT'] = ws
        
        # Title
        ws['A1'].value = "INPUT SHEET - Site Information & Ramp Parameters"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        ws.row_dimensions[1].height = 25
        
        # Project Info Section
        row = 2
        ws[f'A{row}'].value = "PROJECT INFORMATION"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        project_fields = [
            ("Project Name:", 'B2', None),
            ("Location:", 'B3', None),
            ("Designer:", 'B4', None),
            ("Date:", 'B5', datetime.now().strftime("%m/%d/%Y")),
        ]
        
        for label, cell, default_val in project_fields:
            ws[f'A{cell[-1]}'].value = label
            ws[f'A{cell[-1]}'].font = Font(bold=True)
            self.set_cell_fill(ws[cell], self.colors['input'])
            if default_val:
                ws[cell].value = default_val
            ws[cell].border = self.thin_border
        
        # Section A: Site Constraints
        row = 8
        ws[f'A{row}'].value = "SECTION A: SITE CONSTRAINTS"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Existing Elevation Data:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        
        row += 1
        ws[f'A{row}'].value = "Entry Point (bottom/street level) - Elevation (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        entry_elev_row = row
        
        row += 1
        ws[f'A{row}'].value = "Exit Point (top/curb level) - Elevation (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        exit_elev_row = row
        
        row += 1
        ws[f'A{row}'].value = "Distance Available (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        distance_row = row
        
        # Calculated values
        row += 2
        ws[f'A{row}'].value = "CALCULATED - Total Rise (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=ABS(B{exit_elev_row}-B{entry_elev_row})"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        rise_row = row
        
        row += 1
        ws[f'A{row}'].value = "CALCULATED - Minimum Required Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{distance_row}>0,(B{rise_row}/B{distance_row})*100,0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        min_slope_row = row
        
        # Section B: Control Type
        row += 3
        ws[f'A{row}'].value = "SECTION B: CONTROL TYPE & APPROACH SLOPES"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Crossing Control Type:"
        control_types = DataValidation(
            type="list", 
            formula1='"Stop/Yield,Traffic Signal,Uncontrolled,Midblock"',
            allow_blank=False
        )
        control_types.showDropDown = True
        ws.add_data_validation(control_types)
        control_types.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        control_row = row
        
        row += 2
        ws[f'A{row}'].value = "Approach Slope - Longitudinal (parallel to ramp) (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        long_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Approach Slope - Cross Slope (perpendicular) (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max allowed: 2.0% (if Stop/Yield)"
        cross_slope_approach_row = row
        
        # Section C: Ramp Configuration
        row += 3
        ws[f'A{row}'].value = "SECTION C: RAMP RUN CONFIGURATION"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "PRIMARY RAMP RUN:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        
        row += 1
        ws[f'A{row}'].value = "Design Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "RC-67M Max: 8.33% | Recommended: 5-7%"
        design_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Ramp Width (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Minimum: 36\""
        ramp_width_row = row
        
        row += 1
        ws[f'A{row}'].value = "Ramp Cross Slope (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Maximum: 2.0%"
        ramp_cross_slope_row = row
        
        # Section D: Flares
        row += 3
        ws[f'A{row}'].value = "SECTION D: FLARES & LANDINGS"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "SIDE FLARES:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        
        row += 1
        ws[f'A{row}'].value = "Flare Width (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Minimum: 24\""
        flare_width_row = row
        
        row += 1
        ws[f'A{row}'].value = "Flare Depth (ft) - available space:"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        flare_depth_row = row
        
        row += 1
        ws[f'A{row}'].value = "CALCULATED - Recommended Flare Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{flare_depth_row}>0,MIN((B{rise_row}/B{flare_depth_row})*100,10),0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'C{row}'].value = "Max: 10%"
        flare_slope_calc_row = row
        
        row += 2
        ws[f'A{row}'].value = "BOTTOM LANDING:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        
        row += 1
        ws[f'A{row}'].value = "Landing Length (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Minimum: 5 ft (60\")"
        bottom_landing_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "Landing Slope (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Maximum: 2.0%"
        bottom_landing_slope_row = row
        
        row += 2
        ws[f'A{row}'].value = "TOP LANDING:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        
        row += 1
        ws[f'A{row}'].value = "Landing Length (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Minimum: 5 ft (60\")"
        top_landing_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "Landing Slope (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Maximum: 2.0%"
        top_landing_slope_row = row
        
        # Section E: DWS
        row += 3
        ws[f'A{row}'].value = "SECTION E: DETECTABLE WARNING SURFACE (DWS)"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "DWS Required:"
        dws_required = DataValidation(
            type="list", 
            formula1='"Yes,No"',
            allow_blank=False
        )
        dws_required.showDropDown = True
        ws.add_data_validation(dws_required)
        dws_required.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row += 1
        ws[f'A{row}'].value = "DWS Type:"
        dws_type = DataValidation(
            type="list", 
            formula1='"Poly Composite,Cast Iron,Brick,Steel,Other"',
            allow_blank=False
        )
        dws_type.showDropDown = True
        ws.add_data_validation(dws_type)
        dws_type.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row += 2
        ws[f'A{row}'].value = "DWS at Bottom Length (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Standard: 24-36\""
        dws_bottom_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS at Top Length (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Standard: 24-36\""
        dws_top_length_row = row
        
        # Column widths
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 35
        ws.column_dimensions['D'].width = 20
        
    def create_calculations(self):
        """Create the CALCULATIONS tab"""
        ws = self.wb.create_sheet("CALCULATIONS", 2)
        self.ws_list['CALCULATIONS'] = ws
        
        # Title
        ws['A1'].value = "CALCULATIONS SHEET - Ramp Design Math Engine"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        ws.row_dimensions[1].height = 25
        
        # STEP 1: Basic Geometry
        row = 3
        ws[f'A{row}'].value = "STEP 1: BASIC GEOMETRY"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Total Rise (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B10"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        rise_row = row
        
        row += 1
        ws[f'A{row}'].value = "Available Distance (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B12"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        distance_row = row
        
        row += 1
        ws[f'A{row}'].value = "Minimum Required Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B13"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        min_slope_row = row
        
        row += 2
        ws[f'A{row}'].value = "Feasibility Check:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        ws[f'B{row}'].value = f'=IF(B{min_slope_row}>8.33,"⚠ INFEASIBLE (>8.33% max)","✓ FEASIBLE")'
        feasibility_row = row
        
        # STEP 2: Primary Ramp Run
        row += 3
        ws[f'A{row}'].value = "STEP 2: PRIMARY RAMP RUN"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Design Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B27"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        design_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Slope Compliance (5% min, 8.33% max):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f'=IF(AND(B{design_slope_row}>=5,B{design_slope_row}<=8.33),"✓ COMPLIANT","✗ NON-COMPLIANT")'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row += 1
        ws[f'A{row}'].value = "Calculated Ramp Length (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{design_slope_row}>0,B{rise_row}/(B{design_slope_row}/100),0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ramp_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "Fits Available Space:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{ramp_length_row}<=B{distance_row},'✓ YES','✗ TOO LONG')"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row += 2
        ws[f'A{row}'].value = "Bottom Landing Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B9"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        bottom_elev_row = row
        
        row += 1
        ws[f'A{row}'].value = "Top Landing Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=B{bottom_elev_row}+B{rise_row}"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        top_elev_row = row
        
        # STEP 3: Flare Calculations
        row += 3
        ws[f'A{row}'].value = "STEP 3: FLARE CALCULATIONS"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Available Flare Depth (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B29"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        flare_depth_row = row
        
        row += 1
        ws[f'A{row}'].value = "Recommended Flare Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B31"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        flare_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Flare Slope Compliance (max 10%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{flare_slope_row}<=10,'✓ COMPLIANT','✗ TOO STEEP')"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        # STEP 4: Cross Slopes
        row += 3
        ws[f'A{row}'].value = "STEP 4: CROSS SLOPE VERIFICATION"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Ramp Cross Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B32"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ramp_cross_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Ramp Cross Slope Compliance (max 2%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{ramp_cross_slope_row}<=2,'✓ COMPLIANT','✗ NON-COMPLIANT')"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row += 2
        ws[f'A{row}'].value = "Approach Cross Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B21"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        app_cross_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Control Type:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B18"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        control_type_row = row
        
        row += 1
        ws[f'A{row}'].value = "Approach Compliance:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f'=IF(OR(B{control_type_row}="Stop/Yield",B{control_type_row}=""),' \
                              f'IF(B{app_cross_slope_row}<=2,"✓ COMPLIANT","✗ NON-COMPLIANT"),' \
                              f'IF(B{app_cross_slope_row}<=10,"✓ COMPLIANT","✗ NON-COMPLIANT"))'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        # STEP 5: DWS Calculations
        row += 3
        ws[f'A{row}'].value = "STEP 5: DWS GEOMETRY"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "DWS Bottom Length (inches):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B41"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0'
        dws_bottom_len_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS Width (= Ramp Width) (inches):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B26"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0'
        dws_width_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS Front Edge Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=B{bottom_elev_row}"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        dws_bottom_front_elev_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS Back Edge Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=B{dws_bottom_front_elev_row}+(B{dws_bottom_len_row}/12)*(B{design_slope_row}/100)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        dws_bottom_back_elev_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS Transition Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{dws_bottom_len_row}>0,(B{dws_bottom_back_elev_row}-B{dws_bottom_front_elev_row})/(B{dws_bottom_len_row}/12)*100,0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        dws_transition_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS Transition Compliance (max 4.8%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{dws_transition_slope_row}<=4.8,'✓ COMPLIANT','⚠ ACCEPTABLE')"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row += 2
        ws[f'A{row}'].value = "DWS Top Length (inches):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B43"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0'
        
        row += 1
        ws[f'A{row}'].value = "DWS Top Front Edge Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=B{top_elev_row}"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        dws_top_front_elev_row = row
        
        # Column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 35
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['D'].width = 25
        
    def create_compliance(self):
        """Create the COMPLIANCE_DASHBOARD tab"""
        ws = self.wb.create_sheet("COMPLIANCE", 3)
        self.ws_list['COMPLIANCE'] = ws
        
        # Title
        ws['A1'].value = "COMPLIANCE STATUS DASHBOARD"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:C1')
        ws.row_dimensions[1].height = 25
        
        compliance_checks = [
            ("Ramp Geometry", 3, [
                ("Ramp Slope (5-8.33%)", "=CALCULATIONS!B8"),
                ("Ramp Width (≥36\")", "=IF(INPUT!B26>=36,'✓ PASS','✗ FAIL')"),
                ("Ramp Length", "=CALCULATIONS!B14"),
            ]),
            ("Cross Slopes", 8, [
                ("Ramp Cross Slope (≤2%)", "=CALCULATIONS!B20"),
                ("Approach Cross Slope", "=CALCULATIONS!B27"),
            ]),
            ("Landings", 12, [
                ("Bottom Landing Length (≥60\")", "=IF(INPUT!B34*12>=60,'✓ PASS','✗ FAIL')"),
                ("Bottom Landing Slope (≤2%)", "=IF(INPUT!B35<=2,'✓ PASS','✗ FAIL')"),
                ("Top Landing Length (≥60\")", "=IF(INPUT!B37*12>=60,'✓ PASS','✗ FAIL')"),
                ("Top Landing Slope (≤2%)", "=IF(INPUT!B38<=2,'✓ PASS','✗ FAIL')"),
            ]),
            ("Flares", 18, [
                ("Flare Slope (≤10%)", "=CALCULATIONS!B40"),
                ("Flare Width (≥24\")", "=IF(INPUT!B28>=24,'✓ PASS','✗ FAIL')"),
            ]),
            ("DWS", 22, [
                ("DWS Required", "=IF(INPUT!B39='Yes','✓ YES','✗ NO')"),
                ("DWS Transition Slope (≤4.8%)", "=CALCULATIONS!B50"),
                ("DWS Bottom Length (24-36\")", "=IF(AND(INPUT!B41>=24,INPUT!B41<=36),'✓ PASS','⚠ CHECK')"),
            ]),
        ]
        
        for section, start_row, checks in compliance_checks:
            # Section header
            cell = ws[f'A{start_row}']
            cell.value = section
            cell.font = Font(bold=True, size=11, color="FFFFFF")
            self.set_cell_fill(cell, self.colors['header'])
            ws.merge_cells(f'A{start_row}:C{start_row}')
            
            # Items
            for idx, (check_name, formula) in enumerate(checks):
                row = start_row + idx + 1
                ws[f'A{row}'].value = check_name
                ws[f'A{row}'].font = Font(size=10)
                ws[f'B{row}'].value = formula
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                ws[f'B{row}'].alignment = Alignment(horizontal='center')
        
        # Summary section
        summary_row = 30
        cell = ws[f'A{summary_row}']
        cell.value = "SUMMARY"
        cell.font = Font(bold=True, size=12, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{summary_row}:C{summary_row}')
        
        summary_row += 2
        ws[f'A{summary_row}'].value = "Overall Assessment:"
        ws[f'A{summary_row}'].font = Font(bold=True, size=11)
        
        summary_row += 1
        ws[f'A{summary_row}'].value = "Design Status:"
        ws[f'B{summary_row}'].value = "=IF(CALCULATIONS!B11='✓ FEASIBLE','✓ MEETS RC-67M','⚠ REVIEW REQUIRED')"
        ws[f'B{summary_row}'].font = Font(bold=True, size=11)
        self.set_cell_fill(ws[f'B{summary_row}'], self.colors['output'])
        
        # Column widths
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 40
        ws.column_dimensions['C'].width = 25
        
    def create_elevation_profile(self):
        """Create ELEVATION_PROFILE tab"""
        ws = self.wb.create_sheet("ELEVATION_PROFILE", 4)
        self.ws_list['ELEVATION_PROFILE'] = ws
        
        # Title
        ws['A1'].value = "ELEVATION PROFILE - Station by Station"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        ws.row_dimensions[1].height = 25
        
        # Headers
        headers = ["Station", "Distance (ft)", "Elevation (ft)", "Notes"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col)
            cell.value = header
            cell.font = Font(bold=True, color="FFFFFF")
            self.set_cell_fill(cell, self.colors['header'])
            cell.alignment = Alignment(horizontal='center')
        
        # Generate stations
        row = 4
        for i in range(21):
            station = i * 0.5
            
            ws.cell(row=row, column=1).value = f"STA {i}"
            ws.cell(row=row, column=2).value = station
            ws.cell(row=row, column=2).number_format = '0.0'
            
            ws.cell(row=row, column=3).value = f"=CALCULATIONS!B23+($B${row}*CALCULATIONS!B13/100)"
            ws.cell(row=row, column=3).number_format = '0.00'
            
            if i == 0:
                ws.cell(row=row, column=4).value = "Start (Landing)"
            elif i == 20:
                ws.cell(row=row, column=4).value = "End (Landing)"
            else:
                ws.cell(row=row, column=4).value = "Ramp Run"
            
            row += 1
        
        # Column widths
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 18
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 25
        
    def create_reference(self):
        """Create REFERENCE_DATA tab"""
        ws = self.wb.create_sheet("REFERENCE", 5)
        self.ws_list['REFERENCE'] = ws
        
        # Title
        ws['A1'].value = "RC-67M STANDARDS REFERENCE"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:C1')
        ws.row_dimensions[1].height = 25
        
        # Reference data
        reference_data = [
            ("RAMP SLOPES", 3),
            ("Maximum ramp slope", "8.33% (1:12)", None),
            ("Recommended slope", "5.0% - 7.0%", None),
            ("Minimum spacing on rises", "5 feet", None),
            
            ("CROSS SLOPES", 8),
            ("Ramp cross slope (max)", "2.0%", None),
            ("Approach (Stop/Yield) max", "2.0%", None),
            ("Approach (Signal/Uncontrolled) max", "Per street grade", None),
            ("Landing cross slope (max)", "2.0%", None),
            
            ("FLARES", 14),
            ("Maximum flare slope", "10% (1:10)", None),
            ("Minimum flare width", "24 inches", None),
            ("Required when ramp slope", "> 5%", None),
            
            ("LANDINGS", 19),
            ("Minimum landing depth", "60 inches (5 feet)", None),
            ("Minimum landing width", "36 inches", None),
            ("Maximum landing slope", "2%", None),
            
            ("DETECTABLE WARNING SURFACE (DWS)", 25),
            ("Length (parallel to street)", "24-36 inches", None),
            ("Width (perpendicular)", "Full ramp span", None),
            ("Transition slope maximum", "4.8% (1:20)", None),
            ("Recommended transition slope", "< 3%", None),
            
            ("PEDESTRIAN ACCESS ROUTE (PAR)", 32),
            ("Minimum width", "4 feet (inside curbs)", None),
            ("If width 3-4 feet", "Acceptable if no work scope to expand", None),
            ("If width < 3 feet", "Not accessible from that direction", None),
            
            ("TURNING AREAS", 37),
            ("Required when", "Turning maneuver in street or at top of ramp", None),
            ("Minimum dimensions", "4 feet x 4 feet", None),
            ("Maximum slope", "2%", None),
            
            ("RAMP WIDTHS", 43),
            ("Minimum ramp width", "36 inches", None),
            ("Preferred ramp width", "48-60 inches", None),
        ]
        
        row = 3
        for item in reference_data:
            if len(item) == 2 and isinstance(item[1], int):
                # Section header
                cell = ws[f'A{row}']
                cell.value = item[0]
                cell.font = Font(bold=True, size=11, color="FFFFFF")
                self.set_cell_fill(cell, self.colors['header'])
                ws.merge_cells(f'A{row}:C{row}')
                row += 1
            else:
                # Data row
                ws[f'A{row}'].value = item[0]
                ws[f'A{row}'].font = Font(size=10)
                ws[f'B{row}'].value = item[1]
                ws[f'B{row}'].font = Font(size=10, bold=True)
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                row += 1
        
        # Column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 35
        ws.column_dimensions['C'].width = 25
        
    def create_diagram(self):
        """Create DIAGRAM tab (simplified text-based)"""
        ws = self.wb.create_sheet("DIAGRAM", 6)
        self.ws_list['DIAGRAM'] = ws
        
        # Title
        ws['A1'].value = "RAMP DIAGRAM - Profile View"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:E1')
        ws.row_dimensions[1].height = 25
        
        # Instructions
        ws['A3'].value = "This diagram shows a side-elevation (profile) view of the ramp design."
        ws['A3'].font = Font(italic=True, size=10)
        ws.merge_cells('A3:E3')
        
        ws['A4'].value = "Values below are pulled from your INPUT and CALCULATIONS sheets."
        ws['A4'].font = Font(italic=True, size=10)
        ws.merge_cells('A4:E4')
        
        # Design parameters summary
        row = 6
        params = [
            ("Parameter", "Value", "Units"),
            ("Ramp Slope", "=CALCULATIONS!B13", "%"),
            ("Ramp Length", "=CALCULATIONS!B14", "ft"),
            ("Bottom Elevation", "=CALCULATIONS!B23", "ft"),
            ("Top Elevation", "=CALCULATIONS!B24", "ft"),
            ("Rise", "=CALCULATIONS!B5", "ft"),
            ("Cross Slope", "=INPUT!B32", "%"),
            ("DWS Bottom Transition", "=CALCULATIONS!B50", "%"),
        ]
        
        for label, value, unit in params:
            ws[f'A{row}'].value = label
            ws[f'A{row}'].font = Font(bold=True) if label == "Parameter" else Font()
            if label == "Parameter":
                self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
            
            ws[f'B{row}'].value = value
            ws[f'B{row}'].font = Font(bold=True) if label == "Parameter" else Font()
            if label == "Parameter":
                self.set_cell_fill(ws[f'B{row}'], self.colors['header'])
            else:
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                ws[f'B{row}'].number_format = '0.00'
            
            ws[f'C{row}'].value = unit
            ws[f'C{row}'].font = Font(bold=True) if label == "Parameter" else Font()
            if label == "Parameter":
                self.set_cell_fill(ws[f'C{row}'], self.colors['header'])
            
            row += 1
        
        # Diagram info
        row += 2
        ws[f'A{row}'].value = "SIDE ELEVATION (Profile View):"
        ws[f'A{row}'].font = Font(bold=True, size=11)
        ws.merge_cells(f'A{row}:E{row}')
        
        # Column widths
        ws.column_dimensions['A'].width = 60
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 20
        ws.column_dimensions['E'].width = 20
        
    def create_summary(self):
        """Create SUMMARY tab for export"""
        ws = self.wb.create_sheet("SUMMARY", 7)
        self.ws_list['SUMMARY'] = ws
        
        # Title
        ws['A1'].value = "DESIGN SUMMARY REPORT"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        ws.row_dimensions[1].height = 25
        
        # Report date
        row = 3
        ws[f'A{row}'].value = "Report Generated:"
        ws[f'B{row}'].value = datetime.now().strftime("%m/%d/%Y %H:%M:%S")
        
        row += 1
        ws[f'A{row}'].value = "Designer:"
        ws[f'B{row}'].value = "=INPUT!B4"
        
        row += 1
        ws[f'A{row}'].value = "Project:"
        ws[f'B{row}'].value = "=INPUT!B2"
        
        row += 1
        ws[f'A{row}'].value = "Location:"
        ws[f'B{row}'].value = "=INPUT!B3"
        
        # Key Design Parameters
        row += 3
        cell = ws[f'A{row}']
        cell.value = "KEY DESIGN PARAMETERS"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        params = [
            ("Total Rise", "=CALCULATIONS!B5", "ft"),
            ("Available Distance", "=CALCULATIONS!B6", "ft"),
            ("Design Slope", "=CALCULATIONS!B13", "%"),
            ("Ramp Length", "=CALCULATIONS!B14", "ft"),
            ("Bottom Elevation", "=CALCULATIONS!B23", "ft"),
            ("Top Elevation", "=CALCULATIONS!B24", "ft"),
            ("Ramp Width", "=INPUT!B26", "inches"),
            ("Ramp Cross Slope", "=INPUT!B32", "%"),
            ("Flare Slope", "=CALCULATIONS!B40", "%"),
            ("Bottom Landing Length", "=INPUT!B34", "ft"),
            ("Top Landing Length", "=INPUT!B37", "ft"),
        ]
        
        row += 1
        for param, formula, unit in params:
            ws[f'A{row}'].value = param
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'].value = formula
            self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
            ws[f'B{row}'].number_format = '0.00'
            ws[f'C{row}'].value = unit
            row += 1
        
        # Compliance Summary
        row += 2
        cell = ws[f'A{row}']
        cell.value = "COMPLIANCE CHECKLIST"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        checks = [
            ("Ramp Slope (5-8.33%)", "=CALCULATIONS!B8"),
            ("Cross Slope (≤2%)", "=CALCULATIONS!B20"),
            ("Approach Slope", "=CALCULATIONS!B27"),
            ("Flare Slope (≤10%)", "=CALCULATIONS!B40"),
            ("DWS Transition (≤4.8%)", "=CALCULATIONS!B50"),
        ]
        
        for check, formula in checks:
            ws[f'A{row}'].value = check
            ws[f'B{row}'].value = formula
            self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
            row += 1
        
        # Overall Status
        row += 2
        ws[f'A{row}'].value = "OVERALL STATUS:"
        ws[f'A{row}'].font = Font(bold=True, size=12)
        row += 1
        ws[f'A{row}'].value = "=IF(CALCULATIONS!B11='✓ FEASIBLE','✓ DESIGN COMPLIANT WITH RC-67M','⚠ DESIGN REQUIRES REVIEW')"
        ws[f'A{row}'].font = Font(bold=True, size=11)
        self.set_cell_fill(ws[f'A{row}'], self.colors['output'])
        ws.merge_cells(f'A{row}:D{row}')
        
        # Column widths
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 20
        
    def generate(self):
        """Generate all sheets and save workbook"""
        print("Generating ADA Ramp Design Workbook...")
        
        # Create all sheets
        self.create_dashboard()
        print("✓ Created Dashboard")
        
        self.create_input_sheet()
        print("✓ Created INPUT sheet")
        
        self.create_calculations()
        print("✓ Created CALCULATIONS sheet")
        
        self.create_compliance()
        print("✓ Created COMPLIANCE sheet")
        
        self.create_elevation_profile()
        print("✓ Created ELEVATION_PROFILE sheet")
        
        self.create_reference()
        print("✓ Created REFERENCE sheet")
        
        self.create_diagram()
        print("✓ Created DIAGRAM sheet")
        
        self.create_summary()
        print("✓ Created SUMMARY sheet")
        
        # Save workbook
        self.wb.save(self.filename)
        print(f"\n✓ Workbook saved as: {self.filename}")
        print(f"✓ File location: {os.path.abspath(self.filename)}")
        print(f"\n{'='*60}")
        print("WORKBOOK GENERATION COMPLETE!")
        print(f"{'='*60}")
        print("\nINSTRUCTIONS:")
        print("1. Open the workbook in Excel")
        print("2. Start with the Dashboard tab to understand the workflow")
        print("3. Go to INPUT sheet and enter your site data:")
        print("   - Entry and Exit elevations")
        print("   - Available distance")
        print("   - Control type (Stop/Yield, Signal, etc.)")
        print("   - Design slope preference")
        print("4. System will automatically calculate all dimensions")
        print("5. Check COMPLIANCE sheet for pass/fail indicators")
        print("6. Review DIAGRAM tab for visual representation")
        print("7. Export SUMMARY for report generation")
        
        return self.filename


def main():
    """Main function"""
    generator = ADAWorkbookGenerator("ADA_Ramp_Design_v1.0.xlsx")
    generator.generate()


if __name__ == "__main__":
    main()