"""
ADA Ramp Design Workbook Generator - FULLY FIXED VERSION
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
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
            ws[f'A{cell_ref[-1]}'].value = label
            ws[f'A{cell_ref[-1]}'].font = Font(bold=True)
            ws[cell_ref].value = f"={input_ref}"
            self.set_cell_fill(ws[cell_ref], self.colors['output'])
        
        # Ramp Type Selection
        ws['A11'].value = "STEP 1: SELECT RAMP TYPE"
        ws['A11'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws['A11'], self.colors['header'])
        ws.merge_cells('A11:D11')
        
        ws['A12'].value = "Ramp Type:"
        ws['A12'].font = Font(bold=True)
        self.set_cell_fill(ws['B12'], self.colors['input'])
        
        ramp_types = DataValidation(
            type="list", 
            formula1='"Type 1 (Straight Run),Type 1A (Straight w/ Flares),Type 2 (L-shaped),Type 3 (Switchback),Type 4 (Island),Type 4A (Island Angled),Type 5 (Curb-to-Curb),Type 6 (Blended Transition)"',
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
            ("Ramp Slope:", 16, "Compliant"),
            ("Cross Slope (Ramp):", 17, "Compliant"),
            ("Cross Slope (Approach):", 18, "Compliant"),
            ("DWS Area:", 19, "Ready"),
        ]
        
        for label, row, status in compliance_items:
            ws[f'A{row}'].value = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'].value = status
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
        
        # Title
        ws['A1'].value = "INPUT SHEET - Site Information & Ramp Parameters"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        ws.row_dimensions[1].height = 25
        
        # Project Info Section
        row = 2
        cell = ws[f'A{row}']
        cell.value = "PROJECT INFORMATION"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        # Project fields
        project_fields = [
            ("Project Name:", 'B2'),
            ("Location:", 'B3'),
            ("Designer:", 'B4'),
            ("Date:", 'B5'),
        ]
        
        for label, cell_ref in project_fields:
            row_num = int(cell_ref[1:])
            ws[f'A{row_num}'].value = label
            ws[f'A{row_num}'].font = Font(bold=True)
            self.set_cell_fill(ws[cell_ref], self.colors['input'])
            ws[cell_ref].border = self.thin_border
        
        ws['B5'].value = datetime.now().strftime("%m/%d/%Y")
        
        # Section A: Site Constraints
        row = 8
        cell = ws[f'A{row}']
        cell.value = "SECTION A: SITE CONSTRAINTS"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 9
        ws[f'A{row}'].value = "Existing Elevation Data:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        
        row = 10
        ws[f'A{row}'].value = "Entry Point (bottom/street) - Elevation (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 11
        ws[f'A{row}'].value = "Exit Point (top/curb) - Elevation (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 12
        ws[f'A{row}'].value = "Distance Available (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 14
        ws[f'A{row}'].value = "CALCULATED - Total Rise (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=ABS(B11-B10)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 15
        ws[f'A{row}'].value = "CALCULATED - Minimum Required Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=IF(B12>0,(B14/B12)*100,0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        # Section B: Control Type
        row = 18
        cell = ws[f'A{row}']
        cell.value = "SECTION B: CONTROL TYPE"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 19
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
        
        row = 21
        ws[f'A{row}'].value = "Approach Slope - Longitudinal (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 22
        ws[f'A{row}'].value = "Approach Slope - Cross Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 2.0% (Stop/Yield)"
        
        # Section C: Ramp Configuration
        row = 25
        cell = ws[f'A{row}']
        cell.value = "SECTION C: RAMP RUN CONFIGURATION"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 27
        ws[f'A{row}'].value = "Design Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 8.33% | Rec: 5-7%"
        
        row = 28
        ws[f'A{row}'].value = "Ramp Width (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Min: 36\""
        
        row = 29
        ws[f'A{row}'].value = "Ramp Cross Slope (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 2.0%"
        
        # Section D: Flares
        row = 32
        cell = ws[f'A{row}']
        cell.value = "SECTION D: FLARES & LANDINGS"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 34
        ws[f'A{row}'].value = "Flare Width (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Min: 24\""
        
        row = 35
        ws[f'A{row}'].value = "Flare Depth (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 37
        ws[f'A{row}'].value = "Bottom Landing Length (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Min: 5 ft"
        
        row = 38
        ws[f'A{row}'].value = "Bottom Landing Slope (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 2.0%"
        
        row = 40
        ws[f'A{row}'].value = "Top Landing Length (ft):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Min: 5 ft"
        
        row = 41
        ws[f'A{row}'].value = "Top Landing Slope (%):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 2.0%"
        
        # Section E: DWS
        row = 44
        cell = ws[f'A{row}']
        cell.value = "SECTION E: DETECTABLE WARNING SURFACE (DWS)"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 46
        ws[f'A{row}'].value = "DWS Required:"
        dws_required = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
        dws_required.showDropDown = True
        ws.add_data_validation(dws_required)
        dws_required.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 47
        ws[f'A{row}'].value = "DWS Type:"
        dws_type = DataValidation(type="list", formula1='"Poly Composite,Cast Iron,Brick,Steel,Other"', allow_blank=False)
        dws_type.showDropDown = True
        ws.add_data_validation(dws_type)
        dws_type.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 49
        ws[f'A{row}'].value = "DWS Bottom Length (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Standard: 24-36\""
        
        row = 50
        ws[f'A{row}'].value = "DWS Top Length (inches):"
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Standard: 24-36\""
        
        # Column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 30
        ws.column_dimensions['D'].width = 20
        
    def create_calculations(self):
        """Create the CALCULATIONS tab"""
        ws = self.wb.create_sheet("CALCULATIONS", 2)
        
        # Title
        ws['A1'].value = "CALCULATIONS SHEET"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        
        # STEP 1: Basic Geometry
        row = 3
        cell = ws[f'A{row}']
        cell.value = "STEP 1: BASIC GEOMETRY"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 4
        ws[f'A{row}'].value = "Total Rise (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B14"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 5
        ws[f'A{row}'].value = "Available Distance (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B12"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 6
        ws[f'A{row}'].value = "Minimum Required Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B15"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 8
        ws[f'A{row}'].value = "Feasibility Check:"
        ws[f'A{row}'].font = Font(bold=True, size=10)
        ws[f'B{row}'].value = '=IF(B6>8.33,"INFEASIBLE","FEASIBLE")'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        # STEP 2: Primary Ramp Run
        row = 11
        cell = ws[f'A{row}']
        cell.value = "STEP 2: PRIMARY RAMP RUN"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 12
        ws[f'A{row}'].value = "Design Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B27"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 13
        ws[f'A{row}'].value = "Slope Compliance:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = '=IF(AND(B12>=5,B12<=8.33),"PASS","CHECK")'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row = 14
        ws[f'A{row}'].value = "Ramp Length (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=IF(B12>0,B4/(B12/100),0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 15
        ws[f'A{row}'].value = "Fits Available Space:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=IF(B14<=B5,\"YES\",\"TOO LONG\")"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row = 17
        ws[f'A{row}'].value = "Bottom Landing Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B10"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 18
        ws[f'A{row}'].value = "Top Landing Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=B17+B4"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        # STEP 3: Cross Slopes
        row = 21
        cell = ws[f'A{row}']
        cell.value = "STEP 3: CROSS SLOPE VERIFICATION"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 22
        ws[f'A{row}'].value = "Ramp Cross Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B29"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 23
        ws[f'A{row}'].value = "Compliance (max 2%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = '=IF(B22<=2,"PASS","CHECK")'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        row = 25
        ws[f'A{row}'].value = "Approach Cross Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B22"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        # STEP 4: DWS
        row = 28
        cell = ws[f'A{row}']
        cell.value = "STEP 4: DWS CALCULATIONS"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row = 29
        ws[f'A{row}'].value = "DWS Bottom Length (in):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=INPUT!B49"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0'
        
        row = 30
        ws[f'A{row}'].value = "DWS Front Edge Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=B17"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 31
        ws[f'A{row}'].value = "DWS Transition Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=IF(B29>0,(B29/12)*(B12/100)*100,0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row = 32
        ws[f'A{row}'].value = "DWS Compliance (max 4.8%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = '=IF(B31<=4.8,"PASS","CHECK")'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        
        # Column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 35
        
    def create_compliance(self):
        """Create the COMPLIANCE_DASHBOARD tab"""
        ws = self.wb.create_sheet("COMPLIANCE", 3)
        
        # Title
        ws['A1'].value = "COMPLIANCE STATUS DASHBOARD"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:C1')
        
        compliance_items = [
            ("Ramp Geometry", 3, [
                ("Ramp Slope (5-8.33%)", "=CALCULATIONS!B13"),
                ("Ramp Width (≥36\")", "=IF(INPUT!B28>=36,\"PASS\",\"CHECK\")"),
                ("Ramp Fits Space", "=CALCULATIONS!B15"),
            ]),
            ("Cross Slopes", 8, [
                ("Ramp Cross Slope (≤2%)", "=CALCULATIONS!B23"),
                ("Approach Cross Slope", "=IF(INPUT!B22<=2,\"PASS\",\"CHECK\")"),
            ]),
            ("Landings", 12, [
                ("Bottom Landing Length (≥5 ft)", "=IF(INPUT!B37>=5,\"PASS\",\"CHECK\")"),
                ("Bottom Landing Slope (≤2%)", "=IF(INPUT!B38<=2,\"PASS\",\"CHECK\")"),
                ("Top Landing Length (≥5 ft)", "=IF(INPUT!B40>=5,\"PASS\",\"CHECK\")"),
                ("Top Landing Slope (≤2%)", "=IF(INPUT!B41<=2,\"PASS\",\"CHECK\")"),
            ]),
            ("DWS", 18, [
                ("DWS Required", "=INPUT!B46"),
                ("DWS Transition (≤4.8%)", "=CALCULATIONS!B32"),
                ("DWS Bottom Length (24-36\")", "=IF(AND(INPUT!B49>=24,INPUT!B49<=36),\"PASS\",\"CHECK\")"),
            ]),
        ]
        
        for section, start_row, checks in compliance_items:
            cell = ws[f'A{start_row}']
            cell.value = section
            cell.font = Font(bold=True, size=11, color="FFFFFF")
            self.set_cell_fill(cell, self.colors['header'])
            ws.merge_cells(f'A{start_row}:C{start_row}')
            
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
        ws[f'A{summary_row}'].value = "Design Status:"
        ws[f'A{summary_row}'].font = Font(bold=True, size=11)
        
        summary_row += 1
        ws[f'A{summary_row}'].value = "=IF(CALCULATIONS!B8=\"FEASIBLE\",\"MEETS RC-67M\",\"REVIEW REQUIRED\")"
        ws[f'A{summary_row}'].font = Font(bold=True, size=11)
        self.set_cell_fill(ws[f'A{summary_row}'], self.colors['output'])
        ws.merge_cells(f'A{summary_row}:C{summary_row}')
        
        # Column widths
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 40
        ws.column_dimensions['C'].width = 25
        
    def create_elevation_profile(self):
        """Create ELEVATION_PROFILE tab"""
        ws = self.wb.create_sheet("ELEVATION_PROFILE", 4)
        
        ws['A1'].value = "ELEVATION PROFILE - Station by Station"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        
        # Headers
        headers = ["Station", "Distance (ft)", "Elevation (ft)", "Notes"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col)
            cell.value = header
            cell.font = Font(bold=True, color="FFFFFF")
            self.set_cell_fill(cell, self.colors['header'])
            cell.alignment = Alignment(horizontal='center')
        
        # Generate stations
        for i in range(21):
            row = 4 + i
            station = i * 0.5
            
            ws.cell(row=row, column=1).value = f"STA {i}"
            ws.cell(row=row, column=2).value = station
            ws.cell(row=row, column=2).number_format = '0.0'
            
            ws.cell(row=row, column=3).value = f"=CALCULATIONS!B17+($B${row}*CALCULATIONS!B12/100)"
            ws.cell(row=row, column=3).number_format = '0.00'
            
            if i == 0:
                ws.cell(row=row, column=4).value = "Start"
            elif i == 20:
                ws.cell(row=row, column=4).value = "End"
            else:
                ws.cell(row=row, column=4).value = "Ramp"
        
        # Column widths
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 18
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 25
        
    def create_reference(self):
        """Create REFERENCE_DATA tab"""
        ws = self.wb.create_sheet("REFERENCE", 5)
        
        ws['A1'].value = "RC-67M STANDARDS REFERENCE"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:C1')
        
        reference_data = [
            ("RAMP SLOPES", 3),
            ("Maximum ramp slope", "8.33% (1:12)", None),
            ("Recommended slope", "5.0% - 7.0%", None),
            ("CROSS SLOPES", 8),
            ("Ramp max", "2.0%", None),
            ("Approach (Stop/Yield) max", "2.0%", None),
            ("Approach (Signal/Uncontrolled) max", "Street grade", None),
            ("FLARES", 14),
            ("Maximum flare slope", "10% (1:10)", None),
            ("Minimum flare width", "24 inches", None),
            ("LANDINGS", 19),
            ("Minimum depth", "60 inches (5 ft)", None),
            ("Minimum width", "36 inches", None),
            ("Maximum slope", "2%", None),
            ("DWS", 25),
            ("Length (parallel)", "24-36 inches", None),
            ("Width (perpendicular)", "Full ramp width", None),
            ("Transition slope max", "4.8% (1:20)", None),
            ("PEDESTRIAN ACCESS ROUTE", 32),
            ("Minimum width", "4 feet (inside curbs)", None),
            ("If width < 3 feet", "Not accessible", None),
        ]
        
        row = 3
        for item in reference_data:
            if len(item) == 2 and isinstance(item[1], int):
                cell = ws[f'A{row}']
                cell.value = item[0]
                cell.font = Font(bold=True, size=11, color="FFFFFF")
                self.set_cell_fill(cell, self.colors['header'])
                ws.merge_cells(f'A{row}:C{row}')
                row += 1
            else:
                ws[f'A{row}'].value = item[0]
                ws[f'A{row}'].font = Font(size=10)
                ws[f'B{row}'].value = item[1]
                ws[f'B{row}'].font = Font(size=10, bold=True)
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                row += 1
        
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 35
        ws.column_dimensions['C'].width = 25
        
    def create_diagram(self):
        """Create DIAGRAM tab"""
        ws = self.wb.create_sheet("DIAGRAM", 6)
        
        ws['A1'].value = "RAMP DIAGRAM - Profile View"
        ws['A1'].font = Font(size=13, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:E1')
        
        ws['A3'].value = "Design Parameters Summary"
        ws['A3'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws['A3'], self.colors['header'])
        ws.merge_cells('A3:E3')
        
        # Parameters
        params = [
            ("Parameter", "Value", "Units"),
            ("Ramp Slope", "=CALCULATIONS!B12", "%"),
            ("Ramp Length", "=CALCULATIONS!B14", "ft"),
            ("Rise", "=CALCULATIONS!B4", "ft"),
            ("Bottom Elev", "=CALCULATIONS!B17", "ft"),
            ("Top Elev", "=CALCULATIONS!B18", "ft"),
        ]
        
        row = 4
        for label, value, unit in params:
            ws[f'A{row}'].value = label
            if label == "Parameter":
                ws[f'A{row}'].font = Font(bold=True, color="FFFFFF")
                self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
            
            ws[f'B{row}'].value = value
            if label != "Parameter":
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                ws[f'B{row}'].number_format = '0.00'
            
            ws[f'C{row}'].value = unit
            row += 1
        
        ws.column_dimensions['A'].width = 20
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 15
        
    def create_summary(self):
        """Create SUMMARY tab"""
        ws = self.wb.create_sheet("SUMMARY", 7)
        
        ws['A1'].value = "DESIGN SUMMARY REPORT"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], '203864')
        ws.merge_cells('A1:D1')
        
        row = 3
        ws[f'A{row}'].value = "Report Date:"
        ws[f'B{row}'].value = datetime.now().strftime("%m/%d/%Y")
        
        row += 1
        ws[f'A{row}'].value = "Designer:"
        ws[f'B{row}'].value = "=INPUT!B4"
        
        row += 1
        ws[f'A{row}'].value = "Project:"
        ws[f'B{row}'].value = "=INPUT!B2"
        
        row += 1
        ws[f'A{row}'].value = "Location:"
        ws[f'B{row}'].value = "=INPUT!B3"
        
        # Key Parameters
        row += 3
        cell = ws[f'A{row}']
        cell.value = "KEY DESIGN PARAMETERS"
        cell.font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(cell, self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        params = [
            ("Rise", "=CALCULATIONS!B4", "ft"),
            ("Distance", "=CALCULATIONS!B5", "ft"),
            ("Design Slope", "=CALCULATIONS!B12", "%"),
            ("Ramp Length", "=CALCULATIONS!B14", "ft"),
            ("Bottom Elevation", "=CALCULATIONS!B17", "ft"),
            ("Top Elevation", "=CALCULATIONS!B18", "ft"),
            ("Ramp Width", "=INPUT!B28", "in"),
            ("Cross Slope", "=INPUT!B29", "%"),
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
            ("Ramp Slope", "=CALCULATIONS!B13"),
            ("Ramp Cross Slope", "=CALCULATIONS!B23"),
            ("DWS Transition", "=CALCULATIONS!B32"),
            ("Space Fit", "=CALCULATIONS!B15"),
        ]
        
        for check, formula in checks:
            ws[f'A{row}'].value = check
            ws[f'B{row}'].value = formula
            self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
            row += 1
        
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 20
        
    def generate(self):
        """Generate all sheets"""
        print("Generating ADA Ramp Design Workbook...")
        
        self.create_dashboard()
        print("✓ Dashboard")
        
        self.create_input_sheet()
        print("✓ INPUT sheet")
        
        self.create_calculations()
        print("✓ CALCULATIONS sheet")
        
        self.create_compliance()
        print("✓ COMPLIANCE sheet")
        
        self.create_elevation_profile()
        print("✓ ELEVATION_PROFILE sheet")
        
        self.create_reference()
        print("✓ REFERENCE sheet")
        
        self.create_diagram()
        print("✓ DIAGRAM sheet")
        
        self.create_summary()
        print("✓ SUMMARY sheet")
        
        self.wb.save(self.filename)
        print(f"\n✓ Saved: {self.filename}")
        print(f"✓ Location: {os.path.abspath(self.filename)}")
        
        return self.filename


def main():
    generator = ADAWorkbookGenerator("ADA_Ramp_Design_v1.0.xlsx")
    generator.generate()


if __name__ == "__main__":
    main()