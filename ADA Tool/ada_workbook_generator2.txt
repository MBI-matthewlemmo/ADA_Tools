"""
ADA Ramp Design Workbook - Fully Integrated CS/TIF Forms
Professional ramp design tool mirroring PA DOT CS-67M standards
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime
import os

class ADAWorkbookGenerator:
    def __init__(self, filename="ADA_Ramp_Design_CS67M_Integrated.xlsx"):
        self.wb = openpyxl.Workbook()
        self.wb.remove(self.wb.active)
        self.filename = filename
        
        # Color scheme matching CS forms
        self.colors = {
            'header': '4472C4',      # Blue
            'location': '70AD47',    # Green
            'input': 'FFF2CC',       # Light yellow
            'output': 'E2EFDA',      # Light green
            'required': 'FF6B6B',    # Red for required
            'compliant': '70AD47',   # Green pass
            'non_compliant': 'FF6B6B', # Red fail
        }
        
        self.thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    def set_cell_fill(self, cell, color):
        if color:
            cell.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
    
    def create_location_sheet(self):
        """Create LOCATION sheet - Choose project location and ramp type"""
        ws = self.wb.create_sheet("LOCATION", 0)
        
        # Title
        ws['A1'].value = "RAMP LOCATION & TYPE SELECTION"
        ws['A1'].font = Font(size=16, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], self.colors['header'])
        ws.merge_cells('A1:F1')
        ws.row_dimensions[1].height = 30
        
        # PROJECT INFORMATION
        row = 3
        ws[f'A{row}'].value = "PROJECT INFORMATION"
        ws[f'A{row}'].font = Font(bold=True, size=12, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:F{row}')
        
        project_fields = [
            ('Project Name:', 'B4'),
            ('Project Number:', 'B5'),
            ('Designer:', 'B6'),
            ('Date:', 'B7'),
            ('District:', 'B8'),
        ]
        
        for label, cell_ref in project_fields:
            row_num = int(cell_ref[1:])
            ws[f'A{row_num}'].value = label
            ws[f'A{row_num}'].font = Font(bold=True)
            self.set_cell_fill(ws[cell_ref], self.colors['input'])
            ws[cell_ref].border = self.thin_border
        
        ws['B7'].value = datetime.now().strftime("%m/%d/%Y")
        
        # RAMP LOCATION
        row = 11
        ws[f'A{row}'].value = "RAMP LOCATION (per Figure 1 below)"
        ws[f'A{row}'].font = Font(bold=True, size=12, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['location'])
        ws.merge_cells(f'A{row}:F{row}')
        
        row = 12
        ws[f'A{row}'].value = "Ramp Leg:"
        ws[f'A{row}'].font = Font(bold=True)
        ramp_leg_dv = DataValidation(
            type="list",
            formula1='"North Leg,South Leg,East Leg,West Leg,NE Leg,NW Leg,SE Leg,SW Leg,Median Type A,Median Type B,Island,Other"',
            allow_blank=False
        )
        ramp_leg_dv.showDropDown = True
        ws.add_data_validation(ramp_leg_dv)
        ramp_leg_dv.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 13
        ws[f'A{row}'].value = "Street Name 1:"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 14
        ws[f'A{row}'].value = "Street Name 2:"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 16
        ws[f'A{row}'].value = "Ramp Coordinates:"
        ws[f'A{row}'].font = Font(bold=True)
        
        row = 17
        ws[f'A{row}'].value = "Latitude:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'A{row}'].alignment = Alignment(indent=1)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        row = 18
        ws[f'A{row}'].value = "Longitude:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'A{row}'].alignment = Alignment(indent=1)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        
        # RAMP TYPE SELECTION
        row = 21
        ws[f'A{row}'].value = "RAMP TYPE SELECTION"
        ws[f'A{row}'].font = Font(bold=True, size=12, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:F{row}')
        
        row = 22
        ws[f'A{row}'].value = "Select Ramp Type:"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['required'])
        
        row = 23
        ramp_type_dv = DataValidation(
            type="list",
            formula1='"Type 1 (Straight Run),Type 1A (Straight w/ Flares),Type 2 (L-shaped),Type 3 (Switchback),Type 4 (Island),Type 4A (Island Angled),Type 5 (Curb-to-Curb),Type 6 (Blended Transition),Other"',
            allow_blank=False
        )
        ramp_type_dv.showDropDown = True
        ws.add_data_validation(ramp_type_dv)
        ramp_type_dv.add(f'B{row}')
        self.set_cell_fill(ws[f'B{row}'], self.colors['required'])
        ws[f'B{row}'].border = Border(left=Side(style='medium'), right=Side(style='medium'), 
                                       top=Side(style='medium'), bottom=Side(style='medium'))
        ws[f'B{row}'].font = Font(bold=True, size=11)
        
        row = 24
        ws[f'A{row}'].value = "Ramp Type Description:"
        ws[f'A{row}'].font = Font(bold=True, italic=True, size=10)
        ws[f'B{row}'].value = '=IFERROR(INDEX({"Single straight ramp with flares","Straight ramp with asymmetric flares","L-shaped (two 90 degree runs)","Switchback (two parallel)","Island perpendicular","Island angled to street","Curb-to-curb span","Blended transition","Other"}, MATCH(B23, {"Type 1 (Straight Run)","Type 1A (Straight w/ Flares)","Type 2 (L-shaped)","Type 3 (Switchback)","Type 4 (Island)","Type 4A (Island Angled)","Type 5 (Curb-to-Curb)","Type 6 (Blended Transition)","Other"}, 0)), "")'
        ws[f'B{row}'].font = Font(italic=True, size=10)
        ws[f'B{row}'].alignment = Alignment(wrap_text=True)
        
        # BASIC SITE INFORMATION
        row = 27
        ws[f'A{row}'].value = "BASIC SITE INFORMATION (Required for all ramps)"
        ws[f'A{row}'].font = Font(bold=True, size=12, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['required'])
        ws.merge_cells(f'A{row}:F{row}')
        
        row = 28
        ws[f'A{row}'].value = "Entry Elevation (ft) [Street Level]:"
        ws[f'A{row}'].font = Font(bold=True, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['required'])
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].alignment = Alignment(horizontal='center')
        
        row = 29
        ws[f'A{row}'].value = "Exit Elevation (ft) [Curb Top]:"
        ws[f'A{row}'].font = Font(bold=True, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['required'])
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].alignment = Alignment(horizontal='center')
        
        row = 30
        ws[f'A{row}'].value = "Available Distance (ft):"
        ws[f'A{row}'].font = Font(bold=True, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['required'])
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].alignment = Alignment(horizontal='center')
        
        row = 32
        ws[f'A{row}'].value = "CALCULATED VALUES:"
        ws[f'A{row}'].font = Font(bold=True, size=11)
        
        row = 33
        ws[f'A{row}'].value = "Total Rise (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=ABS(B29-B28)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        
        row = 34
        ws[f'A{row}'].value = "Minimum Required Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=IF(B30>0,(B33/B30)*100,0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        
        row = 35
        ws[f'A{row}'].value = "Feasibility Status:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = '=IF(B34>8.33,"INFEASIBLE - TIF REQUIRED","FEASIBLE")'
        ws[f'B{row}'].border = self.thin_border
        if 'B34' in str(ws[f'B{row}'].value):
            self.set_cell_fill(ws[f'B{row}'], self.colors['compliant'])
        
        # Column widths
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 20
        ws.column_dimensions['E'].width = 20
        ws.column_dimensions['F'].width = 20
        
    def create_dimensions_sheet(self):
        """Create DIMENSIONS sheet - All CS form dimensions in table"""
        ws = self.wb.create_sheet("DIMENSIONS", 1)
        
        # Title
        ws['A1'].value = "RAMP DIMENSIONS (CS-67M Standard)"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], self.colors['header'])
        ws.merge_cells('A1:G1')
        ws.row_dimensions[1].height = 25
        
        # Column headers
        row = 3
        headers = ['Dim', 'Name', 'Value', 'Unit', 'Min', 'Max', 'Status']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = Font(bold=True, color="FFFFFF")
            self.set_cell_fill(cell, self.colors['header'])
            cell.alignment = Alignment(horizontal='center')
            cell.border = self.thin_border
        
        # Add key dimensions
        row = 4
        dim_list = [
            ('A', 'Ramp Length', '', 'ft', '20', '200'),
            ('B', 'Ramp Width', '', 'in', '36', '120'),
            ('C', 'Ramp Slope', '', '%', '5', '8.33'),
            ('D', 'Ramp Cross Slope', '', '%', '0', '2'),
            ('E', 'Left Flare Slope', '', '%', '0', '10'),
            ('F', 'Right Flare Slope', '', '%', '0', '10'),
            ('G', 'Left Flare Length', '', 'ft', '0', '50'),
            ('H', 'Right Flare Length', '', 'ft', '0', '50'),
            ('M', 'Landing Depth', '', 'ft', '5', '20'),
            ('N', 'Landing Slope', '', '%', '0', '2'),
            ('DWS_L', 'DWS Bottom Length', '', 'in', '24', '36'),
            ('DWS_T', 'DWS Top Length', '', 'in', '24', '36'),
            ('DWS_Tr', 'DWS Transition Slope', '', '%', '0', '4.8'),
        ]
        
        for dim_code, name, formula, unit, min_val, max_val in dim_list:
            ws.cell(row=row, column=1).value = dim_code
            ws.cell(row=row, column=1).font = Font(bold=True)
            ws.cell(row=row, column=1).alignment = Alignment(horizontal='center')
            
            ws.cell(row=row, column=2).value = name
            
            cell_value = ws.cell(row=row, column=3)
            cell_value.value = formula if formula else ''
            self.set_cell_fill(cell_value, self.colors['input'])
            cell_value.border = self.thin_border
            cell_value.number_format = '0.00'
            
            ws.cell(row=row, column=4).value = unit
            ws.cell(row=row, column=4).alignment = Alignment(horizontal='center')
            
            ws.cell(row=row, column=5).value = min_val
            ws.cell(row=row, column=5).alignment = Alignment(horizontal='center')
            
            ws.cell(row=row, column=6).value = max_val
            ws.cell(row=row, column=6).alignment = Alignment(horizontal='center')
            
            # Compliance check
            ws.cell(row=row, column=7).value = f'=IF(AND(ISNUMBER(C{row}),C{row}>=E{row},C{row}<=F{row}),"✓","✗")'
            ws.cell(row=row, column=7).alignment = Alignment(horizontal='center')
            
            row += 1
        
        # Column widths
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 8
        ws.column_dimensions['E'].width = 8
        ws.column_dimensions['F'].width = 8
        ws.column_dimensions['G'].width = 10
        
    def create_design_sheet(self):
        """Create DESIGN sheet - Auto-calculated design"""
        ws = self.wb.create_sheet("DESIGN", 2)
        
        # Title
        ws['A1'].value = "RAMP DESIGN CALCULATIONS"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], self.colors['header'])
        ws.merge_cells('A1:D1')
        
        # Design Parameters from Location
        row = 3
        ws[f'A{row}'].value = "SITE DATA (from LOCATION sheet)"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        site_params = [
            ('Entry Elevation (ft):', '=LOCATION!B28'),
            ('Exit Elevation (ft):', '=LOCATION!B29'),
            ('Available Distance (ft):', '=LOCATION!B30'),
            ('Total Rise (ft):', '=LOCATION!B33'),
            ('Min Required Slope (%):', '=LOCATION!B34'),
        ]
        
        row = 4
        for label, formula in site_params:
            ws[f'A{row}'].value = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'].value = formula
            self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
            ws[f'B{row}'].number_format = '0.00'
            ws[f'B{row}'].border = self.thin_border
            row += 1
        
        # Design Decisions
        row += 2
        ws[f'A{row}'].value = "DESIGN DECISIONS (User Input)"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Selected Design Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Rec: 5-7% (must be >= min)"
        ws[f'C{row}'].font = Font(italic=True, size=9)
        design_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Ramp Width (inches):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Min: 36\" | Pref: 48-60\""
        ws[f'C{row}'].font = Font(italic=True, size=9)
        ramp_width_row = row
        
        row += 1
        ws[f'A{row}'].value = "Ramp Cross Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 2.0%"
        ws[f'C{row}'].font = Font(italic=True, size=9)
        cross_slope_row = row
        
        row += 1
        ws[f'A{row}'].value = "Landing Length (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Min: 5 ft"
        ws[f'C{row}'].font = Font(italic=True, size=9)
        landing_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "Landing Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 2.0%"
        ws[f'C{row}'].font = Font(italic=True, size=9)
        landing_slope_row = row
        
        # Auto-Calculated Dimensions
        row += 2
        ws[f'A{row}'].value = "AUTO-CALCULATED DIMENSIONS"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Ramp Length (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{design_slope_row}>0,B8/(B{design_slope_row}/100),0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        ramp_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "Fits Available Space?"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{ramp_length_row}<=B6,\"YES\",\"NO\")"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].border = self.thin_border
        
        row += 1
        ws[f'A{row}'].value = "Bottom Landing Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=B4"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        bottom_elev_row = row
        
        row += 1
        ws[f'A{row}'].value = "Top Landing Elevation (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=B{bottom_elev_row}+B8"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        top_elev_row = row
        
        # Flare Calculations
        row += 2
        ws[f'A{row}'].value = "FLARE CALCULATIONS"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "Available Flare Depth (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        flare_depth_row = row
        
        row += 1
        ws[f'A{row}'].value = "Recommended Flare Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{flare_depth_row}>0,MIN((B8/B{flare_depth_row})*100,10),0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        
        # DWS Calculations
        row += 2
        ws[f'A{row}'].value = "DWS CALCULATIONS"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:D{row}')
        
        row += 1
        ws[f'A{row}'].value = "DWS Bottom Length (in):"
        ws[f'A{row}'].font = Font(bold=True)
        self.set_cell_fill(ws[f'B{row}'], self.colors['input'])
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Standard: 24-36\""
        ws[f'C{row}'].font = Font(italic=True, size=9)
        dws_length_row = row
        
        row += 1
        ws[f'A{row}'].value = "DWS Transition Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = f"=IF(B{dws_length_row}>0,(B{dws_length_row}/12)*(B{design_slope_row}/100)*100,0)"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'B{row}'].border = self.thin_border
        ws[f'C{row}'].value = "Max: 4.8%"
        ws[f'C{row}'].font = Font(italic=True, size=9)
        
        # Column widths
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 35
        ws.column_dimensions['D'].width = 20
        
    def create_compliance_sheet(self):
        """Create COMPLIANCE sheet - Real-time status"""
        ws = self.wb.create_sheet("COMPLIANCE", 3)
        
        ws['A1'].value = "COMPLIANCE VERIFICATION"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], self.colors['header'])
        ws.merge_cells('A1:D1')
        
        compliance_items = [
            ("RAMP SLOPE", [
                ("Slope >= 5%?", "=IF(DESIGN!B19>=5,\"YES\",\"NO\")"),
                ("Slope <= 8.33%?", "=IF(DESIGN!B19<=8.33,\"YES\",\"NO\")"),
                ("Status", '=IF(AND(DESIGN!B19>=5,DESIGN!B19<=8.33),"✓ PASS","✗ FAIL")'),
            ]),
            ("CROSS SLOPES", [
                ("Ramp Cross Slope <= 2%?", "=IF(ISNUMBER(DESIGN!B21),IF(DESIGN!B21<=2,\"YES\",\"NO\"),\"N/A\")"),
                ("Status", '=IF(DESIGN!B21<=2,"✓ PASS","✗ FAIL")'),
            ]),
            ("LANDINGS", [
                ("Landing Depth >= 5 ft?", "=IF(ISNUMBER(DESIGN!B22),IF(DESIGN!B22>=5,\"YES\",\"NO\"),\"N/A\")"),
                ("Landing Slope <= 2%?", "=IF(ISNUMBER(DESIGN!B23),IF(DESIGN!B23<=2,\"YES\",\"NO\"),\"N/A\")"),
            ]),
            ("DWS", [
                ("DWS Length 24-36\"?", "=IF(AND(DESIGN!B32>=24,DESIGN!B32<=36),\"✓ YES\",\"✗ CHECK\")"),
                ("DWS Transition <= 4.8%?", '=IF(DESIGN!B33<=4.8,"✓ PASS","✗ FAIL")'),
            ]),
            ("OVERALL", [
                ("Design Feasible?", "=IF(LOCATION!B35=\"FEASIBLE\",\"✓ YES\",\"✗ NO (TIF Required)\")"),
            ]),
        ]
        
        row = 3
        for section, checks in compliance_items:
            ws[f'A{row}'].value = section
            ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
            self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
            ws.merge_cells(f'A{row}:D{row}')
            
            row += 1
            for check_name, formula in checks:
                ws[f'A{row}'].value = check_name
                ws[f'A{row}'].font = Font(bold=True, size=10)
                ws[f'B{row}'].value = formula
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                ws[f'B{row}'].alignment = Alignment(horizontal='center')
                ws[f'B{row}'].border = self.thin_border
                row += 1
            
            row += 1
        
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 25
        
    def create_tif_sheet(self):
        """Create TIF (Technically Infeasible) sheet"""
        ws = self.wb.create_sheet("TIF FORM", 4)
        
        ws['A1'].value = "TECHNICALLY INFEASIBLE FORM (PA DOT)"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], 'FF6B6B')
        ws.merge_cells('A1:F1')
        
        ws['A3'].value = "Use this form if ramp slope exceeds 8.33% and cannot be reduced"
        ws['A3'].font = Font(italic=True, bold=True, size=11, color="FF6B6B")
        ws.merge_cells('A3:F3')
        
        row = 5
        ws[f'A{row}'].value = "PROJECT INFORMATION"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:F{row}')
        
        row += 1
        ws[f'A{row}'].value = "Project Name:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=LOCATION!B4"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].border = self.thin_border
        
        row += 1
        ws[f'A{row}'].value = "Location:"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = '=LOCATION!B13&" & "&LOCATION!B14'
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].border = self.thin_border
        
        row += 2
        ws[f'A{row}'].value = "INFEASIBILITY DOCUMENTATION"
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
        ws.merge_cells(f'A{row}:F{row}')
        
        row += 1
        ws[f'A{row}'].value = "Total Rise (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=LOCATION!B33"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row += 1
        ws[f'A{row}'].value = "Available Distance (ft):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=LOCATION!B30"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        
        row += 1
        ws[f'A{row}'].value = "Required Slope (%):"
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'B{row}'].value = "=LOCATION!B34"
        self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
        ws[f'B{row}'].number_format = '0.00'
        ws[f'C{row}'].value = "[Exceeds 8.33% max]"
        ws[f'C{row}'].font = Font(italic=True, color="FF6B6B")
        
        row += 2
        ws[f'A{row}'].value = "JUSTIFICATION FOR INFEASIBILITY:"
        ws[f'A{row}'].font = Font(bold=True, size=11)
        ws.merge_cells(f'A{row}:F{row}')
        
        reasons = [
            "Structural interference (utilities, pipes, structures)",
            "Right-of-way constraints",
            "Environmental/wetland constraints",
            "Traffic/safety constraints",
            "Property acquisition required",
            "Other (specify below):",
        ]
        
        row += 1
        for reason in reasons:
            ws[f'A{row}'].value = f"☐ {reason}"
            row += 1
        
        row += 1
        ws[f'A{row}'].value = "Description:"
        ws[f'A{row}'].font = Font(bold=True)
        ws.merge_cells(f'A{row}:F{row+2}')
        self.set_cell_fill(ws[f'A{row}'], self.colors['input'])
        ws[f'A{row}'].alignment = Alignment(wrap_text=True, vertical='top')
        
        row += 3
        ws[f'A{row}'].value = "ALTERNATIVE SOLUTIONS CONSIDERED:"
        ws[f'A{row}'].font = Font(bold=True, size=11)
        ws.merge_cells(f'A{row}:F{row}')
        
        alternatives = [
            "Steeper ramp (with ADA exception)",
            "Multi-segment ramp with landings",
            "Relocation of ramp",
            "Elevator/lift assistance",
            "Other:",
        ]
        
        row += 1
        for alt in alternatives:
            ws[f'A{row}'].value = f"☐ {alt}"
            row += 1
        
        row += 1
        ws[f'A{row}'].value = "Explanation:"
        ws[f'A{row}'].font = Font(bold=True)
        ws.merge_cells(f'A{row}:F{row+2}')
        self.set_cell_fill(ws[f'A{row}'], self.colors['input'])
        ws[f'A{row}'].alignment = Alignment(wrap_text=True, vertical='top')
        
        ws.column_dimensions['A'].width = 45
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 30
        
    def create_reference_sheet(self):
        """Create REFERENCE sheet with CS form standards"""
        ws = self.wb.create_sheet("REFERENCE", 5)
        
        ws['A1'].value = "RC-67M DESIGN STANDARDS REFERENCE"
        ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
        self.set_cell_fill(ws['A1'], self.colors['header'])
        ws.merge_cells('A1:D1')
        
        references = [
            ("RAMP SLOPES", [
                ("Maximum ramp slope", "8.33% (1:12)"),
                ("Recommended slope", "5-7%"),
                ("Minimum spacing on rise", "5 feet"),
            ]),
            ("CROSS SLOPES", [
                ("Ramp (max)", "2.0%"),
                ("Landing (max)", "2.0%"),
                ("Approach (Stop/Yield)", "2.0% max"),
            ]),
            ("FLARES", [
                ("Maximum slope", "10% (1:10)"),
                ("Minimum width", "24 inches"),
                ("Required when", "Ramp slope > 5%"),
            ]),
            ("LANDINGS", [
                ("Minimum depth", "60 inches (5 ft)"),
                ("Minimum width", "36 inches"),
                ("Maximum slope", "2%"),
            ]),
            ("DWS", [
                ("Length (parallel)", "24-36 inches"),
                ("Width", "Full ramp width"),
                ("Transition slope (max)", "4.8% (1:20)"),
            ]),
            ("RAMP WIDTHS", [
                ("Minimum", "36 inches"),
                ("Preferred", "48-60 inches"),
            ]),
        ]
        
        row = 3
        for section, items in references:
            ws[f'A{row}'].value = section
            ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
            self.set_cell_fill(ws[f'A{row}'], self.colors['header'])
            ws.merge_cells(f'A{row}:D{row}')
            
            row += 1
            for item_name, item_value in items:
                ws[f'A{row}'].value = item_name
                ws[f'A{row}'].font = Font(bold=True)
                ws[f'B{row}'].value = item_value
                self.set_cell_fill(ws[f'B{row}'], self.colors['output'])
                row += 1
            
            row += 1
        
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['D'].width = 25
        
    def generate(self):
        """Generate complete workbook"""
        print("Generating Integrated ADA Ramp Design Workbook...")
        
        self.create_location_sheet()
        print("✓ LOCATION - Ramp location & type selection")
        
        self.create_dimensions_sheet()
        print("✓ DIMENSIONS - CS-67M dimension table")
        
        self.create_design_sheet()
        print("✓ DESIGN - Auto-calculated design parameters")
        
        self.create_compliance_sheet()
        print("✓ COMPLIANCE - Real-time compliance verification")
        
        self.create_tif_sheet()
        print("✓ TIF FORM - Technically Infeasible documentation")
        
        self.create_reference_sheet()
        print("✓ REFERENCE - RC-67M standards lookup")
        
        self.wb.save(self.filename)
        print(f"\n{'='*70}")
        print(f"✓ Workbook generated: {self.filename}")
        print(f"✓ Location: {os.path.abspath(self.filename)}")
        print(f"{'='*70}")
        print("\nWORKFLOW:")
        print("1. LOCATION sheet: Enter project info & select ramp type")
        print("2. Enter 3 key elevations (entry, exit, distance available)")
        print("3. DESIGN sheet: Auto-calculates all ramp dimensions")
        print("4. COMPLIANCE sheet: Real-time pass/fail status")
        print("5. TIF FORM: Auto-populated if ramp is infeasible")
        print("6. All dimensions cascade throughout workbook automatically")
        print(f"{'='*70}")
        
        return self.filename


def main():
    generator = ADAWorkbookGenerator("ADA_Ramp_Design_CS67M_Integrated.xlsx")
    generator.generate()


if __name__ == "__main__":
    main()