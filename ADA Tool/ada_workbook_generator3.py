"""
ADA RAMP DESIGN WORKFLOW GENERATOR - COMPLETE VERSION
Generates Excel specifications based on PennDOT Pocket Guide & USAB Guidelines
Outputs Engineering Catalog of Specs format
"""

from enum import Enum
from dataclasses import dataclass
from typing import Optional, List, Dict
import math
from datetime import datetime
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side,
    Protection
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ============================================================================
# ENUMS & CONSTANTS
# ============================================================================

class RampType(Enum):
    """Ramp type classifications"""
    PERPENDICULAR = "Perpendicular Curb Ramp"
    PARALLEL = "Parallel Curb Ramp"
    BLENDED_TRANSITION = "Blended Transition"
    COMBINATION = "Combination (Parallel + Perpendicular)"
    TYPE_6 = "Type 6 (Parallel with Intermediate Landing)"

class SurfaceType(Enum):
    """Material types for detectable warning surfaces"""
    CONCRETE_PAVER = ("Concrete Pavers", 48, 80)
    BRICK_PAVER = ("Brick Pavers", 128, 128)
    POLYMER = ("Polymer/Composite", 120, 200)
    STAINLESS_STEEL = ("Stainless Steel/Cast Iron", 240, 240)

class ConstraintLevel(Enum):
    """Physical constraint severity"""
    NONE = "No constraints"
    MINOR = "Minor constraints"
    SIGNIFICANT = "Significant constraints"
    SEVERE = "Severe constraints - seek alternative"

# ============================================================================
# CONSTANTS (From PennDOT & USAB Guidelines)
# ============================================================================

SLOPE_REQUIREMENTS = {
    "min_running_slope_percent": 5.0,
    "max_running_slope_percent": 8.33,
    "max_cross_slope_percent": 2.0,
    "max_cross_slope_midblock_percent": 5.0,
    "blended_transition_max_percent": 5.0,
    "max_flare_slope_percent": 10.0,
    "counter_slope_max_percent": 5.0,
}

DIMENSION_REQUIREMENTS = {
    "min_ramp_length_ft": 6.0,
    "max_ramp_length_ft": 15.0,
    "min_clear_width_ft": 4.0,
    "min_landing_width_ft": 4.0,
    "min_landing_length_ft": 4.0,
    "constrained_landing_length_ft": 5.0,
    "min_clear_space_ft": 4.0,
    "min_median_refuge_width_ft": 5.0,
}

DWS_REQUIREMENTS = {
    "min_depth_ft": 2.0,
    "full_width_required": True,
    "material_cost_min": 48,
    "material_cost_max": 240,
    "typical_area_sqft": 8,
}

# ============================================================================
# DATA CLASSES
# ============================================================================

@dataclass
class SiteConditions:
    """Input parameters for site analysis"""
    project_name: str = "ADA Ramp Project"
    location: str = ""
    curb_height_in: float = 6.0
    sidewalk_slope_percent: float = 0.0
    existing_grade_percent: float = 0.0
    available_ramp_space_ft: float = 12.0
    sidewalk_width_ft: float = 5.0
    is_alteration: bool = False
    has_physical_constraints: bool = False
    constraint_description: str = ""
    is_midblock_crossing: bool = False
    has_yield_or_stop_control: bool = True
    engineer_name: str = ""
    date_prepared: str = ""

@dataclass
class RampDesign:
    """Output: Complete ramp design"""
    ramp_type: RampType
    running_slope_percent: float
    running_slope_ratio: str
    ramp_length_ft: float
    ramp_length_achievable: bool
    landing_dimensions: Dict[str, float]
    flare_slope_percent: float
    cross_slope_percent: float
    design_feasible: bool
    compliance_notes: List[str]
    estimated_costs: Dict[str, float]
    material_recommendations: List[str]
    detectable_warning_surface_info: Dict
    construction_notes: List[str]

@dataclass
class DesignConstraint:
    """Identified design constraint"""
    constraint_type: str
    severity: ConstraintLevel
    description: str
    impact: str
    mitigation: str

# ============================================================================
# CORE CALCULATION FUNCTIONS
# ============================================================================

class RampCalculator:
    """Performs ramp design calculations"""
    
    @staticmethod
    def calculate_ramp_length(curb_height_in: float, slope_percent: float, 
                              existing_grade: float) -> float:
        """Calculate ramp length"""
        curb_height_ft = curb_height_in / 12
        slope_diff = (slope_percent - existing_grade) / 100
        
        if slope_diff == 0:
            return float('inf')
        
        ramp_length = curb_height_ft / slope_diff
        return round(ramp_length, 2)
    
    @staticmethod
    def percent_to_ratio(percent: float) -> str:
        """Convert slope percentage to ratio format"""
        if percent == 0:
            return "1:∞"
        ratio = 100 / percent
        return f"1:{ratio:.2f}"
    
    @staticmethod
    def validate_slope(slope_percent: float, min_slope: float = 5.0, 
                      max_slope: float = 8.33) -> bool:
        """Verify slope is within acceptable range"""
        return min_slope <= slope_percent <= max_slope
    
    @staticmethod
    def calculate_landing_dimensions(ramp_type: RampType, 
                                     sidewalk_width_ft: float,
                                     is_constrained: bool = False) -> Dict[str, float]:
        """Determine required landing dimensions"""
        
        if ramp_type == RampType.PERPENDICULAR:
            if is_constrained:
                return {"width_ft": 4.0, "length_ft": 5.0}
            return {"width_ft": 4.0, "length_ft": 4.0}
        
        elif ramp_type == RampType.PARALLEL:
            if is_constrained:
                return {"width_ft": 4.0, "length_ft": 5.0}
            return {"width_ft": 4.0, "length_ft": 4.0}
        
        elif ramp_type == RampType.BLENDED_TRANSITION:
            return {"width_ft": 4.0, "length_ft": 0}
        
        elif ramp_type == RampType.COMBINATION:
            return {"width_ft": 4.0, "length_ft": 4.0}
        
        elif ramp_type == RampType.TYPE_6:
            return {"width_ft": 4.0, "length_ft": 4.0, "intermediate_landing_ft": 4.0}
        
        return {}

# ============================================================================
# DESIGN RECOMMENDATION ENGINE
# ============================================================================

class RampDesignEngine:
    """Main design logic engine"""
    
    def __init__(self):
        self.calculator = RampCalculator()
        self.constraints: List[DesignConstraint] = []
    
    def analyze_site(self, conditions: SiteConditions) -> List[DesignConstraint]:
        """Analyze site for constraints"""
        self.constraints = []
        
        if conditions.available_ramp_space_ft < 6:
            self.constraints.append(DesignConstraint(
                constraint_type="Limited Space",
                severity=ConstraintLevel.SIGNIFICANT,
                description=f"Only {conditions.available_ramp_space_ft} ft available",
                impact="May require steeper slope or alternative design",
                mitigation="Consider parallel ramp or blended transition"
            ))
        
        if conditions.sidewalk_width_ft < 3.7:
            self.constraints.append(DesignConstraint(
                constraint_type="Narrow Sidewalk",
                severity=ConstraintLevel.SIGNIFICANT,
                description=f"Sidewalk width {conditions.sidewalk_width_ft} ft",
                impact="Cannot use perpendicular ramp design",
                mitigation="Use parallel ramp (min 1.2 ft) or blended transition"
            ))
        
        if conditions.has_yield_or_stop_control and conditions.existing_grade_percent > 2.0:
            self.constraints.append(DesignConstraint(
                constraint_type="High Cross Slope Required",
                severity=ConstraintLevel.SIGNIFICANT,
                description=f"Existing grade {conditions.existing_grade_percent}% exceeds 2% max",
                impact="Tabled intersection may be required",
                mitigation="Extend intersection tabling to accommodate 2% max cross slope"
            ))
        
        return self.constraints
    
    def recommend_ramp_type(self, conditions: SiteConditions) -> List[RampType]:
        """Recommend best ramp types for site"""
        recommendations = []
        
        if (conditions.sidewalk_width_ft >= 3.7 and 
            conditions.available_ramp_space_ft >= 6.0):
            recommendations.append(RampType.PERPENDICULAR)
        
        if conditions.sidewalk_width_ft >= 1.2:
            recommendations.append(RampType.PARALLEL)
        
        if (conditions.available_ramp_space_ft >= 4.5 and 
            conditions.existing_grade_percent <= 5.0):
            recommendations.append(RampType.BLENDED_TRANSITION)
        
        if conditions.sidewalk_width_ft >= 1.8:
            recommendations.append(RampType.COMBINATION)
        
        if conditions.sidewalk_width_ft >= 1.2 and conditions.available_ramp_space_ft < 4.5:
            recommendations.append(RampType.TYPE_6)
        
        return recommendations if recommendations else [RampType.PARALLEL]
    
    def design_ramp(self, conditions: SiteConditions, 
                   ramp_type: RampType) -> RampDesign:
        """Generate detailed ramp design"""
        
        slope = self._determine_optimal_slope(
            conditions.curb_height_in,
            conditions.existing_grade_percent,
            conditions.available_ramp_space_ft
        )
        
        ramp_length = self.calculator.calculate_ramp_length(
            conditions.curb_height_in,
            slope,
            conditions.existing_grade_percent
        )
        
        length_feasible = ramp_length <= DIMENSION_REQUIREMENTS["max_ramp_length_ft"]
        
        landing_dims = self.calculator.calculate_landing_dimensions(
            ramp_type,
            conditions.sidewalk_width_ft,
            is_constrained=conditions.has_physical_constraints
        )
        
        if conditions.is_midblock_crossing:
            cross_slope = conditions.existing_grade_percent
        elif not conditions.has_yield_or_stop_control:
            cross_slope = min(5.0, conditions.existing_grade_percent)
        else:
            cross_slope = 2.0
        
        compliance_notes = self._generate_compliance_notes(
            slope, ramp_length, length_feasible, conditions, ramp_type
        )
        
        costs = self._estimate_costs(ramp_type, ramp_length, slope)
        materials = self._recommend_materials(ramp_type, slope)
        dws_info = self._calculate_dws_requirements(ramp_type, ramp_length)
        construction_notes = self._generate_construction_notes(
            ramp_type, conditions, slope
        )
        
        return RampDesign(
            ramp_type=ramp_type,
            running_slope_percent=slope,
            running_slope_ratio=self.calculator.percent_to_ratio(slope),
            ramp_length_ft=ramp_length,
            ramp_length_achievable=length_feasible,
            landing_dimensions=landing_dims,
            flare_slope_percent=SLOPE_REQUIREMENTS["max_flare_slope_percent"],
            cross_slope_percent=cross_slope,
            design_feasible=length_feasible and slope <= SLOPE_REQUIREMENTS["max_running_slope_percent"],
            compliance_notes=compliance_notes,
            estimated_costs=costs,
            material_recommendations=materials,
            detectable_warning_surface_info=dws_info,
            construction_notes=construction_notes
        )
    
    def _determine_optimal_slope(self, curb_height_in: float, 
                                 existing_grade: float,
                                 available_space_ft: float) -> float:
        """Determine the flattest practical slope"""
        curb_height_ft = curb_height_in / 12
        
        for slope in [5.0, 6.0, 6.67, 7.5, 8.33]:
            slope_diff = (slope - existing_grade) / 100
            if slope_diff != 0:
                required_length = curb_height_ft / slope_diff
                if required_length <= DIMENSION_REQUIREMENTS["max_ramp_length_ft"]:
                    if required_length <= available_space_ft:
                        return slope
        
        return SLOPE_REQUIREMENTS["max_running_slope_percent"]
    
    def _generate_compliance_notes(self, slope: float, ramp_length: float,
                                   feasible: bool, conditions: SiteConditions,
                                   ramp_type: RampType) -> List[str]:
        """Generate compliance checking notes"""
        notes = []
        
        if self.calculator.validate_slope(slope):
            notes.append(f"✓ Running slope {slope}% is within 5-8.33% range")
        else:
            notes.append(f"✗ Running slope {slope}% EXCEEDS maximum 8.33%")
        
        if feasible:
            notes.append(f"✓ Ramp length {ramp_length} ft is within 15 ft maximum")
        else:
            notes.append(f"✗ Ramp length {ramp_length} ft EXCEEDS 15 ft maximum")
        
        notes.append(f"✓ Cross slope maximum 2% required")
        notes.append(f"✓ Level landings (2% max) required at top and bottom")
        notes.append(f"✓ Detectable warning surfaces (truncated domes) required")
        
        if ramp_type in [RampType.PERPENDICULAR, RampType.COMBINATION]:
            notes.append(f"✓ Flared sides maximum 10% slope where pedestrians cross")
        
        return notes
    
    def _estimate_costs(self, ramp_type: RampType, ramp_length: float,
                       slope: float) -> Dict[str, float]:
        """Estimate construction costs"""
        
        cost_per_sqft = {
            RampType.PERPENDICULAR: 85,
            RampType.PARALLEL: 85,
            RampType.BLENDED_TRANSITION: 95,
            RampType.COMBINATION: 90,
            RampType.TYPE_6: 100,
        }
        
        ramp_area_sqft = (ramp_length * 4.0) + 16
        base_cost = ramp_area_sqft * cost_per_sqft.get(ramp_type, 85)
        
        dws_cost = (DWS_REQUIREMENTS["material_cost_min"] + 
                   DWS_REQUIREMENTS["material_cost_max"]) / 2 * 8 / 8
        
        site_prep = base_cost * 0.15
        contingency = (base_cost + dws_cost + site_prep) * 0.20
        
        return {
            "ramp_construction": round(base_cost, 2),
            "detectable_warning_surfaces": round(dws_cost, 2),
            "site_preparation": round(site_prep, 2),
            "contingency_20_percent": round(contingency, 2),
            "total_estimated": round(base_cost + dws_cost + site_prep + contingency, 2),
        }
    
    def _recommend_materials(self, ramp_type: RampType, slope: float) -> List[str]:
        """Recommend construction materials"""
        materials = [
            "Concrete: 4\" minimum thickness, 4,000 PSI minimum",
            "Finish: Broom finish or light trowel for slip resistance",
            "",
            "Detectable Warning Surface Materials (8 sq ft typical):",
            "  • Concrete Pavers: $48-$80 (durable, cost-effective)",
            "  • Brick Pavers: $128 (aesthetic, moderate durability)",
            "  • Polymer Composite: $120-$200 (durable, various colors)",
            "  • Stainless Steel: $240+ (premium, highest durability)",
        ]
        
        if slope >= 8.0:
            materials.append("")
            materials.append("High-Slope Recommendations:")
            materials.append("  • Ensure excellent drainage design")
            materials.append("  • Consider textured surface for traction")
        
        if ramp_type == RampType.TYPE_6:
            materials.append("")
            materials.append("Type 6 Ramp Specific:")
            materials.append("  • Multiple intermediate landings required")
            materials.append("  • Excellent surface drainage critical")
        
        return materials
    
    def _calculate_dws_requirements(self, ramp_type: RampType,
                                   ramp_length: float) -> Dict:
        """Calculate detectable warning surface specifications"""
        
        return {
            "required": True,
            "placement": self._dws_placement(ramp_type),
            "depth_minimum_ft": 2.0,
            "width_requirement": "Full ramp width (excluding flares)",
            "dome_base_diameter_mm": "23-36 mm",
            "dome_height_mm": "5 mm",
            "dome_spacing_mm": "41-61 mm",
            "contrast_requirement": "Light-on-dark or dark-on-light",
            "estimated_area_sqft": max(8, ramp_length * 4 * 0.2),
            "cost_estimate_low": round((DWS_REQUIREMENTS["material_cost_min"] / 8) * 
                                      max(8, ramp_length * 4 * 0.2), 2),
            "cost_estimate_high": round((DWS_REQUIREMENTS["material_cost_max"] / 8) * 
                                       max(8, ramp_length * 4 * 0.2), 2),
        }
    
    def _dws_placement(self, ramp_type: RampType) -> str:
        """Determine DWS placement by ramp type"""
        placements = {
            RampType.PERPENDICULAR: "At back of curb (or on ramp if grade break > 1.5 ft from curb)",
            RampType.PARALLEL: "On turning space at flush transition between street and sidewalk",
            RampType.BLENDED_TRANSITION: "At back of curb or flush transition point",
            RampType.COMBINATION: "At grade breaks per perpendicular and parallel rules",
            RampType.TYPE_6: "At each intermediate landing grade break",
        }
        return placements.get(ramp_type, "At grade breaks")
    
    def _generate_construction_notes(self, ramp_type: RampType,
                                    conditions: SiteConditions,
                                    slope: float) -> List[str]:
        """Generate construction recommendations"""
        notes = [
            f"Design Type: {ramp_type.value}",
            f"Running Slope: {slope}% ({self.calculator.percent_to_ratio(slope)})",
            "",
            "Key Construction Considerations:",
            "• Verify existing utilities before excavation",
            "• Ensure proper drainage - grade breaks must be flush",
            "• All surfaces must be firm, stable, and slip-resistant",
            "• Joint sealing required - expansion joint 1/2\" thick minimum",
            "• Use light brooming for texture perpendicular to ramp slope",
        ]
        
        if conditions.has_physical_constraints:
            notes.append("")
            notes.append("Site-Specific Constraints:")
            notes.append(f"• {conditions.constraint_description}")
            notes.append("• Design to maximum extent practicable")
        
        if ramp_type == RampType.TYPE_6:
            notes.append("")
            notes.append("Type 6 Ramp (Parallel with Intermediate Landing):")
            notes.append("• Coordinate with sidewalk ramping for grade change")
            notes.append("• Intermediate landing must be level (2% max cross slope)")
            notes.append("• DWS required at each grade break")
        
        return notes

# ============================================================================
# EXCEL REPORT GENERATOR
# ============================================================================

class ExcelReportGenerator:
    """Generates Excel workbook with Engineering Catalog of Specs format"""
    
    def __init__(self, conditions: SiteConditions, designs: List[RampDesign]):
        self.conditions = conditions
        self.designs = designs
        self.wb = openpyxl.Workbook()
        self.wb.remove(self.wb.active)
        
        # Define styles
        self.header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        self.header_font = Font(bold=True, color="FFFFFF", size=12)
        self.subheader_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        self.subheader_font = Font(bold=True, size=11)
        self.title_font = Font(bold=True, size=14)
        self.normal_font = Font(size=11)
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    def generate(self) -> str:
        """Generate complete Excel workbook"""
        self._create_summary_sheet()
        self._create_site_conditions_sheet()
        
        for i, design in enumerate(self.designs, 1):
            self._create_design_sheet(design, i)
        
        self._create_specifications_sheet()
        self._create_materials_sheet()
        self._create_compliance_sheet()
        
        filename = f"ADA_Ramp_Design_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        self.wb.save(filename)
        return filename
    
    def _create_summary_sheet(self):
        """Create project summary sheet"""
        ws = self.wb.create_sheet("Summary", 0)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 50
        
        # Title
        ws['A1'] = "ADA RAMP DESIGN SPECIFICATION"
        ws['A1'].font = self.title_font
        ws.merge_cells('A1:B1')
        
        ws['A2'] = "Engineering Catalog of Specifications"
        ws['A2'].font = Font(size=12, italic=True)
        ws.merge_cells('A2:B2')
        
        # Project Info
        row = 4
        ws[f'A{row}'] = "PROJECT INFORMATION"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        row += 1
        self._add_info_row(ws, row, "Project Name:", self.conditions.project_name)
        row += 1
        self._add_info_row(ws, row, "Location:", self.conditions.location)
        row += 1
        self._add_info_row(ws, row, "Project Type:", "Alteration" if self.conditions.is_alteration else "New Construction")
        row += 1
        self._add_info_row(ws, row, "Engineer:", self.conditions.engineer_name)
        row += 1
        self._add_info_row(ws, row, "Date Prepared:", self.conditions.date_prepared or datetime.now().strftime("%Y-%m-%d"))
        
        # Design Summary
        row += 2
        ws[f'A{row}'] = "DESIGN SUMMARY"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        row += 1
        ws[f'A{row}'] = "Recommended Design Options:"
        ws[f'A{row}'].font = Font(bold=True)
        
        for i, design in enumerate(self.designs, 1):
            row += 1
            status = "FEASIBLE ✓" if design.design_feasible else "REQUIRES REVIEW"
            ws[f'A{row}'] = f"{i}. {design.ramp_type.value}"
            ws[f'B{row}'] = f"Slope: {design.running_slope_percent}% | Length: {design.ramp_length_ft} ft | Cost: ${design.estimated_costs['total_estimated']:,.0f} | {status}"
    
    def _create_site_conditions_sheet(self):
        """Create site conditions details sheet"""
        ws = self.wb.create_sheet("Site Conditions", 1)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 50
        
        # Header
        self._set_header(ws, "SITE CONDITIONS ANALYSIS")
        
        row = 3
        headers = ["Parameter", "Value", "Notes"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.border = self.border
        
        row += 1
        data = [
            ("Curb Height", f"{self.conditions.curb_height_in}\"", "Standard 6-8 inches"),
            ("Sidewalk Slope", f"{self.conditions.sidewalk_slope_percent}%", "Longitudinal slope"),
            ("Existing Grade", f"{self.conditions.existing_grade_percent}%", "Adjacent road/street"),
            ("Available Space", f"{self.conditions.available_ramp_space_ft} ft", "Horizontal ramp space"),
            ("Sidewalk Width", f"{self.conditions.sidewalk_width_ft} ft", "Clear width available"),
            ("Project Type", "Alteration" if self.conditions.is_alteration else "New Construction", ""),
            ("Physical Constraints", "Yes" if self.conditions.has_physical_constraints else "No", self.conditions.constraint_description),
            ("Midblock Crossing", "Yes" if self.conditions.is_midblock_crossing else "No", ""),
            ("Yield/Stop Control", "Yes" if self.conditions.has_yield_or_stop_control else "No", "Determines cross slope requirements"),
        ]
        
        for param, value, note in data:
            ws.cell(row=row, column=1).value = param
            ws.cell(row=row, column=1).border = self.border
            ws.cell(row=row, column=2).value = value
            ws.cell(row=row, column=2).border = self.border
            ws.cell(row=row, column=3).value = note
            ws.cell(row=row, column=3).border = self.border
            row += 1
    
    def _create_design_sheet(self, design: RampDesign, sheet_num: int):
        """Create detailed design sheet for each ramp option"""
        ws = self.wb.create_sheet(f"Design {sheet_num}", sheet_num + 1)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 40
        ws.column_dimensions['C'].width = 50
        
        # Header
        title = f"DESIGN OPTION {sheet_num}: {design.ramp_type.value}"
        ws['A1'] = title
        ws['A1'].font = self.title_font
        ws.merge_cells('A1:C1')
        
        # Design Parameters
        row = 3
        ws[f'A{row}'] = "DESIGN PARAMETERS"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        row += 1
        self._add_two_col_row(ws, row, "Running Slope:", f"{design.running_slope_percent}% ({design.running_slope_ratio})")
        row += 1
        self._add_two_col_row(ws, row, "Ramp Length:", f"{design.ramp_length_ft} ft {'✓ FEASIBLE' if design.ramp_length_achievable else '✗ EXCEEDS MAXIMUM'}")
        row += 1
        self._add_two_col_row(ws, row, "Cross Slope:", f"{design.cross_slope_percent}% maximum")
        row += 1
        self._add_two_col_row(ws, row, "Flare Slope:", f"{design.flare_slope_percent}% maximum")
        
        # Landing Dimensions
        row += 2
        ws[f'A{row}'] = "LANDING DIMENSIONS"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        for key, value in design.landing_dimensions.items():
            row += 1
            self._add_two_col_row(ws, row, key.replace('_', ' ').title(), f"{value} ft")
        
        # Compliance Checklist
        row += 2
        ws[f'A{row}'] = "COMPLIANCE CHECKLIST"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        for note in design.compliance_notes:
            row += 1
            ws[f'A{row}'] = note
            ws[f'A{row}'].font = self.normal_font
            ws.merge_cells(f'A{row}:C{row}')
        
        # Cost Estimate
        row += 2
        ws[f'A{row}'] = "COST ESTIMATE"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        row += 1
        ws[f'A{row}'] = "Item"
        ws[f'B{row}'] = "Cost"
        for col in [1, 2]:
            ws.cell(row=row, column=col).font = self.header_font
            ws.cell(row=row, column=col).fill = self.header_fill
            ws.cell(row=row, column=col).border = self.border
        
        for cost_type, amount in design.estimated_costs.items():
            row += 1
            formatted_type = cost_type.replace('_', ' ').title()
            ws[f'A{row}'] = formatted_type
            ws[f'B{row}'] = amount
            ws[f'B{row}'].number_format = '$#,##0.00'
            ws.cell(row=row, column=1).border = self.border
            ws.cell(row=row, column=2).border = self.border
        
        # DWS Details
        row += 2
        ws[f'A{row}'] = "DETECTABLE WARNING SURFACES"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        dws = design.detectable_warning_surface_info
        for key, value in dws.items():
            row += 1
            if isinstance(value, dict):
                ws[f'A{row}'] = key.replace('_', ' ').title()
                for sub_key, sub_value in value.items():
                    row += 1
                    ws[f'B{row}'] = f"{sub_key.replace('_', ' ').title()}: {sub_value}"
            else:
                ws[f'A{row}'] = key.replace('_', ' ').title()
                ws[f'B{row}'] = str(value)
    
    def _create_specifications_sheet(self):
        """Create technical specifications sheet"""
        ws = self.wb.create_sheet("Technical Specs", len(self.designs) + 3)
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 50
        
        self._set_header(ws, "TECHNICAL SPECIFICATIONS")
        
        row = 3
        
        # Performance Specifications
        specs = {
            "RUNNING SLOPE": [
                ("Minimum", "5.0%", "PennDOT/USAB"),
                ("Maximum", "8.33%", "PennDOT/USAB"),
                ("Recommended", "Flattest practical", "ADA Best Practice"),
            ],
            "CROSS SLOPE": [
                ("Standard Maximum", "2.0%", "Most locations"),
                ("Midblock Crossing", "Equal to street grade", "Allowance for geometry"),
                ("No Yield/Stop Control", "5.0% maximum", "Allowance for geometry"),
            ],
            "RAMP DIMENSIONS": [
                ("Clear Width", "4.0 ft minimum", "Excluding flares"),
                ("Maximum Length", "15.0 ft", "Limits walking distance"),
                ("Flare Slope", "10.0% maximum", "Where pedestrians cross"),
            ],
            "LANDINGS": [
                ("Width", "4.0 ft minimum", "1.2m x 1.2m standard"),
                ("Length", "4.0 ft minimum", "5.0 ft if constrained at back"),
                ("Cross Slope", "2.0% maximum", "Level required for turns"),
            ],
            "SURFACES": [
                ("Texture", "Broom finish", "Perpendicular to slope"),
                ("Material", "Concrete, 4\" min", "4,000 PSI minimum"),
                ("Joint Sealing", "1/2\" expansion joint", "Flush with surface"),
            ],
            "DETECTABLE WARNING SURFACES": [
                ("Dome Base Diameter", "23-36 mm", "0.9-1.4 inches"),
                ("Dome Height", "5 mm", "0.2 inches"),
                ("Dome Spacing", "41-61 mm center-to-center", "1.6-2.4 inches"),
                ("Minimum Depth", "24 inches", "Direction of travel"),
                ("Width", "Full ramp width", "Excluding flares"),
            ],
        }
        
        for section, items in specs.items():
            ws[f'A{row}'] = section
            ws[f'A{row}'].font = self.subheader_font
            ws[f'A{row}'].fill = self.subheader_fill
            ws.merge_cells(f'A{row}:C{row}')
            row += 1
            
            for item, value, note in items:
                ws[f'A{row}'] = item
                ws[f'B{row}'] = value
                ws[f'C{row}'] = note
                for col in [1, 2, 3]:
                    ws.cell(row=row, column=col).border = self.border
                row += 1
            
            row += 1
    
    def _create_materials_sheet(self):
        """Create materials and cost sheet"""
        ws = self.wb.create_sheet("Materials", len(self.designs) + 4)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 20
        ws.column_dimensions['D'].width = 40
        
        self._set_header(ws, "MATERIALS & COST ANALYSIS")
        
        row = 3
        
        # Concrete Specifications
        ws[f'A{row}'] = "CONCRETE SPECIFICATIONS"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        row += 1
        
        concrete_specs = [
            ("Thickness", "4 inches", "Minimum for ramp"),
            ("Strength", "4,000 PSI", "Minimum compressive strength"),
            ("Finish", "Broom or Light Trowel", "Slip resistance"),
            ("Color", "Standard Gray", "Or as specified"),
            ("Cost per SF", "$85-$95", "Installation included"),
        ]
        
        for spec, value, note in concrete_specs:
            ws[f'A{row}'] = spec
            ws[f'B{row}'] = value
            ws[f'C{row}'] = note
            row += 1
        
        # DWS Materials
        row += 2
        ws[f'A{row}'] = "DETECTABLE WARNING SURFACE MATERIALS"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        row += 1
        headers = ["Material Type", "Cost per 8 SF", "Durability", "Notes"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.border = self.border
        
        row += 1
        dws_materials = [
            ("Concrete Pavers", "$48-$80", "High", "Cost-effective, durable"),
            ("Brick Pavers", "$128", "Medium", "Aesthetic appeal"),
            ("Polymer Composite", "$120-$200", "High", "Various colors"),
            ("Stainless Steel", "$240+", "Very High", "Premium option"),
        ]
        
        for material, cost, durability, notes in dws_materials:
            ws[f'A{row}'] = material
            ws[f'B{row}'] = cost
            ws[f'C{row}'] = durability
            ws[f'D{row}'] = notes
            for col in [1, 2, 3, 4]:
                ws.cell(row=row, column=col).border = self.border
            row += 1
        
        # Cost Comparison
        row += 2
        ws[f'A{row}'] = "COST COMPARISON - ALL DESIGN OPTIONS"
        ws[f'A{row}'].font = self.subheader_font
        ws[f'A{row}'].fill = self.subheader_fill
        
        row += 1
        headers = ["Design Option", "Ramp Construction", "DWS", "Site Prep", "Contingency", "Total"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.border = self.border
        
        row += 1
        for i, design in enumerate(self.designs, 1):
            ws[f'A{row}'] = f"Option {i}: {design.ramp_type.value}"
            ws[f'B{row}'] = design.estimated_costs['ramp_construction']
            ws[f'B{row}'].number_format = '$#,##0.00'
            ws[f'C{row}'] = design.estimated_costs['detectable_warning_surfaces']
            ws[f'C{row}'].number_format = '$#,##0.00'
            ws[f'D{row}'] = design.estimated_costs['site_preparation']
            ws[f'D{row}'].number_format = '$#,##0.00'
            ws[f'E{row}'] = design.estimated_costs['contingency_20_percent']
            ws[f'E{row}'].number_format = '$#,##0.00'
            ws[f'F{row}'] = design.estimated_costs['total_estimated']
            ws[f'F{row}'].number_format = '$#,##0.00'
            for col in [1, 2, 3, 4, 5, 6]:
                ws.cell(row=row, column=col).border = self.border
            row += 1
    
    def _create_compliance_sheet(self):
        """Create compliance and safety sheet"""
        ws = self.wb.create_sheet("Compliance", len(self.designs) + 5)
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 60
        
        self._set_header(ws, "COMPLIANCE & SAFETY REQUIREMENTS")
        
        row = 3
        
        compliance_items = {
            "ADA REQUIREMENTS": [
                "Americans with Disabilities Act (42 U.S.C. §12101 et seq.)",
                "Section 504 of the Rehabilitation Act",
                "Architectural Barriers Act",
            ],
            "FEDERAL GUIDELINES": [
                "USAB Proposed Guidelines for Pedestrian Facilities (July 2011)",
                "2004 ADA and ABA Accessibility Guidelines",
                "Manual on Uniform Traffic Control Devices (MUTCD) 2009",
            ],
            "STATE STANDARDS": [
                "PennDOT Publication 655: Pedestrian Facilities Pocket Guide",
                "PennDOT Publication 408: Road and Bridge Specifications",
                "PA Code § 704 Accessibility Standards",
            ],
            "CONSTRUCTION STANDARDS": [
                "PennDOT Section 350: Earthwork",
                "PennDOT Section 409: Pavement",
                "PennDOT Section 630: Incidental Concrete",
                "PennDOT Section 676: Curb and Gutter",
                "PennDOT Section 695: Misc. Concrete",
            ],
            "INSPECTION REQUIREMENTS": [
                "All slopes verified with 4.0\" maximum digital display level",
                "Grade breaks must be flush (no vertical discontinuities > 0.5\")",
                "Surface texture must be perpendicular to ramp slope",
                "Joint sealing must be flush with adjacent surfaces",
                "DWS dome sizing and spacing verified",
            ],
        }
        
        for section, items in compliance_items.items():
            ws[f'A{row}'] = section
            ws[f'A{row}'].font = self.subheader_font
            ws[f'A{row}'].fill = self.subheader_fill
            ws.merge_cells(f'A{row}:B{row}')
            row += 1
            
            for item in items:
                ws[f'B{row}'] = item
                ws[f'B{row}'].alignment = Alignment(wrap_text=True, vertical='top')
                row += 1
            
            row += 1
    
    def _add_info_row(self, ws, row: int, label: str, value: str):
        """Add information row with label and value"""
        ws[f'A{row}'] = label
        ws[f'B{row}'] = value
        ws[f'A{row}'].font = Font(bold=True)
    
    def _add_two_col_row(self, ws, row: int, label: str, value: str):
        """Add two-column row"""
        ws[f'A{row}'] = label
        ws[f'B{row}'] = value
        ws[f'A{row}'].font = Font(bold=True)
        ws.merge_cells(f'B{row}:C{row}')
    
    def _set_header(self, ws, title: str):
        """Set worksheet header"""
        ws['A1'] = title
        ws['A1'].font = self.title_font
        ws.merge_cells('A1:C1')

# ============================================================================
# TEXT REPORT GENERATOR
# ============================================================================

class TextReportGenerator:
    """Generates text report"""
    
    @staticmethod
    def generate(conditions: SiteConditions, designs: List[RampDesign]) -> str:
        """Generate text report"""
        report = []
        report.append("=" * 80)
        report.append("ADA RAMP DESIGN REPORT")
        report.append("=" * 80)
        report.append("")
        
        report.append(f"Project: {conditions.project_name}")
        report.append(f"Location: {conditions.location}")
        report.append(f"Date: {conditions.date_prepared or datetime.now().strftime('%Y-%m-%d')}")
        report.append("")
        
        for i, design in enumerate(designs, 1):
            report.append(f"\n{'='*80}")
            report.append(f"OPTION {i}: {design.ramp_type.value}")
            report.append(f"{'='*80}")
            report.append(f"Slope: {design.running_slope_percent}% ({design.running_slope_ratio})")
            report.append(f"Length: {design.ramp_length_ft} ft")
            report.append(f"Total Cost: ${design.estimated_costs['total_estimated']:,.2f}")
        
        return "\n".join(report)

# ============================================================================
# MAIN WORKFLOW
# ============================================================================

def ada_ramp_design_workflow():
    """Main workflow with Excel export"""
    
    print("\n" + "=" * 80)
    print("ADA RAMP DESIGN WORKFLOW - COMPLETE")
    print("=" * 80)
    print()
    
    # Gather input
    print("STEP 1: PROJECT INFORMATION")
    print("-" * 80)
    
    try:
        project_name = input("Project Name: ").strip() or "ADA Ramp Project"
        location = input("Location: ").strip() or "Not Specified"
        engineer_name = input("Engineer Name: ").strip() or "To Be Determined"
        
        print("\nSTEP 2: SITE CONDITIONS")
        print("-" * 80)
        
        curb_height_in = float(input("Curb height (inches) [typical 6-8]: "))
        sidewalk_slope_pct = float(input("Sidewalk longitudinal slope (%): "))
        existing_grade_pct = float(input("Adjacent road/street grade (%): "))
        available_space_ft = float(input("Available horizontal space for ramp (feet): "))
        sidewalk_width_ft = float(input("Sidewalk width (feet): "))
        
        is_alteration = input("Is this an alteration project? (y/n): ").lower() == 'y'
        has_constraints = input("Are there physical constraints? (y/n): ").lower() == 'y'
        constraint_desc = ""
        if has_constraints:
            constraint_desc = input("Describe constraints: ")
        
        is_midblock = input("Is this a midblock pedestrian crossing? (y/n): ").lower() == 'y'
        has_control = input("Does intersection have yield/stop control? (y/n) [default=yes]: ")
        has_control = has_control.lower() != 'n' if has_control else True
        
    except ValueError:
        print("Using default example conditions...")
        project_name = "Example ADA Ramp"
        location = "Downtown District"
        engineer_name = "Project Engineer"
        curb_height_in = 6.0
        sidewalk_slope_pct = 2.5
        existing_grade_pct = -1.5
        available_space_ft = 12.0
        sidewalk_width_ft = 5.0
        is_alteration = False
        has_constraints = False
        constraint_desc = ""
        is_midblock = False
        has_control = True
    
    conditions = SiteConditions(
        project_name=project_name,
        location=location,
        engineer_name=engineer_name,
        curb_height_in=curb_height_in,
        sidewalk_slope_percent=sidewalk_slope_pct,
        existing_grade_percent=existing_grade_pct,
        available_ramp_space_ft=available_space_ft,
        sidewalk_width_ft=sidewalk_width_ft,
        is_alteration=is_alteration,
        has_physical_constraints=has_constraints,
        constraint_description=constraint_desc,
        is_midblock_crossing=is_midblock,
        has_yield_or_stop_control=has_control,
        date_prepared=datetime.now().strftime("%Y-%m-%d")
    )
    
    print("\n✓ Site conditions recorded\n")
    
    # Design analysis
    print("STEP 3: DESIGN ANALYSIS")
    print("-" * 80)
    
    engine = RampDesignEngine()
    constraints = engine.analyze_site(conditions)
    
    if constraints:
        for constraint in constraints:
            print(f"\n⚠ {constraint.constraint_type}")
            print(f"  {constraint.description}")
    else:
        print("✓ No significant constraints identified")
    
    # Generate designs
    print("\n\nSTEP 4: GENERATING DESIGNS")
    print("-" * 80)
    
    recommended_types = engine.recommend_ramp_type(conditions)
    designs = []
    for rtype in recommended_types:
        design = engine.design_ramp(conditions, rtype)
        designs.append(design)
        status = "✓ FEASIBLE" if design.design_feasible else "⚠ REVIEW REQUIRED"
        print(f"\n{rtype.value}")
        print(f"  Slope: {design.running_slope_percent}%")
        print(f"  Length: {design.ramp_length_ft} ft")
        print(f"  Cost: ${design.estimated_costs['total_estimated']:,.0f}")
        print(f"  Status: {status}")
    
    # Generate Excel report
    print("\n\nSTEP 5: GENERATING EXCEL REPORT")
    print("-" * 80)
    
    excel_gen = ExcelReportGenerator(conditions, designs)
    excel_filename = excel_gen.generate()
    print(f"✓ Excel file created: {excel_filename}")
    
    # Generate text report
    print("\n\nSTEP 6: GENERATING TEXT REPORT")
    print("-" * 80)
    
    text_report = TextReportGenerator.generate(conditions, designs)
    text_filename = f"ADA_Ramp_Design_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    with open(text_filename, 'w') as f:
        f.write(text_report)
    print(f"✓ Text report created: {text_filename}")
    
    print("\n" + "=" * 80)
    print("✓ DESIGN WORKFLOW COMPLETE")
    print("=" * 80)
    print(f"\nFiles generated:")
    print(f"  1. {excel_filename}")
    print(f"  2. {text_filename}")
    
    return conditions, designs, excel_filename, text_filename

# ============================================================================
# ENTRY POINT
# ============================================================================

if __name__ == "__main__":
    try:
        ada_ramp_design_workflow()
    except ImportError:
        print("Error: openpyxl library not found")
        print("Install it with: pip install openpyxl")
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()