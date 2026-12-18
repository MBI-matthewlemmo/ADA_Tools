"""
ADA RAMP DESIGN SPECIFICATION SYSTEM
Professional tool for transportation engineers and interns
Generates comprehensive Excel specifications per PennDOT 655 & USAB Guidelines

Author: Transportation Engineering Team
Version: 2.0 (Complete)
Last Updated: April 2025
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from enum import Enum
from dataclasses import dataclass
from typing import Optional, List, Dict, Tuple
import math
from datetime import datetime
import os

# ============================================================================
# CONSTANTS & ENUMS (From Knowledge Base)
# ============================================================================

class RampType(Enum):
    """Ramp type classifications per PennDOT 655"""
    PERPENDICULAR = "Type 1: Perpendicular Curb Ramp"
    PARALLEL = "Type 4: Parallel Curb Ramp"
    TYPE_6 = "Type 6: Parallel with Intermediate Landing"
    BLENDED = "Blended Transition"
    COMBINATION = "Combination (Parallel + Perpendicular)"

class ClimateRegion(Enum):
    """Climate regions affect material selection and maintenance"""
    FREEZE_THAW = "Freeze-Thaw (Northern US, >4000 ft elevation)"
    HOT_ARID = "Hot/Arid (Southwest US)"
    WET_HUMID = "Wet/Humid (Southeast, Pacific Northwest)"
    COASTAL = "Coastal (Salt Spray)"
    MILD = "Mild Climate"

class DWSMaterial(Enum):
    """Detectable Warning Surface material options"""
    CONCRETE_PAVER = ("Concrete Pavers", 48, 80, 15)  # (name, min_cost, max_cost, lifespan_years)
    BRICK_PAVER = ("Brick Pavers", 128, 128, 20)
    POLYMER = ("Polymer/Composite", 120, 200, 25)
    STAINLESS = ("Stainless Steel", 240, 300, 35)

# Slope Requirements (from Knowledge Base)
SLOPE_REQUIREMENTS = {
    "min_running": 5.0,
    "max_running": 8.33,
    "max_cross_standard": 2.0,
    "max_cross_midblock": None,  # = street grade
    "max_cross_no_control": 5.0,
    "max_flare": 10.0,
    "max_counter": 5.0,
    "max_blended": 5.0,
    "max_landing": 2.0,
}

# Dimension Requirements (from Knowledge Base)
DIMENSION_REQUIREMENTS = {
    "min_clear_width_ft": 4.0,
    "max_ramp_length_ft": 15.0,
    "min_landing_width_ft": 4.0,
    "min_landing_length_ft": 4.0,
    "min_landing_length_constrained_ft": 5.0,
    "min_clear_space_ft": 4.0,
}

# DWS Specifications (from Knowledge Base)
DWS_SPECS = {
    "dome_diameter_min_mm": 23,
    "dome_diameter_max_mm": 36,
    "dome_height_mm": 5.0,
    "dome_spacing_min_mm": 41,
    "dome_spacing_max_mm": 61,
    "min_depth_in": 24,
    "typical_area_sqft": 8,
}

# Cost Benchmarks (2024)
COST_BENCHMARKS = {
    "simple_per_ft": 250,
    "standard_per_ft": 300,
    "complex_per_ft": 500,
    "site_prep_percent": 0.15,
    "utility_work_percent": 0.08,
    "contingency_percent": 0.20,
}

# ============================================================================
# DATA CLASSES
# ============================================================================

@dataclass
class SiteConditions:
    """Input parameters from site investigation"""
    project_name: str
    location: str
    engineer_name: str
    curb_height_in: float  # typical 6-8"
    sidewalk_slope_percent: float  # longitudinal
    existing_grade_percent: float  # adjacent street
    available_space_ft: float
    sidewalk_width_ft: float
    is_alteration: bool
    has_constraints: bool
    constraint_description: str
    is_midblock: bool
    has_yield_or_stop: bool
    climate_region: ClimateRegion
    date_prepared: str

@dataclass
class RampDesign:
    """Calculated ramp design output"""
    ramp_type: RampType
    slope_percent: float
    slope_ratio: str
    ramp_length_ft: float
    length_feasible: bool
    landing_width_ft: float
    landing_length_ft: float
    flare_slope_percent: float
    cross_slope_percent: float
    design_feasible: bool
    compliance_notes: List[str]
    cost_estimate: Dict[str, float]
    dws_area_sqft: float
    dws_material_recommended: str
    construction_notes: List[str]
    field_check_items: List[str]
    maintenance_schedule: List[str]

# ============================================================================
# CORE CALCULATION ENGINE
# ============================================================================

class RampCalculator:
    """Performs all ramp design calculations"""
    
    @staticmethod
    def calculate_ramp_length(curb_height_in: float, slope_percent: float, 
                              existing_grade: float) -> float:
        """
        Calculate required ramp length given height and slope.
        
        Args:
            curb_height_in: Curb height in inches
            slope_percent: Design slope percentage
            existing_grade: Adjacent grade percentage
            
        Returns:
            Required ramp length in feet
        """
        curb_height_ft = curb_height_in / 12
        slope_diff = (slope_percent - existing_grade) / 100
        
        if slope_diff <= 0:
            return float('inf')
        
        ramp_length = curb_height_ft / slope_diff
        return round(ramp_length, 2)
    
    @staticmethod
    def percent_to_ratio(percent: float) -> str:
        """Convert slope percentage to ratio format (e.g., 8.33% = 1:12)"""
        if percent == 0:
            return "1:∞ (Level)"
        ratio = 100 / percent
        return f"1:{ratio:.1f}"
    
    @staticmethod
    def validate_slope(slope: float) -> bool:
        """Verify slope is within 5-8.33% range"""
        return SLOPE_REQUIREMENTS["min_running"] <= slope <= SLOPE_REQUIREMENTS["max_running"]
    
    @staticmethod
    def determine_cross_slope(is_midblock: bool, has_control: bool, 
                              existing_grade: float) -> Tuple[float, str]:
        """
        Determine correct cross slope based on crossing type.
        From Knowledge Base: Cross slope is context-dependent
        
        Returns:
            (cross_slope_percent, reason)
        """
        if is_midblock:
            return (existing_grade, "Midblock crossing (USAB allows = street grade)")
        elif not has_control:
            return (min(5.0, existing_grade), "No yield/stop control (USAB allows 5% max)")
        else:
            return (2.0, "Standard intersection (2% max)")
    
    @staticmethod
    def calculate_landing_dimensions(ramp_type: RampType, 
                                     is_constrained: bool) -> Dict[str, float]:
        """Determine landing dimensions per PennDOT 655"""
        base_width = 4.0
        base_length = 5.0 if is_constrained else 4.0
        
        return {
            "width_ft": base_width,
            "length_ft": base_length,
            "area_sqft": base_width * base_length,
        }
    
    @staticmethod
    def calculate_dws_area(ramp_length_ft: float, ramp_width_ft: float = 4.0) -> float:
        """
        Calculate detectable warning surface area.
        DWS depth is 24" (2 ft) minimum in direction of travel
        """
        dws_depth_ft = 2.0
        dws_area = ramp_width_ft * dws_depth_ft
        return max(dws_area, 8.0)  # Minimum 8 sq ft typical


class RampDesignEngine:
    """Main design logic and recommendations"""
    
    def __init__(self):
        self.calculator = RampCalculator()
    
    def analyze_site(self, conditions: SiteConditions) -> List[str]:
        """Analyze site for constraints and generate warnings"""
        warnings = []
        
        if conditions.available_space_ft < 4.5:
            warnings.append("⚠️  LIMITED SPACE: Available space <4.5 ft - Type 6 ramp may be only option")
        
        if conditions.sidewalk_width_ft < 3.7:
            warnings.append("⚠️  NARROW SIDEWALK: Width <3.7 ft - Cannot use perpendicular ramp")
        
        if conditions.has_constraints:
            warnings.append(f"⚠️  CONSTRAINT NOTED: {conditions.constraint_description}")
        
        if abs(conditions.existing_grade_percent) > 3.0:
            warnings.append("⚠️  STEEP GRADE: Adjacent grade >3% may require intersection tabling for compliance")
        
        return warnings
    
    def recommend_ramp_types(self, conditions: SiteConditions) -> List[RampType]:
        """Recommend appropriate ramp types based on site conditions"""
        recommendations = []
        
        # Type 1: Perpendicular (most common, best for users)
        if (conditions.sidewalk_width_ft >= 3.7 and 
            conditions.available_space_ft >= 6.0):
            recommendations.append(RampType.PERPENDICULAR)
        
        # Type 4: Parallel (good for narrow spaces)
        if conditions.sidewalk_width_ft >= 1.2:
            recommendations.append(RampType.PARALLEL)
        
        # Type 6: Multi-landing (very constrained spaces)
        if (conditions.sidewalk_width_ft >= 1.2 and 
            conditions.available_space_ft < 4.5):
            recommendations.append(RampType.TYPE_6)
        
        # Blended Transition (low grade changes)
        if (conditions.available_space_ft >= 4.5 and 
            conditions.existing_grade_percent <= 5.0):
            recommendations.append(RampType.BLENDED)
        
        # Return at least one option
        return recommendations if recommendations else [RampType.PARALLEL]
    
    def design_ramp(self, conditions: SiteConditions, 
                   ramp_type: RampType) -> RampDesign:
        """Generate detailed design for given ramp type"""
        
        # Calculate optimal slope (flattest practical)
        slope = self._determine_slope(
            conditions.curb_height_in,
            conditions.existing_grade_percent,
            conditions.available_space_ft,
            ramp_type
        )
        
        # Calculate ramp length
        ramp_length = self.calculator.calculate_ramp_length(
            conditions.curb_height_in,
            slope,
            conditions.existing_grade_percent
        )
        
        # Check feasibility
        length_ok = ramp_length <= DIMENSION_REQUIREMENTS["max_ramp_length_ft"]
        
        # Landing dimensions
        is_constrained = (conditions.sidewalk_width_ft < 4.0 or 
                         conditions.available_space_ft < 6.0)
        landing = self.calculator.calculate_landing_dimensions(ramp_type, is_constrained)
        
        # Cross slope per context
        cross_slope, cross_reason = self.calculator.determine_cross_slope(
            conditions.is_midblock,
            conditions.has_yield_or_stop,
            conditions.existing_grade_percent
        )
        
        # DWS area
        dws_area = self.calculator.calculate_dws_area(ramp_length)
        
        # Estimate costs
        costs = self._estimate_costs(ramp_type, ramp_length, dws_area, conditions.climate_region)
        
        # Generate compliance notes
        compliance = self._generate_compliance_notes(slope, ramp_length, length_ok, cross_slope, cross_reason)
        
        # Construction notes per ramp type
        construction = self._construction_notes(ramp_type, conditions)
        
        # Field verification items
        field_checks = self._field_verification_checklist(ramp_type)
        
        # Maintenance schedule
        maintenance = self._maintenance_schedule(conditions.climate_region)
        
        return RampDesign(
            ramp_type=ramp_type,
            slope_percent=slope,
            slope_ratio=self.calculator.percent_to_ratio(slope),
            ramp_length_ft=ramp_length,
            length_feasible=length_ok,
            landing_width_ft=landing["width_ft"],
            landing_length_ft=landing["length_ft"],
            flare_slope_percent=SLOPE_REQUIREMENTS["max_flare"],
            cross_slope_percent=cross_slope,
            design_feasible=length_ok and self.calculator.validate_slope(slope),
            compliance_notes=compliance,
            cost_estimate=costs,
            dws_area_sqft=dws_area,
            dws_material_recommended=self._recommend_dws_material(conditions.climate_region),
            construction_notes=construction,
            field_check_items=field_checks,
            maintenance_schedule=maintenance,
        )
    
    def _determine_slope(self, curb_height_in: float, existing_grade: float,
                        available_space_ft: float, ramp_type: RampType) -> float:
        """Try slopes from flattest to steepest, return first that fits"""
        slopes_to_try = [5.0, 5.5, 6.0, 6.67, 7.5, 8.33]
        
        for slope in slopes_to_try:
            length = self.calculator.calculate_ramp_length(curb_height_in, slope, existing_grade)
            if length <= DIMENSION_REQUIREMENTS["max_ramp_length_ft"]:
                if length <= available_space_ft or ramp_type == RampType.TYPE_6:
                    return slope
        
        return SLOPE_REQUIREMENTS["max_running"]
    
    def _estimate_costs(self, ramp_type: RampType, ramp_length: float,
                       dws_area: float, climate: ClimateRegion) -> Dict[str, float]:
        """Estimate construction costs per Knowledge Base benchmarks"""
        
        # Determine complexity
        if ramp_length < 6:
            base_cost_per_ft = COST_BENCHMARKS["simple_per_ft"]
        elif ramp_length < 10:
            base_cost_per_ft = COST_BENCHMARKS["standard_per_ft"]
        else:
            base_cost_per_ft = COST_BENCHMARKS["complex_per_ft"]
        
        # Ramp concrete cost
        ramp_sqft = ramp_length * 4.0
        ramp_cost = ramp_sqft * (base_cost_per_ft / 4.0)
        
        # DWS cost (material average)
        dws_material_cost = dws_area * 150  # Average $150/sq ft
        
        # Site prep (15% of ramp)
        site_prep = ramp_cost * COST_BENCHMARKS["site_prep_percent"]
        
        # Climate adjustments per Knowledge Base
        climate_adjustment = {
            ClimateRegion.FREEZE_THAW: 1.18,
            ClimateRegion.HOT_ARID: 1.20,
            ClimateRegion.WET_HUMID: 1.25,
            ClimateRegion.COASTAL: 1.30,
            ClimateRegion.MILD: 1.0,
        }
        adjustment = climate_adjustment.get(climate, 1.0)
        
        subtotal = (ramp_cost + dws_material_cost + site_prep) * adjustment
        contingency = subtotal * COST_BENCHMARKS["contingency_percent"]
        total = subtotal + contingency
        
        return {
            "ramp_construction": round(ramp_cost * adjustment, 2),
            "detectable_warning_surfaces": round(dws_material_cost, 2),
            "site_preparation": round(site_prep * adjustment, 2),
            "subtotal": round(subtotal, 2),
            "contingency_20_percent": round(contingency, 2),
            "total_estimated": round(total, 2),
        }
    
    def _recommend_dws_material(self, climate: ClimateRegion) -> str:
        """Recommend DWS material based on climate per Knowledge Base"""
        recommendations = {
            ClimateRegion.FREEZE_THAW: "Polymer/Composite or Stainless Steel (freeze-thaw durability)",
            ClimateRegion.HOT_ARID: "Brick Pavers or Stainless Steel (UV resistance)",
            ClimateRegion.WET_HUMID: "Polymer/Composite or Stainless Steel (algae/moisture resistant)",
            ClimateRegion.COASTAL: "Stainless Steel (salt spray resistance)",
            ClimateRegion.MILD: "Concrete Pavers (cost-effective, adequate durability)",
        }
        return recommendations.get(climate, "Concrete Pavers (standard)")
    
    def _generate_compliance_notes(self, slope: float, ramp_length: float,
                                   length_ok: bool, cross_slope: float,
                                   cross_reason: str) -> List[str]:
        """Generate compliance verification checklist"""
        notes = []
        
        if self.calculator.validate_slope(slope):
            notes.append(f"✓ Running slope {slope}% is within 5-8.33% range")
        else:
            notes.append(f"✗ FAIL: Running slope {slope}% exceeds 8.33% maximum")
        
        if length_ok:
            notes.append(f"✓ Ramp length {ramp_length} ft is within 15 ft maximum")
        else:
            notes.append(f"✗ FAIL: Ramp length {ramp_length} ft exceeds 15 ft maximum")
        
        notes.append(f"✓ Cross slope {cross_slope}% - {cross_reason}")
        notes.append(f"✓ Landing slope ≤ 2% maximum required")
        notes.append(f"✓ DWS (truncated domes) required - minimum 24\" depth in direction of travel")
        notes.append(f"✓ Vertical discontinuities must be ≤ 6mm (ideal) or ≤ 13mm (beveled)")
        notes.append(f"✓ 4'×4' clear space required beyond grade break")
        notes.append(f"✓ Flared sides ≤ 10% slope maximum where pedestrians cross")
        
        return notes
    
    def _construction_notes(self, ramp_type: RampType, 
                           conditions: SiteConditions) -> List[str]:
        """Generate construction-specific recommendations"""
        notes = [f"Type: {ramp_type.value}"]
        
        if ramp_type == RampType.PERPENDICULAR:
            notes.append("• Ramp runs perpendicular to curb (90 degrees)")
            notes.append("• Level turning space required at top (4'×4')")
            notes.append("• Flared sides required where pedestrians cross")
        elif ramp_type == RampType.PARALLEL:
            notes.append("• Ramp runs parallel to sidewalk direction")
            notes.append("• Level turning space at street level (bottom)")
            notes.append("• No flared sides needed")
        elif ramp_type == RampType.TYPE_6:
            notes.append("• Multiple landings required - each must be level (2% max)")
            notes.append("• DWS required at each grade break")
            notes.append("• Coordinate with utilities for intermediate landing location")
        
        notes.append("• Use 4\" concrete minimum, 4000 PSI strength")
        notes.append("• Apply broom finish perpendicular to slope (slip resistance)")
        notes.append("• Grade breaks must be flush (≤ 6mm discontinuity)")
        notes.append("• Use flexible polyurethane for expansion joints (reseal every 5-7 years)")
        
        if conditions.climate_region == ClimateRegion.FREEZE_THAW:
            notes.append("• Specify 6-8% air entrainment in concrete (freeze-thaw protection)")
            notes.append("• Plan drainage to prevent water pooling (refreeze hazard)")
        
        if conditions.has_constraints:
            notes.append(f"• Site constraint: {conditions.constraint_description}")
            notes.append("• Design to maximum extent practicable per USAB guidelines")
        
        return notes
    
    def _field_verification_checklist(self, ramp_type: RampType) -> List[str]:
        """Checklist for field inspection during/after construction"""
        checklist = [
            "BEFORE CONSTRUCTION:",
            "☐ Curb height measured and recorded (±0.1\")",
            "☐ Sidewalk slope measured with level or transit",
            "☐ Existing grade measured from survey",
            "☐ Available space confirmed at multiple points",
            "☐ Utilities located and marked (call 811)",
            "☐ Drainage evaluated",
            "☐ Baseline photos taken",
            "",
            "DURING CONSTRUCTION:",
            "☐ Survey stakes set per design elevations",
            "☐ Ramp slope verified mid-construction (top, middle, bottom)",
            "☐ Landing dimensions checked (measure width and length)",
            "☐ Landing slope verified ≤ 2%",
            "☐ Cross slope verified with level",
            "☐ Subgrade compaction verified (critical!)",
            "☐ Surface texture applied perpendicular to slope",
            "☐ Grade breaks checked for flush alignment",
            "",
            "BEFORE FINAL ACCEPTANCE:",
            "☐ Ramp slope verified with digital level (3 locations)",
            "☐ Ramp length measured end-to-end",
            "☐ Landing slope verified ≤ 2% with level",
            "☐ Cross slope verified with level",
            "☐ Vertical discontinuities measured (≤ 6mm ideal, max 13mm)",
            "☐ Clear space verified 4'×4' beyond grade break",
            "☐ DWS dome size verified (23-36mm diameter)",
            "☐ DWS spacing verified (41-61mm center-to-center)",
            "☐ DWS depth verified (24\" minimum in travel direction)",
            "☐ DWS contrast verified (light-on-dark or dark-on-light)",
            "☐ Surface slip resistance tested (wet rubber pad test)",
            "☐ No trip hazards identified",
            "☐ Expansion joints sealed",
            "☐ As-built survey completed",
            "☐ Photos of completed ramp documented",
        ]
        return checklist
    
    def _maintenance_schedule(self, climate: ClimateRegion) -> List[str]:
        """Generate climate-specific maintenance schedule"""
        schedule = [
            "ANNUAL MAINTENANCE (per ramp):",
            "• Spring: Pressure wash, inspect for freeze-thaw damage",
            "• Summer: Monitor for algae/moss growth",
            "• Fall: Clear drainage areas, reseal joints if needed",
            "• Winter: Snow/ice removal (careful not to damage)",
            "",
            "RECURRING MAINTENANCE:",
            "• Every 5-7 years: Reseal expansion joints ($200-400)",
            "• Every 10-12 years: Address any spalling or cracking",
            "• Every 15-20 years: Consider DWS replacement",
            "• Every 25+ years: Major ramp replacement evaluation",
        ]
        
        if climate == ClimateRegion.FREEZE_THAW:
            schedule.append("")
            schedule.append("FREEZE-THAW SPECIFIC:")
            schedule.append("• Monthly pressure wash to remove salt residue")
            schedule.append("• Monitor for spalling/scaling damage")
            schedule.append("• Resurfacing may be needed every 8-10 years")
        elif climate == ClimateRegion.WET_HUMID:
            schedule.append("")
            schedule.append("WET/HUMID SPECIFIC:")
            schedule.append("• Monthly pressure wash for algae/moss control")
            schedule.append("• Quarterly algae-preventive treatments")
            schedule.append("• Ensure drainage system clear and functioning")
        elif climate == ClimateRegion.COASTAL:
            schedule.append("")
            schedule.append("COASTAL SPECIFIC:")
            schedule.append("• Quarterly pressure wash to remove salt spray")
            schedule.append("• Freshwater rinse after pressure washing")
            schedule.append("• Monitor for corrosion of reinforcing steel")
        
        return schedule


# ============================================================================
# EXCEL WORKBOOK GENERATOR (Professional Format)
# ============================================================================

class ExcelReportGenerator:
    """Generates comprehensive Excel workbook in Engineering Catalog format"""
    
    def __init__(self, conditions: SiteConditions, designs: List[RampDesign]):
        self.conditions = conditions
        self.designs = designs
        self.wb = openpyxl.Workbook()
        self.wb.remove(self.wb.active)
        
        # Color scheme
        self.colors = {
            'header': '366092',      # Dark blue
            'subheader': 'D9E1F2',   # Light blue
            'input': 'FFF2CC',       # Light yellow
            'output': 'E2EFDA',      # Light green
            'warning': 'FCE4D6',     # Light orange
            'pass': '70AD47',        # Green
            'fail': 'FF6B6B',        # Red
        }
        
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    def generate(self) -> str:
        """Generate complete workbook and return filename"""
        print("\n" + "="*70)
        print("GENERATING EXCEL WORKBOOK")
        print("="*70)
        
        self._create_cover_sheet()
        print("✓ Cover sheet created")
        
        self._create_site_conditions_sheet()
        print("✓ Site conditions sheet created")
        
        for i, design in enumerate(self.designs, 1):
            self._create_design_sheet(design, i)
            print(f"✓ Design option {i} ({design.ramp_type.value}) created")
        
        self._create_specifications_sheet()
        print("✓ Technical specifications sheet created")
        
        self._create_materials_sheet()
        print("✓ Materials & costs sheet created")
        
        self._create_compliance_sheet()
        print("✓ Compliance checklist created")
        
        self._create_field_verification_sheet()
        print("✓ Field verification checklist created")
        
        self._create_maintenance_sheet()
        print("✓ Maintenance schedule created")
        
        self._create_reference_sheet()
        print("✓ Standards reference created")
        
        filename = f"ADA_Ramp_Design_{self.conditions.project_name.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        self.wb.save(filename)
        
        print(f"\n✓ Workbook saved: {filename}")
        print(f"✓ Location: {os.path.abspath(filename)}")
        return filename
    
    def _set_header(self, ws, title: str, row: int = 1):
        """Set sheet header with title"""
        ws[f'A{row}'] = title
        ws[f'A{row}'].font = Font(bold=True, size=14, color="FFFFFF")
        ws[f'A{row}'].fill = PatternFill(start_color=self.colors['header'], 
                                        end_color=self.colors['header'], 
                                        fill_type="solid")
        ws.merge_cells(f'A{row}:F{row}')
        ws.row_dimensions[row].height = 25
    
    def _set_subheader(self, ws, text: str, row: int):
        """Set subheader"""
        ws[f'A{row}'] = text
        ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
        ws[f'A{row}'].fill = PatternFill(start_color=self.colors['subheader'], 
                                        end_color=self.colors['subheader'], 
                                        fill_type="solid")
        ws.merge_cells(f'A{row}:F{row}')
    
    def _create_cover_sheet(self):
        """Create professional cover/summary sheet"""
        ws = self.wb.create_sheet("00_COVER", 0)
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 50
        
        row = 1
        self._set_header(ws, "ADA RAMP DESIGN SPECIFICATION", row)
        
        row = 3
        ws[f'A{row}'] = "Engineering Catalog of Specifications"
        ws[f'A{row}'].font = Font(size=12, italic=True, bold=True)
        ws.merge_cells(f'A{row}:B{row}')
        
        row = 5
        self._set_subheader(ws, "PROJECT INFORMATION", row)
        
        row = 6
        project_info = [
            ("Project Name:", self.conditions.project_name),
            ("Location:", self.conditions.location),
            ("Engineer:", self.conditions.engineer_name),
            ("Date Prepared:", self.conditions.date_prepared),
            ("Climate Region:", self.conditions.climate_region.value),
            ("Project Type:", "Alteration" if self.conditions.is_alteration else "New Construction"),
        ]
        
        for label, value in project_info:
            ws[f'A{row}'] = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = value
            ws[f'B{row}'].alignment = Alignment(wrap_text=True)
            row += 1
        
        row += 1
        self._set_subheader(ws, "DESIGN SUMMARY", row)
        
        row += 1
        ws[f'A{row}'] = "Design Option"
        ws[f'B{row}'] = "Slope"
        ws[f'C{row}'] = "Length"
        ws[f'D{row}'] = "Total Cost"
        ws[f'E{row}'] = "Status"
        
        for col in ['A', 'B', 'C', 'D', 'E']:
            ws[f'{col}{row}'].font = Font(bold=True, color="FFFFFF")
            ws[f'{col}{row}'].fill = PatternFill(start_color=self.colors['header'],
                                                 end_color=self.colors['header'],
                                                 fill_type="solid")
            ws[f'{col}{row}'].border = self.border
        
        row += 1
        for i, design in enumerate(self.designs, 1):
            status = "✓ FEASIBLE" if design.design_feasible else "⚠ REVIEW"
            status_color = self.colors['pass'] if design.design_feasible else self.colors['warning']
            
            ws[f'A{row}'] = f"Option {i}: {design.ramp_type.value}"
            ws[f'B{row}'] = f"{design.slope_percent}%"
            ws[f'C{row}'] = f"{design.ramp_length_ft} ft"
            ws[f'D{row}'] = f"${design.cost_estimate['total_estimated']:,.0f}"
            ws[f'E{row}'] = status
            ws[f'E{row}'].fill = PatternFill(start_color=status_color,
                                            end_color=status_color,
                                            fill_type="solid")
            
            for col in ['A', 'B', 'C', 'D', 'E']:
                ws[f'{col}{row}'].border = self.border
            row += 1
        
        row += 2
        self._set_subheader(ws, "STANDARDS APPLIED", row)
        
        row += 1
        standards = [
            "PennDOT Publication 655: Pedestrian Facilities Pocket Guide",
            "USAB Proposed Guidelines for Pedestrian Facilities (2011)",
            "2004 ADA and ABA Accessibility Guidelines",
            "ASTM F1951: Truncated Domes and Dome Arrays",
        ]
        
        for standard in standards:
            ws[f'A{row}'] = f"• {standard}"
            row += 1
    
    def _create_site_conditions_sheet(self):
        """Create detailed site conditions analysis sheet"""
        ws = self.wb.create_sheet("01_SITE_CONDITIONS", 1)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 50
        
        row = 1
        self._set_header(ws, "SITE CONDITIONS ANALYSIS", row)
        
        row = 3
        self._set_subheader(ws, "MEASURED PARAMETERS", row)
        
        row = 4
        headers = ["Parameter", "Value", "Notes"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=self.colors['header'],
                                   end_color=self.colors['header'],
                                   fill_type="solid")
            cell.border = self.border
        
        row += 1
        params = [
            ("Curb Height", f"{self.conditions.curb_height_in}\"", "Standard 6-8 inches"),
            ("Sidewalk Slope", f"{self.conditions.sidewalk_slope_percent}%", "Longitudinal slope"),
            ("Existing Grade", f"{self.conditions.existing_grade_percent}%", "Adjacent road/street"),
            ("Available Space", f"{self.conditions.available_space_ft} ft", "Horizontal ramp space"),
            ("Sidewalk Width", f"{self.conditions.sidewalk_width_ft} ft", "Clear width available"),
            ("Project Type", "Alteration" if self.conditions.is_alteration else "New", ""),
            ("Climate Region", self.conditions.climate_region.value, "Affects material selection"),
            ("Midblock Crossing", "Yes" if self.conditions.is_midblock else "No", ""),
            ("Yield/Stop Control", "Yes" if self.conditions.has_yield_or_stop else "No", "Determines cross slope"),
        ]
        
        for param, value, note in params:
            ws.cell(row=row, column=1).value = param
            ws.cell(row=row, column=1).font = Font(bold=True)
            ws.cell(row=row, column=1).border = self.border
            ws.cell(row=row, column=2).value = value
            ws.cell(row=row, column=2).border = self.border
            ws.cell(row=row, column=3).value = note
            ws.cell(row=row, column=3).border = self.border
            row += 1
        
        row += 2
        self._set_subheader(ws, "CONSTRAINTS IDENTIFIED", row)
        row += 1
        
        if self.conditions.has_constraints:
            ws[f'A{row}'] = self.conditions.constraint_description
            ws[f'A{row}'].fill = PatternFill(start_color=self.colors['warning'],
                                            end_color=self.colors['warning'],
                                            fill_type="solid")
            ws.merge_cells(f'A{row}:C{row}')
        else:
            ws[f'A{row}'] = "No significant constraints identified"
            ws.merge_cells(f'A{row}:C{row}')
    
    def _create_design_sheet(self, design: RampDesign, num: int):
        """Create detailed design sheet for each option"""
        ws = self.wb.create_sheet(f"0{num}_DESIGN_{design.ramp_type.value.split(':')[0].strip()}", num + 1)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 40
        ws.column_dimensions['C'].width = 50
        
        row = 1
        self._set_header(ws, f"DESIGN OPTION {num}: {design.ramp_type.value}", row)
        
        row = 3
        self._set_subheader(ws, "DESIGN PARAMETERS", row)
        
        row = 4
        params = [
            ("Running Slope:", f"{design.slope_percent}% ({design.slope_ratio})"),
            ("Ramp Length:", f"{design.ramp_length_ft} ft"),
            ("Landing Width:", f"{design.landing_width_ft} ft"),
            ("Landing Length:", f"{design.landing_length_ft} ft"),
            ("Cross Slope:", f"{design.cross_slope_percent}% maximum"),
            ("Flare Slope:", f"{design.flare_slope_percent}% maximum"),
            ("DWS Area:", f"{design.dws_area_sqft} sq ft"),
            ("Clear Space Required:", "4'×4' beyond grade break"),
        ]
        
        for label, value in params:
            ws[f'A{row}'] = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = value
            ws[f'B{row}'].fill = PatternFill(start_color=self.colors['output'],
                                            end_color=self.colors['output'],
                                            fill_type="solid")
            row += 1
        
        row += 1
        self._set_subheader(ws, "COMPLIANCE CHECKLIST", row)
        
        row += 1
        for note in design.compliance_notes:
            ws[f'A{row}'] = note
            ws.merge_cells(f'A{row}:C{row}')
            row += 1
        
        row += 1
        self._set_subheader(ws, "COST ESTIMATE", row)
        
        row += 1
        for cost_type, amount in design.cost_estimate.items():
            formatted_type = cost_type.replace('_', ' ').title()
            ws[f'A{row}'] = formatted_type
            ws[f'B{row}'] = amount
            ws[f'B{row}'].number_format = '$#,##0.00'
            ws[f'B{row}'].font = Font(bold=True) if 'total' in cost_type.lower() else None
            row += 1
        
        row += 1
        self._set_subheader(ws, "DETECTABLE WARNING SURFACE (DWS)", row)
        
        row += 1
        dws_specs = [
            ("Recommended Material:", design.dws_material_recommended),
            ("Coverage Area:", f"{design.dws_area_sqft} sq ft"),
            ("Dome Diameter:", "23-36mm (0.9-1.4 inches)"),
            ("Dome Height:", "5mm (0.2 inches)"),
            ("Dome Spacing:", "41-61mm center-to-center (1.6-2.4 inches)"),
            ("Minimum Depth:", "24 inches in direction of travel"),
            ("Width Requirement:", "Full ramp width (excluding flares)"),
            ("Contrast Requirement:", "Light-on-dark or dark-on-light"),
        ]
        
        for label, value in dws_specs:
            ws[f'A{row}'] = label
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = value
            row += 1
    
    def _create_specifications_sheet(self):
        """Create technical specifications reference sheet"""
        ws = self.wb.create_sheet("02_SPECIFICATIONS", len(self.designs) + 3)
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 50
        
        row = 1
        self._set_header(ws, "TECHNICAL SPECIFICATIONS (PennDOT 655 & USAB)", row)
        
        row = 3
        specs = {
            "RUNNING SLOPE": [
                ("Minimum", "5.0%", "PennDOT, USAB"),
                ("Maximum", "8.33%", "PennDOT, USAB"),
                ("Recommended", "Flattest practical", "ADA Best Practice"),
            ],
            "CROSS SLOPE": [
                ("Standard Maximum", "2.0%", "Most locations"),
                ("Midblock Crossing", "= street grade", "USAB allowance"),
                ("No Yield/Stop Control", "5.0% max", "USAB allowance"),
            ],
            "LANDINGS": [
                ("Minimum Width", "4.0 ft", "Standard"),
                ("Minimum Length", "4.0 ft (5.0 ft if constrained)", "PennDOT"),
                ("Maximum Slope", "2.0%", "Must be level for turns"),
            ],
            "DWS SPECIFICATIONS": [
                ("Dome Diameter", "23-36mm", "ASTM F1951"),
                ("Dome Height", "5mm", "ASTM F1951"),
                ("Dome Spacing", "41-61mm center-to-center", "ASTM F1951"),
                ("Minimum Depth", "24 inches (direction of travel)", "Both sources"),
            ],
        }
        
        for section, items in specs.items():
            ws[f'A{row}'] = section
            ws[f'A{row}'].font = Font(bold=True, size=11, color="FFFFFF")
            ws[f'A{row}'].fill = PatternFill(start_color=self.colors['header'],
                                           end_color=self.colors['header'],
                                           fill_type="solid")
            ws.merge_cells(f'A{row}:C{row}')
            
            row += 1
            for item, value, source in items:
                ws[f'A{row}'] = item
                ws[f'A{row}'].font = Font(bold=True)
                ws[f'B{row}'] = value
                ws[f'C{row}'] = source
                for col in ['A', 'B', 'C']:
                    ws[f'{col}{row}'].border = self.border
                row += 1
            row += 1
    
    def _create_materials_sheet(self):
        """Create materials and costs analysis sheet"""
        ws = self.wb.create_sheet("03_MATERIALS_COSTS", len(self.designs) + 4)
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 20
        ws.column_dimensions['D'].width = 40
        
        row = 1
        self._set_header(ws, "MATERIALS & COST ANALYSIS", row)
        
        row = 3
        self._set_subheader(ws, "DETECTABLE WARNING SURFACE (DWS) OPTIONS", row)
        
        row = 4
        headers = ["Material Type", "Cost (8 sq ft)", "Lifespan", "Notes"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=self.colors['header'],
                                   end_color=self.colors['header'],
                                   fill_type="solid")
            cell.border = self.border
        
        row += 1
        materials = [
            ("Concrete Pavers", "$48-$80", "15-20 years", "Cost-effective, adequate durability"),
            ("Brick Pavers", "$128", "20-25 years", "Aesthetic, moderate durability"),
            ("Polymer Composite", "$120-$200", "25-30 years", "Durable, low maintenance"),
            ("Stainless Steel", "$240+", "35+ years", "Premium, excellent durability"),
        ]
        
        for material, cost, lifespan, notes in materials:
            ws[f'A{row}'] = material
            ws[f'B{row}'] = cost
            ws[f'C{row}'] = lifespan
            ws[f'D{row}'] = notes
            for col in ['A', 'B', 'C', 'D']:
                ws[f'{col}{row}'].border = self.border
            row += 1
        
        row += 2
        self._set_subheader(ws, "COST COMPARISON - ALL OPTIONS", row)
        
        row += 1
        headers = ["Design Option", "Ramp", "DWS", "Site Prep", "Contingency", "TOTAL"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = header
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=self.colors['header'],
                                   end_color=self.colors['header'],
                                   fill_type="solid")
            cell.border = self.border
        
        row += 1
        for i, design in enumerate(self.designs, 1):
            ws[f'A{row}'] = f"Option {i}"
            ws[f'B{row}'] = design.cost_estimate['ramp_construction']
            ws[f'B{row}'].number_format = '$#,##0'
            ws[f'C{row}'] = design.cost_estimate['detectable_warning_surfaces']
            ws[f'C{row}'].number_format = '$#,##0'
            ws[f'D{row}'] = design.cost_estimate['site_preparation']
            ws[f'D{row}'].number_format = '$#,##0'
            ws[f'E{row}'] = design.cost_estimate['contingency_20_percent']
            ws[f'E{row}'].number_format = '$#,##0'
            ws[f'F{row}'] = design.cost_estimate['total_estimated']
            ws[f'F{row}'].number_format = '$#,##0'
            ws[f'F{row}'].font = Font(bold=True)
            
            for col in ['A', 'B', 'C', 'D', 'E', 'F']:
                ws[f'{col}{row}'].border = self.border
            row += 1
    
    def _create_compliance_sheet(self):
        """Create compliance verification sheet"""
        ws = self.wb.create_sheet("04_COMPLIANCE", len(self.designs) + 5)
        ws.column_dimensions['A'].width = 50
        ws.column_dimensions['B'].width = 40
        
        row = 1
        self._set_header(ws, "COMPLIANCE VERIFICATION", row)
        
        row = 3
        self._set_subheader(ws, "ADA & PennDOT COMPLIANCE CHECKLIST", row)
        
        row = 4
        checklist = [
            ("Running Slope", "5.0% - 8.33%?", "✓ Per PennDOT 655"),
            ("Ramp Length", "≤ 15 feet?", "✓ Per USAB Guidelines"),
            ("Landing Width", "≥ 4 feet?", "✓ Per PennDOT 655"),
            ("Landing Length", "≥ 4 feet (5 if constrained)?", "✓ Per PennDOT 655"),
            ("Landing Slope", "≤ 2% maximum?", "✓ Per both sources"),
            ("Cross Slope", "Per context (2%, 5%, or = grade)?", "✓ Per USAB"),
            ("Flare Slope", "≤ 10% maximum?", "✓ Per both sources"),
            ("DWS Present", "Truncated domes required?", "✓ Per both sources"),
            ("DWS Specifications", "23-36mm domes, 41-61mm spacing?", "✓ Per ASTM F1951"),
            ("Clear Space", "4'×4' beyond grade break?", "✓ Per both sources"),
            ("Vertical Discontinuities", "≤ 6mm (ideal) or ≤ 13mm (beveled)?", "✓ Per USAB"),
        ]
        
        for item, requirement, status in checklist:
            ws[f'A{row}'] = item
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = requirement
            ws[f'C{row}'] = status
            row += 1
        
        row += 2
        self._set_subheader(ws, "STANDARDS APPLIED", row)
        
        row += 1
        standards = [
            "PennDOT Publication 655: Pedestrian Facilities Pocket Guide (Nov 2012)",
            "USAB Proposed Guidelines for Pedestrian Facilities (July 2011)",
            "2004 ADA and ABA Accessibility Guidelines (36 CFR 1191)",
            "ASTM F1951: Truncated Domes and Dome Arrays Specifications",
            "2009 MUTCD: Manual on Uniform Traffic Control Devices",
        ]
        
        for standard in standards:
            ws[f'A{row}'] = f"• {standard}"
            ws.merge_cells(f'A{row}:B{row}')
            row += 1
    
    def _create_field_verification_sheet(self):
        """Create field verification checklist"""
        ws = self.wb.create_sheet("05_FIELD_VERIFICATION", len(self.designs) + 6)
        ws.column_dimensions['A'].width = 60
        
        row = 1
        self._set_header(ws, "FIELD VERIFICATION CHECKLIST", row)
        
        row = 3
        # Use first design's field check items (same for all)
        if self.designs:
            for item in self.designs[0].field_check_items:
                ws[f'A{row}'] = item
                ws[f'A{row}'].font = Font(size=10)
                if item.startswith('☐'):
                    ws[f'A{row}'].fill = PatternFill(start_color=self.colors['input'],
                                                     end_color=self.colors['input'],
                                                     fill_type="solid")
                row += 1
    
    def _create_maintenance_sheet(self):
        """Create maintenance schedule sheet"""
        ws = self.wb.create_sheet("06_MAINTENANCE", len(self.designs) + 7)
        ws.column_dimensions['A'].width = 70
        
        row = 1
        self._set_header(ws, "MAINTENANCE SCHEDULE & LONG-TERM CARE", row)
        
        row = 3
        if self.designs:
            for item in self.designs[0].maintenance_schedule:
                ws[f'A{row}'] = item
                ws[f'A{row}'].font = Font(size=10)
                if item.startswith('•'):
                    ws[f'A{row}'].alignment = Alignment(indent=1)
                elif item.startswith('ANNUAL') or item.startswith('RECURRING') or 'SPECIFIC' in item:
                    ws[f'A{row}'].fill = PatternFill(start_color=self.colors['subheader'],
                                                     end_color=self.colors['subheader'],
                                                     fill_type="solid")
                    ws[f'A{row}'].font = Font(bold=True, color="FFFFFF")
                row += 1
    
    def _create_reference_sheet(self):
        """Create standards reference sheet"""
        ws = self.wb.create_sheet("07_REFERENCE", len(self.designs) + 8)
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 60
        
        row = 1
        self._set_header(ws, "STANDARDS & REFERENCES", row)
        
        row = 3
        self._set_subheader(ws, "FEDERAL STANDARDS", row)
        
        row += 1
        federal = [
            ("Americans with Disabilities Act", "42 U.S.C. § 12101 et seq. - Title II applies to state/local government"),
            ("Section 504 of Rehabilitation Act", "29 U.S.C. § 794 - Applies to federal fund recipients"),
            ("Architectural Barriers Act", "42 U.S.C. § 4151 - Applies to federal facilities"),
            ("ADA Accessibility Guidelines", "36 CFR Part 1191 - 2004 standards"),
            ("USAB Pedestrian Guidelines", "Proposed July 2011 - Flexibility for roadway geometry"),
        ]
        
        for title, desc in federal:
            ws[f'A{row}'] = title
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = desc
            row += 1
        
        row += 1
        self._set_subheader(ws, "STATE STANDARDS (Pennsylvania)", row)
        
        row += 1
        state = [
            ("PennDOT Pub. 655", "Pedestrian Facilities Pocket Guide (Nov 2012) - Primary reference"),
            ("PennDOT Pub. 408", "Road and Bridge Specifications"),
            ("PA Code § 704", "Pennsylvania Accessibility Standards for Pedestrian Facilities"),
        ]
        
        for title, desc in state:
            ws[f'A{row}'] = title
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = desc
            row += 1
        
        row += 1
        self._set_subheader(ws, "MATERIAL STANDARDS", row)
        
        row += 1
        materials = [
            ("ASTM F1951", "Specification for Truncated Domes and Dome Arrays"),
            ("ACI 318", "Building Code Requirements for Structural Concrete"),
            ("ASTM C33", "Concrete Aggregates"),
        ]
        
        for title, desc in materials:
            ws[f'A{row}'] = title
            ws[f'A{row}'].font = Font(bold=True)
            ws[f'B{row}'] = desc
            row += 1


# ============================================================================
# MAIN WORKFLOW & USER INTERFACE
# ============================================================================

def get_user_input() -> SiteConditions:
    """Collect site information from user with helpful prompts"""
    print("\n" + "="*70)
    print("ADA RAMP DESIGN SYSTEM - SITE INFORMATION")
    print("="*70)
    print("\nPlease answer the following questions about your site.")
    print("(Leave blank for typical/default values)")
    
    # Project Information
    print("\n--- PROJECT INFORMATION ---")
    project_name = input("Project Name: ").strip() or "ADA_Ramp_Project"
    location = input("Location (street intersection or address): ").strip() or "Not Specified"
    engineer_name = input("Your Name: ").strip() or "To Be Determined"
    
    # Site Measurements
    print("\n--- SITE MEASUREMENTS ---")
    print("(These should be measured in the field)")
    
    try:
        curb_height = float(input("Curb height in inches (typical 6-8): ") or "6")
    except:
        curb_height = 6.0
    
    try:
        sidewalk_slope = float(input("Sidewalk longitudinal slope in % (0 if level): ") or "0")
    except:
        sidewalk_slope = 0.0
    
    try:
        existing_grade = float(input("Adjacent road/street grade in % (0 if level): ") or "0")
    except:
        existing_grade = 0.0
    
    try:
        available_space = float(input("Available horizontal space for ramp in feet: ") or "12")
    except:
        available_space = 12.0
    
    try:
        sidewalk_width = float(input("Sidewalk clear width in feet: ") or "5")
    except:
        sidewalk_width = 5.0
    
    # Project Type
    print("\n--- PROJECT TYPE ---")
    is_alteration = input("Is this an alteration project? (y/n, default=n): ").lower() == 'y'
    
    # Constraints
    print("\n--- CONSTRAINTS ---")
    has_constraints = input("Are there physical constraints (utilities, terrain, etc.)? (y/n, default=n): ").lower() == 'y'
    constraint_desc = ""
    if has_constraints:
        constraint_desc = input("Describe the constraint: ").strip()
    
    # Crossing Type
    print("\n--- CROSSING TYPE ---")
    is_midblock = input("Is this a midblock (non-intersection) crossing? (y/n, default=n): ").lower() == 'y'
    has_control = input("Does this location have yield/stop control? (y/n, default=y): ").lower() != 'n'
    
    # Climate
    print("\n--- CLIMATE REGION ---")
    print("Select your region:")
    print("1. Freeze-Thaw (Northern US, elevation >4000 ft)")
    print("2. Hot/Arid (Southwest)")
    print("3. Wet/Humid (Southeast, Pacific Northwest)")
    print("4. Coastal (Salt Spray)")
    print("5. Mild (Other)")
    
    climate_choice = input("Enter number (1-5, default=5): ").strip() or "5"
    climate_map = {
        "1": ClimateRegion.FREEZE_THAW,
        "2": ClimateRegion.HOT_ARID,
        "3": ClimateRegion.WET_HUMID,
        "4": ClimateRegion.COASTAL,
        "5": ClimateRegion.MILD,
    }
    climate = climate_map.get(climate_choice, ClimateRegion.MILD)
    
    print("\n" + "-"*70)
    print("✓ Site information recorded")
    
    return SiteConditions(
        project_name=project_name,
        location=location,
        engineer_name=engineer_name,
        curb_height_in=curb_height,
        sidewalk_slope_percent=sidewalk_slope,
        existing_grade_percent=existing_grade,
        available_space_ft=available_space,
        sidewalk_width_ft=sidewalk_width,
        is_alteration=is_alteration,
        has_constraints=has_constraints,
        constraint_description=constraint_desc,
        is_midblock=is_midblock,
        has_yield_or_stop=has_control,
        climate_region=climate,
        date_prepared=datetime.now().strftime("%m/%d/%Y"),
    )


def main():
    """Main workflow execution"""
    print("\n")
    print("╔" + "="*68 + "╗")
    print("║" + " "*68 + "║")
    print("║" + "  ADA RAMP DESIGN SPECIFICATION SYSTEM v2.0".center(68) + "║")
    print("║" + "  For Transportation Engineers & Interns".center(68) + "║")
    print("║" + " "*68 + "║")
    print("╚" + "="*68 + "╝")
    
    # Get site conditions
    conditions = get_user_input()
    
    # Analyze site
    print("\n" + "="*70)
    print("SITE ANALYSIS")
    print("="*70)
    
    engine = RampDesignEngine()
    warnings = engine.analyze_site(conditions)
    
    if warnings:
        print("\nSite Analysis Warnings:")
        for warning in warnings:
            print(warning)
    else:
        print("\n✓ No significant constraints identified")
    
    # Get recommendations
    print("\n" + "="*70)
    print("RAMP TYPE RECOMMENDATIONS")
    print("="*70)
    
    recommended_types = engine.recommend_ramp_types(conditions)
    print(f"\nBased on site conditions, recommended ramp types:")
    for i, ramp_type in enumerate(recommended_types, 1):
        print(f"{i}. {ramp_type.value}")
    
    # Design ramps
    print("\n" + "="*70)
    print("GENERATING DESIGNS")
    print("="*70)
    
    designs = []
    for ramp_type in recommended_types:
        design = engine.design_ramp(conditions, ramp_type)
        designs.append(design)
        
        status = "✓ FEASIBLE" if design.design_feasible else "⚠ REQUIRES REVIEW"
        print(f"\n{ramp_type.value}:")
        print(f"  • Slope: {design.slope_percent}% ({design.slope_ratio})")
        print(f"  • Length: {design.ramp_length_ft} ft")
        print(f"  • Cost: ${design.cost_estimate['total_estimated']:,.0f}")
        print(f"  • Status: {status}")
    
    # Generate Excel report
    print("\n" + "="*70)
    print("GENERATING EXCEL WORKBOOK")
    print("="*70)
    
    generator = ExcelReportGenerator(conditions, designs)
    excel_file = generator.generate()
    
    print("\n" + "="*70)
    print("✓ DESIGN COMPLETE")
    print("="*70)
    print(f"\nExcel Workbook: {excel_file}")
    print(f"\nThe workbook contains:")
    print("  • Cover sheet with project summary")
    print("  • Site conditions analysis")
    print(f"  • {len(designs)} design options with full specifications")
    print("  • Technical specifications reference")
    print("  • Materials & cost analysis")
    print("  • Compliance verification checklist")
    print("  • Field verification checklist")
    print("  • Maintenance schedule")
    print("  • Standards & references")
    print("\nRecommended next steps:")
    print("  1. Review Excel workbook for your preferred design")
    print("  2. Use field verification checklist during construction")
    print("  3. Follow maintenance schedule for long-term ramp life")
    print("  4. Consult with local authority before construction")


if __name__ == "__main__":
    try:
        main()
    except ImportError:
        print("Error: openpyxl library not found")
        print("Install it with: pip install openpyxl")
    except Exception as e:
        print(f"\nError: {e}")
        import traceback
        traceback.print_exc()