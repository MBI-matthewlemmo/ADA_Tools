"""
ADA Ramp Design Workflow Generator
Based on PennDOT Pocket Guide and USAB Federal Guidelines
Generates optimal ramp design based on site constraints
"""

from enum import Enum
from dataclasses import dataclass
from typing import Optional, List, Dict
import math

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
    "material_cost_min": 48,  # dollars
    "material_cost_max": 240,  # dollars
    "typical_area_sqft": 8,  # for typical curb ramp
}

# ============================================================================
# DATA CLASSES
# ============================================================================

@dataclass
class SiteConditions:
    """Input parameters for site analysis"""
    curb_height_in: float  # Height of curb in inches
    sidewalk_slope_percent: float  # Longitudinal slope of sidewalk
    existing_grade_percent: float  # Adjacent road/street grade
    available_ramp_space_ft: float  # Available horizontal space
    sidewalk_width_ft: float  # Width of sidewalk
    is_alteration: bool = False
    has_physical_constraints: bool = False
    constraint_description: str = ""
    is_midblock_crossing: bool = False
    has_yield_or_stop_control: bool = True  # False = pedestrian signal only

@dataclass
class RampDesign:
    """Output: Complete ramp design"""
    ramp_type: RampType
    running_slope_percent: float
    running_slope_ratio: str  # e.g., "1:12"
    ramp_length_ft: float
    ramp_length_achievable: bool
    landing_dimensions: Dict[str, float]  # width_ft, length_ft
    flare_slope_percent: float
    cross_slope_percent: float
    design_feasible: bool
    compliance_notes: List[str]
    alternative_designs: List['RampDesign']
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
        """
        Calculate ramp length using formula:
        Length = Height / ((Slope - Existing Grade) / 100)
        
        Returns ramp length in feet
        """
        curb_height_ft = curb_height_in / 12
        slope_diff = (slope_percent - existing_grade) / 100
        
        if slope_diff == 0:
            return float('inf')
        
        ramp_length = curb_height_ft / slope_diff
        return round(ramp_length, 2)
    
    @staticmethod
    def percent_to_ratio(percent: float) -> str:
        """Convert slope percentage to ratio format (1:X)"""
        if percent == 0:
            return "1:∞"
        ratio = 100 / percent
        return f"1:{ratio:.2f}"
    
    @staticmethod
    def ratio_to_percent(numerator: float, denominator: float) -> float:
        """Convert ratio format to percentage"""
        return (numerator / denominator) * 100
    
    @staticmethod
    def validate_slope(slope_percent: float, min_slope: float = 5.0, 
                      max_slope: float = 8.33) -> bool:
        """Verify slope is within acceptable range"""
        return min_slope <= slope_percent <= max_slope
    
    @staticmethod
    def calculate_landing_dimensions(ramp_type: RampType, 
                                     sidewalk_width_ft: float,
                                     is_constrained: bool = False) -> Dict[str, float]:
        """Determine required landing dimensions based on ramp type"""
        
        if ramp_type == RampType.PERPENDICULAR:
            if is_constrained:
                return {"width_ft": 4.0, "length_ft": 5.0}
            return {"width_ft": 4.0, "length_ft": 4.0}
        
        elif ramp_type == RampType.PARALLEL:
            if is_constrained:
                return {"width_ft": 4.0, "length_ft": 5.0}
            return {"width_ft": 4.0, "length_ft": 4.0}
        
        elif ramp_type == RampType.BLENDED_TRANSITION:
            return {"width_ft": 4.0, "length_ft": 0}  # No separate landing
        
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
        
        # Check available space
        if conditions.available_ramp_space_ft < 6:
            self.constraints.append(DesignConstraint(
                constraint_type="Limited Space",
                severity=ConstraintLevel.SIGNIFICANT,
                description=f"Only {conditions.available_ramp_space_ft} ft available",
                impact="May require steeper slope or alternative design",
                mitigation="Consider parallel ramp or blended transition"
            ))
        
        # Check sidewalk width for perpendicular ramps
        if conditions.sidewalk_width_ft < 3.7:
            self.constraints.append(DesignConstraint(
                constraint_type="Narrow Sidewalk",
                severity=ConstraintLevel.SIGNIFICANT,
                description=f"Sidewalk width {conditions.sidewalk_width_ft} ft",
                impact="Cannot use perpendicular ramp design",
                mitigation="Use parallel ramp (min 1.2 ft) or blended transition"
            ))
        
        # Check existing grade vs pedestrian access route requirements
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
        
        # Analyze space constraints
        min_space_perpendicular = 6.0  # Typical for perpendicular
        min_space_parallel = 4.5  # Can be tighter with parallel
        
        # Perpendicular ramp
        if (conditions.sidewalk_width_ft >= 3.7 and 
            conditions.available_ramp_space_ft >= min_space_perpendicular):
            recommendations.append(RampType.PERPENDICULAR)
        
        # Parallel ramp
        if conditions.sidewalk_width_ft >= 1.2:
            recommendations.append(RampType.PARALLEL)
        
        # Blended transition
        if (conditions.available_ramp_space_ft >= 4.5 and 
            conditions.existing_grade_percent <= 5.0):
            recommendations.append(RampType.BLENDED_TRANSITION)
        
        # Combination
        if conditions.sidewalk_width_ft >= 1.8:
            recommendations.append(RampType.COMBINATION)
        
        # Type 6 (when space is very limited)
        if conditions.sidewalk_width_ft >= 1.2 and conditions.available_ramp_space_ft < 4.5:
            recommendations.append(RampType.TYPE_6)
        
        return recommendations if recommendations else [RampType.PARALLEL]  # Default
    
    def design_ramp(self, conditions: SiteConditions, 
                   ramp_type: RampType) -> RampDesign:
        """Generate detailed ramp design"""
        
        # Determine slope
        slope = self._determine_optimal_slope(
            conditions.curb_height_in,
            conditions.existing_grade_percent,
            conditions.available_ramp_space_ft
        )
        
        # Calculate ramp length
        ramp_length = self.calculator.calculate_ramp_length(
            conditions.curb_height_in,
            slope,
            conditions.existing_grade_percent
        )
        
        # Check feasibility
        length_feasible = ramp_length <= DIMENSION_REQUIREMENTS["max_ramp_length_ft"]
        
        # Get landing dimensions
        landing_dims = self.calculator.calculate_landing_dimensions(
            ramp_type,
            conditions.sidewalk_width_ft,
            is_constrained=conditions.has_physical_constraints
        )
        
        # Determine cross slope
        if conditions.is_midblock_crossing:
            cross_slope = conditions.existing_grade_percent
        elif not conditions.has_yield_or_stop_control:
            cross_slope = min(5.0, conditions.existing_grade_percent)
        else:
            cross_slope = 2.0
        
        # Generate compliance notes
        compliance_notes = self._generate_compliance_notes(
            slope, ramp_length, length_feasible, conditions, ramp_type
        )
        
        # Cost estimation
        costs = self._estimate_costs(ramp_type, ramp_length, slope)
        
        # Material recommendations
        materials = self._recommend_materials(ramp_type, slope)
        
        # DWS information
        dws_info = self._calculate_dws_requirements(ramp_type, ramp_length)
        
        # Construction notes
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
            alternative_designs=[],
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
        
        # Start with minimum slope and increase if needed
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
        
        # Slope compliance
        if self.calculator.validate_slope(slope):
            notes.append(f"✓ Running slope {slope}% is within 5-8.33% range")
        else:
            notes.append(f"✗ Running slope {slope}% EXCEEDS maximum 8.33%")
        
        # Length compliance
        if feasible:
            notes.append(f"✓ Ramp length {ramp_length} ft is within 15 ft maximum")
        else:
            notes.append(f"✗ Ramp length {ramp_length} ft EXCEEDS 15 ft maximum")
        
        # Cross slope
        notes.append(f"✓ Cross slope maximum 2% required (allowances for midblock/no-control)")
        
        # Landing requirements
        landing_dims = conditions
        notes.append(f"✓ Level landings (2% max) required at top and bottom")
        
        # Detectable warning surfaces
        notes.append(f"✓ Detectable warning surfaces (truncated domes) required")
        
        # Flares
        if ramp_type in [RampType.PERPENDICULAR, RampType.COMBINATION]:
            notes.append(f"✓ Flared sides maximum 10% slope where pedestrians cross")
        
        return notes
    
    def _estimate_costs(self, ramp_type: RampType, ramp_length: float,
                       slope: float) -> Dict[str, float]:
        """Estimate construction costs"""
        
        # Base costs (rough estimates - 2024 dollars)
        cost_per_sqft = {
            RampType.PERPENDICULAR: 85,  # $/sf concrete
            RampType.PARALLEL: 85,
            RampType.BLENDED_TRANSITION: 95,  # Requires more grading
            RampType.COMBINATION: 90,
            RampType.TYPE_6: 100,  # Most complex
        }
        
        # Estimate ramp surface area
        ramp_area_sqft = (ramp_length * 4.0) + 16  # 4 ft wide + 4x4 landings
        
        base_cost = ramp_area_sqft * cost_per_sqft.get(ramp_type, 85)
        
        # DWS cost (8 sq ft typical)
        dws_cost = (DWS_REQUIREMENTS["material_cost_min"] + 
                   DWS_REQUIREMENTS["material_cost_max"]) / 2 * 8 / 8
        
        # Grading/site prep (10-20% of base)
        site_prep = base_cost * 0.15
        
        # Contingency (20%)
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
            "• Concrete: 4\" minimum thickness, 4,000 PSI minimum",
            "• Finish: Broom finish or light trowel for slip resistance",
        ]
        
        # Add DWS material options
        materials.append("\nDetectable Warning Surface Materials (8 sq ft typical):")
        materials.append("  • Concrete Pavers: $48-$80 (durable, cost-effective)")
        materials.append("  • Brick Pavers: $128 (aesthetic, moderate durability)")
        materials.append("  • Polymer Composite: $120-$200 (durable, various colors)")
        materials.append("  • Stainless Steel: $240+ (premium, highest durability)")
        
        # Specialized recommendations
        if slope >= 8.0:
            materials.append("\nHigh-Slope Recommendations:")
            materials.append("  • Ensure excellent drainage design")
            materials.append("  • Consider textured surface for traction")
        
        if ramp_type == RampType.TYPE_6:
            materials.append("\nType 6 Ramp Specific:")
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
            "dome_specifications": {
                "base_diameter_mm": "23-36 mm",
                "top_diameter_mm": "50-65% of base",
                "height_mm": "5 mm",
                "center_spacing_mm": "41-61 mm",
            },
            "contrast_requirement": "Light-on-dark or dark-on-light",
            "estimated_area_sqft": max(8, ramp_length * 4 * 0.2),  # ~20% of ramp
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
            "• Verify existing utilities (sewer, water, gas, electric) before excavation",
            "• Ensure proper drainage - grade breaks must be flush",
            "• All surfaces must be firm, stable, and slip-resistant",
            "• Joint sealing required - expansion joint material 1/2\" thick minimum",
            "• Use light brooming for texture perpendicular to ramp slope",
        ]
        
        if conditions.has_physical_constraints:
            notes.append("")
            notes.append("Site-Specific Constraints:")
            notes.append(f"• {conditions.constraint_description}")
            notes.append("• Design to maximum extent practicable within scope of project")
        
        if ramp_type == RampType.TYPE_6:
            notes.append("")
            notes.append("Type 6 Ramp (Parallel with Intermediate Landing):")
            notes.append("• Coordinate with sidewalk ramping for grade change")
            notes.append("• Intermediate landing must be level (2% max cross slope)")
            notes.append("• DWS required at each grade break")
        
        notes.append("")
        notes.append("PennDOT Standard Requirements:")
        notes.append("• Publication 408 sections 350, 409, 630, 676, 695")
        notes.append("• Slope limits are MAXIMUM - flattest practical required")
        notes.append("• Level landings required where pedestrians perform turning maneuvers")
        notes.append("• Diagonal curb ramps only in alterations where physical constraints prevent standard design")
        
        return notes

# ============================================================================
# REPORT GENERATOR
# ============================================================================

class RampDesignReport:
    """Generates formatted design report"""
    
    @staticmethod
    def generate(conditions: SiteConditions, designs: List[RampDesign]) -> str:
        """Generate comprehensive design report"""
        
        report = []
        report.append("=" * 80)
        report.append("ADA RAMP DESIGN WORKFLOW REPORT")
        report.append("Based on PennDOT Pocket Guide & USAB Federal Guidelines")
        report.append("=" * 80)
        report.append("")
        
        # Site Summary
        report.append("SITE SUMMARY")
        report.append("-" * 80)
        report.append(f"Curb Height:                    {conditions.curb_height_in}\"")
        report.append(f"Sidewalk Longitudinal Slope:    {conditions.sidewalk_slope_percent}%")
        report.append(f"Adjacent Road/Street Grade:     {conditions.existing_grade_percent}%")
        report.append(f"Available Horizontal Space:     {conditions.available_ramp_space_ft} ft")
        report.append(f"Sidewalk Width:                 {conditions.sidewalk_width_ft} ft")
        report.append(f"Project Type:                   {'Alteration' if conditions.is_alteration else 'New Construction'}")
        report.append(f"Physical Constraints:           {'Yes' if conditions.has_physical_constraints else 'No'}")
        if conditions.has_physical_constraints:
            report.append(f"  Description: {conditions.constraint_description}")
        report.append(f"Midblock Crossing:              {'Yes' if conditions.is_midblock_crossing else 'No'}")
        report.append(f"Yield/Stop Control:             {'Yes' if conditions.has_yield_or_stop_control else 'No (signal only)'}")
        report.append("")
        
        # Design Recommendations
        for i, design in enumerate(designs, 1):
            report.append("=" * 80)
            report.append(f"OPTION {i}: {design.ramp_type.value}")
            report.append("=" * 80)
            report.append("")
            
            # Design Parameters
            report.append("DESIGN PARAMETERS")
            report.append("-" * 80)
            report.append(f"Running Slope:                  {design.running_slope_percent}% ({design.running_slope_ratio})")
            report.append(f"Ramp Length:                    {design.ramp_length_ft} ft")
            report.append(f"  → Feasible:                   {'✓ YES' if design.ramp_length_achievable else '✗ NO (exceeds 15 ft max)'}")
            report.append(f"Cross Slope:                    {design.cross_slope_percent}% max")
            report.append(f"Flare Slope (if applicable):    {design.flare_slope_percent}% max")
            report.append("")
            
            # Landing Dimensions
            report.append("LANDING DIMENSIONS")
            report.append("-" * 80)
            for key, value in design.landing_dimensions.items():
                report.append(f"{key.replace('_', ' ').title():.<35} {value} ft")
            report.append("")
            
            # Compliance Notes
            report.append("COMPLIANCE CHECKLIST")
            report.append("-" * 80)
            for note in design.compliance_notes:
                report.append(f"  {note}")
            report.append(f"\nDesign Feasible: {'✓ YES' if design.design_feasible else '✗ NO'}")
            report.append("")
            
            # Detectable Warning Surfaces
            report.append("DETECTABLE WARNING SURFACES")
            report.append("-" * 80)
            dws = design.detectable_warning_surface_info
            report.append(f"Required:                       {dws['required']}")
            report.append(f"Placement:                      {dws['placement']}")
            report.append(f"Minimum Depth:                  {dws['depth_minimum_ft']} ft in direction of travel")
            report.append(f"Width:                          {dws['width_requirement']}")
            report.append(f"Dome Specifications:")
            for spec_key, spec_val in dws['dome_specifications'].items():
                report.append(f"  {spec_key.replace('_', ' ').title()}: {spec_val}")
            report.append(f"Estimated Area:                 {dws['estimated_area_sqft']:.1f} sq ft")
            report.append(f"Cost Range:                     ${dws['cost_estimate_low']:.0f} - ${dws['cost_estimate_high']:.0f}")
            report.append("")
            
            # Cost Estimation
            report.append("COST ESTIMATION")
            report.append("-" * 80)
            for cost_type, amount in design.estimated_costs.items():
                formatted_type = cost_type.replace('_', ' ').title()
                if cost_type == "total_estimated":
                    report.append(f"{formatted_type:.<35} ${amount:,.2f}")
                else:
                    report.append(f"{formatted_type:.<35} ${amount:,.2f}")
            report.append("")
            
            # Material Recommendations
            report.append("MATERIAL RECOMMENDATIONS")
            report.append("-" * 80)
            for material in design.material_recommendations:
                report.append(material)
            report.append("")
            
            # Construction Notes
            report.append("CONSTRUCTION NOTES")
            report.append("-" * 80)
            for note in design.construction_notes:
                report.append(note)
            report.append("")
        
        # Standards Reference
        report.append("=" * 80)
        report.append("STANDARDS REFERENCE")
        report.append("=" * 80)
        report.append("")
        report.append("Federal Guidelines:")
        report.append("  • USAB Proposed Guidelines for Pedestrian Facilities (July 2011)")
        report.append("  • 2004 ADA and ABA Accessibility Guidelines")
        report.append("  • Americans with Disabilities Act")
        report.append("")
        report.append("State Guidelines:")
        report.append("  • PennDOT Publication 655: Pedestrian Facilities Pocket Guide")
        report.append("  • PennDOT Publication 408: Road and Bridge Specifications")
        report.append("")
        report.append("Key Requirements:")
        report.append("  • Running slope: 5-8.33% maximum (use flattest practical)")
        report.append("  • Cross slope: 2% maximum (with limited exceptions)")
        report.append("  • Ramp length: Limited to 15 feet maximum")
        report.append("  • Level landings: 2% max at top/bottom and intersections")
        report.append("  • Detectable warning surfaces: Required at all curb ramps")
        report.append("  • Flared sides: 10% maximum slope (where pedestrians cross)")
        report.append("  • All surfaces: Firm, stable, slip-resistant")
        report.append("")
        
        return "\n".join(report)

# ============================================================================
# MAIN WORKFLOW ORCHESTRATOR
# ============================================================================

def ada_ramp_design_workflow():
    """Main workflow: Input -> Analysis -> Design -> Report"""
    
    print("\n" + "=" * 80)
    print("ADA RAMP DESIGN WORKFLOW")
    print("=" * 80)
    print()
    
    # STEP 1: GATHER SITE CONDITIONS
    print("STEP 1: SITE CONDITIONS INPUT")
    print("-" * 80)
    
    try:
        curb_height_in = float(input("Curb height (inches) [typical 6-8]: "))
        sidewalk_slope_pct = float(input("Sidewalk longitudinal slope (%): "))
        existing_grade_pct = float(input("Adjacent road/street grade (%): "))
        available_space_ft = float(input("Available horizontal space for ramp (feet): "))
        sidewalk_width_ft = float(input("Sidewalk width (feet): "))
        
        is_alteration = input("Is this an alteration project? (y/n): ").lower() == 'y'
        has_constraints = input("Are there physical constraints? (y/n): ").lower() == 'y'
        constraint_desc = ""
        if has_constraints:
            constraint_desc = input("Describe constraints (utilities, terrain, etc.): ")
        
        is_midblock = input("Is this a midblock pedestrian crossing? (y/n): ").lower() == 'y'
        has_control = input("Does intersection have yield/stop control? (y/n) [default=yes]: ")
        has_control = has_control.lower() != 'n' if has_control else True
        
    except ValueError:
        print("✗ Invalid input. Using example site conditions...")
        # Example site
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
    )
    
    print("\n✓ Site conditions recorded\n")
    
    # STEP 2: CONSTRAINT ANALYSIS
    print("STEP 2: CONSTRAINT ANALYSIS")
    print("-" * 80)
    
    engine = RampDesignEngine()
    constraints = engine.analyze_site(conditions)
    
    if constraints:
        for constraint in constraints:
            print(f"\n⚠ {constraint.constraint_type} ({constraint.severity.value})")
            print(f"  Description: {constraint.description}")
            print(f"  Impact: {constraint.impact}")
            print(f"  Mitigation: {constraint.mitigation}")
    else:
        print("✓ No significant constraints identified")
    
    print()
    
    # STEP 3: RAMP TYPE RECOMMENDATION
    print("STEP 3: RAMP TYPE RECOMMENDATION")
    print("-" * 80)
    
    recommended_types = engine.recommend_ramp_type(conditions)
    print(f"\nRecommended ramp types for this site:")
    for i, rtype in enumerate(recommended_types, 1):
        print(f"  {i}. {rtype.value}")
    
    print()
    
    # STEP 4: DETAILED DESIGN
    print("STEP 4: DETAILED DESIGN GENERATION")
    print("-" * 80)
    
    designs = []
    for rtype in recommended_types:
        design = engine.design_ramp(conditions, rtype)
        designs.append(design)
        status = "✓ FEASIBLE" if design.design_feasible else "✗ REQUIRES ALTERNATIVES"
        print(f"\n{rtype.value:.<40} {status}")
        print(f"  Slope: {design.running_slope_percent}% ({design.running_slope_ratio})")
        print(f"  Length: {design.ramp_length_ft} ft")
        print(f"  Est. Cost: ${design.estimated_costs['total_estimated']:,.0f}")
    
    print()
    
    # STEP 5: GENERATE REPORT
    print("STEP 5: GENERATING COMPREHENSIVE REPORT")
    print("-" * 80)
    
    report = RampDesignReport.generate(conditions, designs)
    
    # Display report
    print(report)
    
    # Save report to file
    filename = "ada_ramp_design_report.txt"
    with open(filename, 'w') as f:
        f.write(report)
    print(f"\n✓ Report saved to: {filename}\n")
    
    return conditions, designs, report

# ============================================================================
# ENTRY POINT
# ============================================================================

if __name__ == "__main__":
    try:
        conditions, designs, report = ada_ramp_design_workflow()
    except Exception as e:
        print(f"\n✗ Error: {e}")
        import traceback
        traceback.print_exc()