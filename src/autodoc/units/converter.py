"""Unit conversion utilities for document measurements.

Provides conversion functions between common document measurement units:
points (pt), centimeters (cm), inches, EMUs, twips, and eighth-points.
"""

# Constants
INCHES_PER_CM = 1.0 / 2.54
CM_PER_INCH = 2.54
PT_PER_INCH = 72.0
EMU_PER_INCH = 914400
EMU_PER_PT = 12700
EMU_PER_CM = 360000
TWIPS_PER_PT = 20
EIGHTHS_PER_PT = 8


def cm_to_pt(cm: float) -> float:
    """Convert centimeters to points."""
    return cm * INCHES_PER_CM * PT_PER_INCH


def pt_to_cm(pt: float) -> float:
    """Convert points to centimeters."""
    return pt / PT_PER_INCH * CM_PER_INCH


def cm_to_emu(cm: float) -> int:
    """Convert centimeters to EMUs (English Metric Units)."""
    return round(cm * EMU_PER_CM)


def pt_to_emu(pt: float) -> int:
    """Convert points to EMUs (English Metric Units)."""
    return round(pt * EMU_PER_PT)


def emu_to_cm(emu: int) -> float:
    """Convert EMUs (English Metric Units) to centimeters."""
    return emu / EMU_PER_CM


def emu_to_pt(emu: int) -> float:
    """Convert EMUs (English Metric Units) to points."""
    return emu / EMU_PER_PT


def pt_to_twips(pt: float) -> int:
    """Convert points to twips (twentieth of a point)."""
    return round(pt * TWIPS_PER_PT)


def twips_to_pt(twips: int) -> float:
    """Convert twips (twentieth of a point) to points."""
    return twips / TWIPS_PER_PT


def inches_to_cm(inches: float) -> float:
    """Convert inches to centimeters."""
    return inches * CM_PER_INCH


def cm_to_inches(cm: float) -> float:
    """Convert centimeters to inches."""
    return cm * INCHES_PER_CM


def eighths_pt(pt: float) -> int:
    """Convert points to eighth-points (used for border widths: 1pt = 8)."""
    return round(pt * EIGHTHS_PER_PT)
