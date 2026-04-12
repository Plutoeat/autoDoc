"""Unit conversion and mapping utilities for autodoc.

Re-exports all public functions from submodules for convenient access.
"""

from autodoc.units.font_size import get_font_size
from autodoc.units.alignment import get_alignment
from autodoc.units.spacing import get_spacing_rule
from autodoc.units.underline import get_underline
from autodoc.units.color import get_color
from autodoc.units.converter import (
    cm_to_pt,
    pt_to_cm,
    cm_to_emu,
    pt_to_emu,
    emu_to_cm,
    emu_to_pt,
    pt_to_twips,
    twips_to_pt,
    inches_to_cm,
    cm_to_inches,
    eighths_pt,
)

__all__ = [
    'get_font_size',
    'get_alignment',
    'get_spacing_rule',
    'get_underline',
    'get_color',
    'cm_to_pt',
    'pt_to_cm',
    'cm_to_emu',
    'pt_to_emu',
    'emu_to_cm',
    'emu_to_pt',
    'pt_to_twips',
    'twips_to_pt',
    'inches_to_cm',
    'cm_to_inches',
    'eighths_pt',
]
