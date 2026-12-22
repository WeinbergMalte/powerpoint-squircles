"""powerpoint-squircles: curvature-continuous (G2) squircles for PowerPoint."""

from .convert import count_candidates, set_squircle, squircle_ify, squircle_ify_report
from .geometry import DEFAULT_ADJ, KINDS, MAX_ADJ, custgeom

__version__ = "0.2.0"
__all__ = [
    "custgeom",
    "set_squircle",
    "squircle_ify",
    "squircle_ify_report",
    "count_candidates",
    "DEFAULT_ADJ",
    "KINDS",
    "MAX_ADJ",
]
