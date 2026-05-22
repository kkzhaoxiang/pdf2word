"""PDF to Word conversion configuration presets.

Provides multiple pre-configured settings for different document types,
allowing clients to choose the most suitable conversion mode.
"""

# Universal balanced configuration (default)
# Suitable for most document types, balanced optimization across all aspects
BALANCED_SETTINGS = {
    # Image-related
    "clip_image_res_ratio": 5.0,        # Default 4.0, improve image clarity
    "shape_min_dimension": 1.5,         # Default 2.0, retain smaller graphic elements

    # Table detection (core optimization)
    "extract_stream_table": True,       # Default False, extract stream table content
    "connected_border_tolerance": 0.3,  # Default 0.5, lower tolerance for higher border detection accuracy
    "max_border_width": 8.0,            # Default 6.0, support thicker table borders
    "min_border_clearance": 1.0,        # Default 2.0, allow more compact table cells

    # Vector graphics (charts)
    "min_svg_gap_dx": 10.0,             # Default 15.0, merge tighter vector graphics
    "min_svg_gap_dy": 1.5,              # Default 2.0
    "min_svg_w": 1.5,                   # Default 2.0
    "min_svg_h": 1.5,                   # Default 2.0

    # Text layout
    "max_line_spacing_ratio": 2.0,      # Default 1.5, support larger line spacing
    "line_overlap_threshold": 0.85,     # Default 0.9, slightly relax overlap detection
    "line_break_width_ratio": 0.4,      # Default 0.5, earlier line breaks
    "line_separate_threshold": 4.0,     # Default 5.0, more precise separation of independent text blocks
    "lines_left_aligned_threshold": 0.5,   # Default 1.0, more precise left alignment detection
    "lines_right_aligned_threshold": 0.5,  # Default 1.0
    "lines_center_aligned_threshold": 1.0, # Default 2.0
    "new_paragraph_free_space_ratio": 0.8, # Default 0.85, more accurate new paragraph detection

    # Other
    "ignore_page_error": True,          # Single page failure does not interrupt overall conversion
    "list_not_table": True,             # Avoid misclassifying lists as tables
    "delete_end_line_hyphen": False,    # Preserve end-of-line hyphens
}

# Table enhancement (financial reports, data manuals)
# Optimized for table-intensive documents, improves wired and wireless table detection
TABLE_SETTINGS = {
    **BALANCED_SETTINGS,
    "extract_stream_table": True,
    "connected_border_tolerance": 0.2,      # Stricter border detection
    "max_border_width": 10.0,               # Support even thicker borders
    "min_border_clearance": 0.5,            # More compact cells
    "line_separate_threshold": 3.0,         # More precise text block separation
    "new_paragraph_free_space_ratio": 0.75, # Stricter new paragraph detection
}

# Image enhancement (magazines, brochures, scanned documents)
# Optimized for image-intensive documents, improves image clarity and graphic retention
IMAGE_SETTINGS = {
    **BALANCED_SETTINGS,
    "clip_image_res_ratio": 8.0,            # Ultra-high resolution
    "shape_min_dimension": 0.8,             # Retain tiny graphics
    "min_svg_gap_dx": 5.0,                  # Finer vector graphic separation
    "min_svg_gap_dy": 1.0,
    "min_svg_w": 0.8,
    "min_svg_h": 0.8,
}

# Text layout enhancement (papers, books, reports)
# Optimized for text-intensive documents, improves typography and paragraph detection
TEXT_SETTINGS = {
    **BALANCED_SETTINGS,
    "max_line_spacing_ratio": 2.5,          # Support larger line spacing
    "line_overlap_threshold": 0.8,          # More relaxed overlap detection
    "line_break_width_ratio": 0.35,         # Earlier line breaks
    "line_separate_threshold": 3.5,
    "lines_left_aligned_threshold": 0.3,    # More precise alignment detection
    "lines_right_aligned_threshold": 0.3,
    "lines_center_aligned_threshold": 0.8,
    "new_paragraph_free_space_ratio": 0.75,
    "delete_end_line_hyphen": True,         # Remove end-of-line hyphens (better for reading)
}

# Preset mapping
PRESETS = {
    "balanced": BALANCED_SETTINGS,
    "table": TABLE_SETTINGS,
    "image": IMAGE_SETTINGS,
    "text": TEXT_SETTINGS,
}


def get_preset(mode: str) -> dict:
    """Get configuration preset by mode name.

    Args:
        mode: Preset name, one of "balanced", "table", "image", "text"

    Returns:
        Configuration dictionary

    Raises:
        ValueError: If mode is not a valid preset name
    """
    if mode not in PRESETS:
        valid_modes = ", ".join(PRESETS.keys())
        raise ValueError(f"Invalid mode '{mode}'. Valid modes: {valid_modes}")
    return PRESETS[mode].copy()
