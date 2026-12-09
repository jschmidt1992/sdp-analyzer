
"""Document identification and structural level classification."""

import re
from pathlib import Path, PurePosixPath


LEVEL_PATTERN = re.compile(
    r"(?<![A-Z0-9])(SL\d+|F\d+|S\d+|R\d+)(?![A-Z0-9])",
    re.I,
)


def is_calcs_folder(name):
    """Normalize calculation folder names."""

    normalized = re.sub(
        r"[^a-z0-9]", "", name.casefold()
    )

    return normalized in {
        "calcs",
        "sdcalcs",
        "calculations",
        "sdcalculations",
    }


def classify(filename, folder):
    """
    Identify a document using filename and folder heuristics.

    Returns:
        category, level, stage

    Classification does not imply engineering approval.
    """

    n = filename.casefold()
    stem = Path(n).stem

    explicit = LEVEL_PATTERN.search(stem)
    level = explicit.group(1).upper() if explicit else ""

    floor_match = re.search(
        r"(?<!\w)(1st|first|2nd|second|3rd|third)[ _-]*floor\b",
        stem,
    )

    floor_num = (
        {
            "1st": 1,
            "first": 1,
            "2nd": 2,
            "second": 2,
            "3rd": 3,
            "third": 3,
        }.get(floor_match.group(1))
        if floor_match else None
    )

    is_wall = bool(re.search(
        r"(?:ext(?:erior)?|int(?:erior)?)[ _-]*walls?\b"
        r"|wall[ _-]*components?\b"
        r"|wall[ _-]*panels?\b"
        r"|^components?\b",
        stem,
    ))

    is_floor = bool(re.search(
        r"floor[ _-]*(?:framing|layout|joists?|trusses?|calcs?|calculations)"
        r"|(?:floor|joist)[ _-]*framing",
        stem,
    ))

    is_roof = bool(re.search(
        r"roof[ _-]*(?:truss|framing|layout|calc)"
        r"|truss[ _-]*(?:layout|drawing)",
        stem,
    ))

    if not level and floor_num:

        if is_wall:
            level = f"S{floor_num}"

        elif is_floor:
            level = f"F{floor_num}"

    if re.search(r"packing[ _-]*list", n):
        return "Packing List", level, "Production"

    if "drj" in n and "placement" in n:
        return "DRJ Placement", level, "Setup / Design"

    if "hsg" in n:
        return "HSG", level, "Setup / Production"

    if "order" in n and ("spec" in n or "specification" in n):
        return "Order Specifications", level, "Setup"

    if re.search(r"(?:^|[ _-])c(?:[ _-](?:apk|rev\w*))?$", stem):
        return "C Plans", level, "Setup / Design"

    if "drj" in n or "sealed" in n or "unsealed" in n:
        return "DRJ / Engineering", level, "Setup / Design"

    if "check" in n and "list" in n:
        return "Checklist", level, "Design"

    if re.search(r"\babic\b", stem):
        return "ABIC Documentation", level, "Setup / Production"

    if "jobsite" in n or "job site" in n:
        return "Jobsite Information", level, "Production"

    if re.search(r"\blabor\b", stem):
        return "Labor Information", level, "Production"

    if re.search(r"\bvc\b", stem):
        return "VC Documentation", level, "Unassigned"

    if "quote" in n or "quotation" in n:
        return "Quotes", level, "Setup / Production"

    if "mitek viewer" in n or Path(n).suffix == ".mmdl":
        return "MiTek Model", level, "Design"

    if "rxnsum" in n or "reaction summary" in n:
        return "Reaction Summary", level, "Design"

    if "eave sheathing" in n:
        return "Roof Material Calculations", level or "R1", "Design / Production"

    if "header" in n or "beam calc" in n:
        return "Header / Beam Calculations", level, "Design"

    if any(
        is_calcs_folder(part)
        for part in PurePosixPath(folder).parts
    ):
        return "Structural Calculations", level, "Design"

    if "crew list" in n or "crew hour" in n:
        return "Crew Information", level, "Production"

    if "material" in n or "matsum" in n:
        return "Materials / BOM", level, "Production"

    if "truss" in n:
        return "Truss Documentation", level, "Design / Production"

    if "rake" in n:
        return "Rake Documentation", level, "Production"

    if "cutting" in n:
        return "Cutting Reports", level, "Production"

    if is_wall or "components" in n:
        return "Wall / Component Drawings", level, "Design / Production"

    if is_floor:
        return "Floor Framing Documentation", level, "Design / Production"

    if is_roof:
        return "Roof Framing Documentation", level, "Design / Production"

    if "stairs" in n:
        return "Stair Documentation", level, "Design / Production"

    if "window" in n or "door" in n or "waudena" in n:
        return "Windows / Doors", level, "Setup / Production"

    if level:
        return "Structural Level Drawing", level, "Design / Production"

    return "Other Document", "", "Unassigned"
