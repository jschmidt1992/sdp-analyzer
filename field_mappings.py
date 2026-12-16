
"""HSG workbook field definitions and mapping configuration."""

import re


HSG_SHEET_WORDS = (
    "critical",
    "production",
    "homebuyer",
    "selection",
)

HSG_KEYWORDS = (
    "foundation", "basement", "crawl", "slab",
    "floor", "joist", "wall", "stud", "roof",
    "truss", "pitch", "sheathing", "subfascia",
    "stair", "beam", "header", "garage", "window",
    "door", "anchor", "plate", "snow", "wind",
    "load", "code", "city", "state", "county",
    "builder", "job", "project", "set date",
    "crew", "crane", "trailer", "boot", "rake",
    "notes",
)

HSG_HEADERS = [
    "Document",
    "Worksheet",
    "Label Cell",
    "Label",
    "Value Cell",
    "Extracted Value",
    "Review Status",
    "Source Path",
]

SETUP_HEADERS = [
    "Category",
    "Field / Label",
    "Value",
    "Worksheet",
    "Label Cell",
    "Value Cell",
    "Confidence",
    "Source Document",
    "Source Path",
]

SETUP_FIELDS = {
    "Foundation": (
        "foundation",
        "basement",
        "crawlspace",
        "slab",
        "footing",
    ),

    "Floor Framing": (
        "floor",
        "joist",
        "bearing",
        "beam",
        "girder",
    ),

    "Wall Framing": (
        "wall",
        "stud",
        "sheathing",
        "plate",
        "header",
    ),

    "Roof Framing": (
        "roof",
        "truss",
        "pitch",
        "heel",
        "subfascia",
    ),

    "Openings / Stairs": (
        "stair",
        "window",
        "door",
        "opening",
    ),

    "Loads / Codes": (
        "load",
        "snow",
        "wind",
        "code",
    ),

    "Project": (
        "builder",
        "county",
        "city",
        "state",
        "job",
        "project",
    ),

    "Special Conditions": (
        "anchor",
        "hold down",
        "hold-down",
        "special",
        "note",
    ),
}


# Critical Information worksheet mappings.
#
# Each entry contains:
#
# (
#     Category,
#     Field Name,
#     Label Cell,
#     Expected Label,
#     Candidate Value Cells
# )

CRITICAL_FIELDS = [

    (
        "Foundation",
        "Foundation type",
        "G19",
        "Foundation Type",
        ["P19"],
    ),

    (
        "Foundation",
        "Foundation thickness",
        "G20",
        "Foundation Thickness",
        ["P20"],
    ),

    (
        "Foundation",
        "Foundation height",
        "G21",
        "Foundation Height",
        ["P21"],
    ),

    (
        "Foundation",
        "Slab thickness over footing",
        "X19",
        "Slab Thickness Over Footing",
        ["AG19"],
    ),

    (
        "Foundation",
        "Basement post bearing",
        "X20",
        "Basement Post Bearing",
        ["AG20"],
    ),

    (
        "Foundation",
        "Service door finish drop",
        "X21",
        "Service Door, Finish Drop",
        ["AG21"],
    ),

    (
        "Foundation",
        "Overhead door finish drop",
        "X22",
        "Overhead Door, Finish Drop",
        ["AG22"],
    ),

    (
        "Foundation",
        "Door drop measurement reference",
        "G26",
        "Service Door & Overhead Door Drops are from top of garage foundation to top of garage slab",
        ["G26"],
    ),

    (
        "Floor Framing",
        "Floor system",
        "G37",
        "Floor System",
        ["M37", "P37"],
    ),

    (
        "Wall Framing",
        "Wall height",
        "G52",
        "Wall Heights",
        ["M52", "P52"],
    ),

    (
        "Openings / Stairs",
        "Window height",
        "G53",
        "Window Height",
        ["M53", "P53"],
    ),

    (
        "Wall Framing",
        "Wall sheathing",
        "G59",
        "Wall Sheathing",
        ["P59"],
    ),

    (
        "Special Notes",
        "Foundation notes",
        "G30",
        "Notes",
        ["J30"],
    ),

    (
        "Special Notes",
        "Floor notes",
        "G45",
        "Notes",
        ["J45"],
    ),

    (
        "Special Notes",
        "Wall notes",
        "G66",
        "Notes",
        ["J66"],
    ),

    (
        "Special Notes",
        "Additional wall notes",
        "G82",
        "Notes",
        ["J82"],
    ),

    (
        "Special Notes",
        "Other notes",
        "G120",
        "Notes",
        ["J120"],
    ),
]


# Secondary Production worksheet mapping.

WALL_SHEATHING_FALLBACK = {
    "worksheet": "Production",
    "field": "Wall sheathing",
    "label_cell": "I28",
    "expected_label": "sheathing",
    "value_cell": "J28",
}


def setup_category(label):
    """Determine the setup category associated with a field label."""

    text = label.casefold()

    for category, terms in SETUP_FIELDS.items():

        if any(term in text for term in terms):
            return category

    return None


def norm_label(value):
    """Normalize a label for case-insensitive comparison."""

    return re.sub(
        r"[^a-z0-9]+",
        " ",
        str(value or "").lower(),
    ).strip()
