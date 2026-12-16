
"""Structural design checklist definitions and workstream selection."""

# CHECK LIST-2026 workstreams.
# Designer verification is required before production use.

TASKS = {

    "General Setup": [

        "Start new MiTek project: job information, building code settings, level parameters",
        "Draw foundation, bearing centerlines and foundation drops",
        "Draw first-level walls, doors, windows and openings",
        "Add toilets, showers and tubs",
        "Compare foundation with wall layout; note cantilevers",
        "Add ship-loose window schedule",
        "Add window labels",
        "Add room labels",
        "Verify kitchen and bath cabinet layouts and kitchen window centerline",
        "Add tub, shower and range vent stud bays",
        "Calculate stairs and draw stair lines",
        "Dimension exterior and interior layout",
        "Enter floor deck/slab on floor level",
        "Add roof and ceiling planes",
        "Adjust wall heights for sunken areas, tall walls, truss tails and garage rake conditions",
        "Calculate headers",
        "Calculate beams",
        "Calculate joists",
        "Enter global stud start",
        "MANDATORY: For slab foundations, dimension all exterior door openings from a wall corner and indicate opening widths for door placement and sill sealer installation.",

    ],

    "R1": [

        "Verify building codes, county loads, shingle weight, roof sheathing and subfascia",
        "Confirm truss job properties match design criteria and job information",
        "Add/cut roof planes and verify bearing locations and sizes",
        "Add ceiling planes or worklines for transitions",
        "Add ledgers as needed",
        "Add/verify overhang and overall dimensions",
        "Add trusses; review gables, eyebrow monos, openings, piggybacks and valley decking",
        "Test difficult girders, trays and ledger conditions",
        "Adjust trusses for chimneys, skylights, lighting and venting",
        "Dimension unusual truss spacing",
        "Set truss bearing, loading and unique conditions including collector/drag and porch wind loads",
        "Adjust truss properties, entity types and labels; resequence",
        "Structure difficult trusses; review uplift, hold-downs, GB/GT sheathing, valleys and piggybacks",
        "Add truss hangers",
        "Add rakes; review cantilevered rakes over 12 inches",
        "Add truss spacing and dimensions to layout",
        "Add installation details, heel heights, A-end indicators, crew notes and vault indicators",
        "Add truss schedule",
        "Add hanger schedule",
        "Add hold-down schedule",
        "Enter eave sheathing on packing list, table and layout",
        "Clean roof drawing labels and detail markers",
        "Create perspective collection",
        "Create R1 layout and title block",

    ],

    "F1": [

        "Verify floor area against wall layout",
        "Verify bearing locations and beam centerlines",
        "Add midspan bridging centerlines when applicable",
        "Locate plumbing drains and avoid ply lines on plumbing",
        "Lay out floor panels",
        "Verify stair floor opening and headroom",
        "Dimension floor layout",
        "Draw landing and beam panels where applicable",
        "Generate joists",
        "Modify framing: rim intersections, basement windows, plumbing clearances, point-load and end blocking",
        "Double joists as required by span; retain joist, header and beam calculations",
        "Add basement and porch beams",
        "Dimension offset joists and blocking",
        "Add plan notes: ship loose, sheathing laps, stair ply, special grade, assembled beams and insulation",
        "Check interferences",
        "Add joist hangers and floor ties",
        "Panelize floor deck",
        "Renumber panels",
        "Check piece association",
        "Add details for box sills, stair panels and cantilevers",
        "Add joist and hanger schedules; check material and lengths",
        "Group joist labels",
        "Clean floor drawing",
        "Add title block",

    ],

    "FT": [

        "Verify floor-truss job codes and loading",
        "Set floor-truss level wall height and single top plate",
        "Verify floor area against wall layout",
        "Verify floor-truss bearing and required beams or solid walls",
        "Verify floor container size, spacing and loading",
        "Verify drains and no-ply plumbing lines",
        "Verify stair floor opening and headroom",
        "Lay out floor panel lines",
        "Enter chases with bearing clearances",
        "Note recessed shower locations",
        "Dimension floor panel layout",
        "Draw landing and beam panels",
        "Enter floor trusses; verify length, gaps, common end, end details and bearings",
        "Adjust truss locations, girders, stair starts and special spacing; consider firestop requirements",
        "Add end floor trusses for blocking",
        "Label and resequence floor trusses",
        "Design floor trusses: webs, end verticals and top chord panels",
        "Add filler walls at parallel supports and panel production notes",
        "Add point-load transfer blocks",
        "Dimension offsets and upright blocks",
        "Review cut floor cassettes",
        "Group floor truss labels",
        "Align labels for readability",
        "Add nondynamic truss list",
        "Add material and filler wall lists",
        "Add layout details",
        "Add ship-loose, sheathing, stair and beam-symbol notes",
        "Clean floor-truss drawing",
        "Create FT sheet and title block",
        "Recheck floor trusses before printing",
        "Create shop and engineering drawings",
        "Create TRE files",
        "Create reaction and material summary reports",

    ],

    "S1": [

        "Enter global stud start",
        "Reverse walls for readable labels",
        "Calculate window headers and update properties",
        "Add extra studs and beam pockets",
        "Split walls for shipping and panel length limits",
        "Flip corners according to set and crane location",
        "Resequence walls",
        "Edit elevations: corners, plate/sheathing laps, splices and shaped-window inserts",
        "Add beam numbers",
        "Add beam schedule",
        "Modify architectural inserts sheet if applicable",
        "Add applicable portal, TP37, garage sill and bay details",
        "Add panel schedule",
        "Clean drawings; verify 3D plate laps and wall backers",
        "Reference trusses and joists to 3D; verify continuous load path",
        "Recheck floor checklist after wall work",
        "Create S1 layout and title block",
        "MANDATORY: Verify tall/rake walls with overhangs exceeding 12 inches have a 3-1/2 inch drop for top bearing or an approved engineered fastening detail.",

    ],

    "Final Paperwork": [

        "STOP FOR CHECK before final paperwork",
        "Print R sheets",
        "Create roof-truss shop and engineering drawings",
        "Create roof-truss TRE files",
        "Create roof-truss reaction and material summaries",
        "Print F sheets",
        "Create TigerStop file",
        "Recheck floor trusses before printing",
        "Print FT sheets",
        "Create floor-truss shop and engineering drawings",
        "Create floor-truss TRE files",
        "Create floor-truss reaction and material summaries",
        "Print S sheets",
        "Print wall elevations",
        "Print component reports",
        "Print cutting report",
        "Print header list and compare openings against quotes",

    ],
}


# Upper-level workstreams reuse corresponding checklist tasks.

TASKS["F2"] = list(TASKS["F1"])

TASKS["S2"] = [
    task.replace(
        "Create S1 layout and title block",
        "Create S2 layout and title block",
    )
    for task in TASKS["S1"]
]

TASKS["R2"] = list(TASKS["R1"])

TASKS["SL1"] = [
    "Draw SL1 walls, beams and recessed lighting",
]


# Order of explicitly identified structural workstreams.

LEVEL_ORDER = (
    "SL1",
    "F1",
    "F2",
    "S1",
    "S2",
    "R1",
    "R2",
)


# HSG setup categories assigned to individual workstreams.

CATEGORY_LEVEL_MAPPING = {
    "Foundation": "General Setup",
    "Floor Framing": "F1",
    "Wall Framing": "S1",
    "Openings / Stairs": "S1",
}


def get_project_levels(rows):
    """Determine applicable checklist workstreams."""

    explicit = {
        row["Level"]
        for row in rows
        if row["Level"] in TASKS
    }

    levels = ["General Setup"] + [
        level
        for level in LEVEL_ORDER
        if level in explicit
    ]

    # Provisional workstreams when drawings cannot be classified.

    if len(levels) == 1:
        levels += ["F1", "S1", "R1"]

    # Retain the existing floor-truss evidence detection.

    floor_truss_evidence = any(
        "floor truss" in row["Filename"].casefold()
        or row["Level"] == "FT"
        for row in rows
    )

    if floor_truss_evidence and "FT" not in levels:
        levels.append("FT")

    levels.append("Final Paperwork")

    return levels


def get_tasks(level):
    """Return an independent copy of a workstream's tasks."""

    return list(TASKS[level])


def get_setup_level(category):
    """Determine which workstream receives HSG setup information."""

    return CATEGORY_LEVEL_MAPPING.get(category)
