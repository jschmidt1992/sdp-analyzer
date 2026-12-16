"""CHECK LIST-2026: permanent task identifiers and workstream selection."""
from document_source import is_superseded_row

# IDs are assigned once, not calculated from row position. Never reuse retired IDs.
# S1-01/S2-01 (global stud start) are retired; GS-19 replaces them.
TASK_ITEMS = {
    'General Setup': [
        ('GS-01', 'Start new MiTek project: job information, building code settings, level parameters'),
        ('GS-02', 'Draw foundation, bearing centerlines and foundation drops'),
        ('GS-03', 'Draw first-level walls, doors, windows and openings'),
        ('GS-04', 'Add toilets, showers and tubs'),
        ('GS-05', 'Compare foundation with wall layout; note cantilevers'),
        ('GS-06', 'Add ship-loose window schedule'),
        ('GS-07', 'Add window labels'),
        ('GS-08', 'Add room labels'),
        ('GS-09', 'Verify kitchen and bath cabinet layouts and kitchen window centerline'),
        ('GS-10', 'Add tub, shower and range vent stud bays'),
        ('GS-11', 'Calculate stairs and draw stair lines'),
        ('GS-12', 'Dimension exterior and interior layout'),
        ('GS-20', 'MANDATORY: For slab floors, dimension all exterior door openings from a wall corner and indicate opening widths for door placement and sill sealer installation.'),
        ('GS-13', 'Enter floor deck/slab on floor level'),
        ('GS-14', 'Add roof and ceiling planes'),
        ('GS-15', 'Adjust wall heights for sunken areas, tall walls, truss tails and garage rake conditions'),
        ('GS-16', 'Calculate headers'),
        ('GS-17', 'Calculate beams'),
        ('GS-18', 'Calculate joists'),
        ('GS-19', 'Enter global stud start'),
    ],
    'R1': [
        ('R1-01', 'Verify building codes, county loads, shingle weight, roof sheathing and subfascia'),
        ('R1-02', 'Confirm truss job properties match design criteria and job information'),
        ('R1-03', 'Add/cut roof planes and verify bearing locations and sizes'),
        ('R1-04', 'Add ceiling planes or worklines for transitions'),
        ('R1-05', 'Add ledgers as needed'),
        ('R1-06', 'Add/verify overhang and overall dimensions'),
        ('R1-07', 'Add trusses; review gables, eyebrow monos, openings, piggybacks and valley decking'),
        ('R1-08', 'Test difficult girders, trays and ledger conditions'),
        ('R1-09', 'Adjust trusses for chimneys, skylights, lighting and venting'),
        ('R1-10', 'Dimension unusual truss spacing'),
        ('R1-11', 'Set truss bearing, loading and unique conditions including collector/drag and porch wind loads'),
        ('R1-12', 'Adjust truss properties, entity types and labels; resequence'),
        ('R1-13', 'Structure difficult trusses; review uplift, hold-downs, GB/GT sheathing, valleys and piggybacks'),
        ('R1-14', 'Add truss hangers'),
        ('R1-15', 'Add rakes; review cantilevered rakes over 12 inches'),
        ('R1-16', 'Add truss spacing and dimensions to layout'),
        ('R1-17', 'Add installation details, heel heights, A-end indicators, crew notes and vault indicators'),
        ('R1-18', 'Add truss schedule'),
        ('R1-19', 'Add hanger schedule'),
        ('R1-20', 'Add hold-down schedule'),
        ('R1-21', 'Enter eave sheathing on packing list, table and layout'),
        ('R1-22', 'Clean roof drawing labels and detail markers'),
        ('R1-23', 'Create perspective collection'),
        ('R1-24', 'Create R1 layout and title block'),
    ],
    'F1': [
        ('F1-01', 'Verify floor area against wall layout'),
        ('F1-02', 'Verify bearing locations and beam centerlines'),
        ('F1-03', 'Add midspan bridging centerlines when applicable'),
        ('F1-04', 'Locate plumbing drains and avoid ply lines on plumbing'),
        ('F1-05', 'Lay out floor panels'),
        ('F1-06', 'Verify stair floor opening and headroom'),
        ('F1-07', 'Dimension floor layout'),
        ('F1-08', 'Draw landing and beam panels where applicable'),
        ('F1-09', 'Generate joists'),
        ('F1-10', 'Modify framing: rim intersections, basement windows, plumbing clearances, point-load and end blocking'),
        ('F1-11', 'Double joists as required by span; retain joist, header and beam calculations'),
        ('F1-12', 'Add basement and porch beams'),
        ('F1-13', 'Dimension offset joists and blocking'),
        ('F1-14', 'Add plan notes: ship loose, sheathing laps, stair ply, special grade, assembled beams and insulation'),
        ('F1-15', 'Check interferences'),
        ('F1-16', 'Add joist hangers and floor ties'),
        ('F1-17', 'Panelize floor deck'),
        ('F1-18', 'Renumber panels'),
        ('F1-19', 'Check piece association'),
        ('F1-20', 'Add details for box sills, stair panels and cantilevers'),
        ('F1-21', 'Add joist and hanger schedules; check material and lengths'),
        ('F1-22', 'Group joist labels'),
        ('F1-23', 'Clean floor drawing'),
        ('F1-24', 'Add title block'),
    ],
    'FT': [
        ('FT-01', 'Verify floor-truss job codes and loading'),
        ('FT-02', 'Set floor-truss level wall height and single top plate'),
        ('FT-03', 'Verify floor area against wall layout'),
        ('FT-04', 'Verify floor-truss bearing and required beams or solid walls'),
        ('FT-05', 'Verify floor container size, spacing and loading'),
        ('FT-06', 'Verify drains and no-ply plumbing lines'),
        ('FT-07', 'Verify stair floor opening and headroom'),
        ('FT-08', 'Lay out floor panel lines'),
        ('FT-09', 'Enter chases with bearing clearances'),
        ('FT-10', 'Note recessed shower locations'),
        ('FT-11', 'Dimension floor panel layout'),
        ('FT-12', 'Draw landing and beam panels'),
        ('FT-13', 'Enter floor trusses; verify length, gaps, common end, end details and bearings'),
        ('FT-14', 'Adjust truss locations, girders, stair starts and special spacing; consider firestop requirements'),
        ('FT-15', 'Add end floor trusses for blocking'),
        ('FT-16', 'Label and resequence floor trusses'),
        ('FT-17', 'Design floor trusses: webs, end verticals and top chord panels'),
        ('FT-18', 'Add filler walls at parallel supports and panel production notes'),
        ('FT-19', 'Add point-load transfer blocks'),
        ('FT-20', 'Dimension offsets and upright blocks'),
        ('FT-21', 'Review cut floor cassettes'),
        ('FT-22', 'Group floor truss labels'),
        ('FT-23', 'Align labels for readability'),
        ('FT-24', 'Add nondynamic truss list'),
        ('FT-25', 'Add material and filler wall lists'),
        ('FT-26', 'Add layout details'),
        ('FT-27', 'Add ship-loose, sheathing, stair and beam-symbol notes'),
        ('FT-28', 'Clean floor-truss drawing'),
        ('FT-29', 'Create FT sheet and title block'),
        ('FT-30', 'Recheck floor trusses before printing'),
        ('FT-31', 'Create shop and engineering drawings'),
        ('FT-32', 'Create TRE files'),
        ('FT-33', 'Create reaction and material summary reports'),
    ],
    'S1': [
        ('S1-02', 'Reverse walls for readable labels'),
        ('S1-03', 'Calculate window headers and update properties'),
        ('S1-04', 'Add extra studs and beam pockets'),
        ('S1-05', 'Split walls for shipping and panel length limits'),
        ('S1-06', 'Flip corners according to set and crane location'),
        ('S1-07', 'Resequence walls'),
        ('S1-08', 'Edit elevations: corners, plate/sheathing laps, splices and shaped-window inserts'),
        ('S1-09', 'Add beam numbers'),
        ('S1-10', 'Add beam schedule'),
        ('S1-11', 'Modify architectural inserts sheet if applicable'),
        ('S1-12', 'Add applicable portal, TP37, garage sill and bay details'),
        ('S1-13', 'Add panel schedule'),
        ('S1-14', 'Clean drawings; verify 3D plate laps and wall backers'),
        ('S1-15', 'Reference trusses and joists to 3D; verify continuous load path'),
        ('S1-16', 'Recheck floor checklist after wall work'),
        ('S1-17', 'Create S1 layout and title block'),
        ('S1-18', 'MANDATORY: Verify tall/rake walls with overhangs exceeding 12 inches have a 3-1/2 inch drop for top bearing or an approved engineered fastening detail.'),
    ],
    'Final Paperwork': [
        ('FP-01', 'STOP FOR CHECK before final paperwork'),
        ('FP-02', 'Print R sheets'),
        ('FP-03', 'Create roof-truss shop and engineering drawings'),
        ('FP-04', 'Create roof-truss TRE files'),
        ('FP-05', 'Create roof-truss reaction and material summaries'),
        ('FP-06', 'Print F sheets'),
        ('FP-07', 'Create TigerStop file'),
        ('FP-08', 'Recheck floor trusses before printing'),
        ('FP-09', 'Print FT sheets'),
        ('FP-10', 'Create floor-truss shop and engineering drawings'),
        ('FP-11', 'Create floor-truss TRE files'),
        ('FP-12', 'Create floor-truss reaction and material summaries'),
        ('FP-13', 'Print S sheets'),
        ('FP-14', 'Print wall elevations'),
        ('FP-15', 'Print component reports'),
        ('FP-16', 'Print cutting report'),
        ('FP-17', 'Print header list and compare openings against quotes'),
    ],
    'SL1': [('SL1-01', 'Draw SL1 walls, beams and recessed lighting')],
}

# Derived upper-level IDs preserve the permanent base-task suffix.
for base, upper in [('F1', 'F2'), ('S1', 'S2'), ('R1', 'R2')]:
    TASK_ITEMS[upper] = [(upper + key[len(base):],
                          text.replace(f'Create {base} layout and title block',
                                       f'Create {upper} layout and title block') if base == 'S1' else text)
                         for key, text in TASK_ITEMS[base]]

TASKS = {level: [text for _, text in items] for level, items in TASK_ITEMS.items()}
LEVEL_ORDER = ('SL1', 'F1', 'F2', 'S1', 'S2', 'R1', 'R2')
ESSENTIAL_LEVELS = frozenset(('F1', 'S1', 'R1'))
CATEGORY_LEVEL_MAPPING = {'Foundation': 'General Setup', 'Floor Framing': 'F1',
                          'Wall Framing': 'S1', 'Openings / Stairs': 'S1',
                          'Stairs': 'F1', 'Roof Framing': 'R1', 'Loads / Codes': 'R1'}


def get_project_levels(rows):
    """Always show core workstreams; add optional levels based on active evidence."""
    active = [row for row in rows if not is_superseded_row(row)]
    explicit = {row.get('Level') for row in active}
    levels = ['General Setup'] + [level for level in LEVEL_ORDER if level in explicit | ESSENTIAL_LEVELS]
    if any('floor truss' in row.get('Filename', '').casefold() or row.get('Level') == 'FT' for row in active):
        levels.append('FT')
    return levels + ['Final Paperwork']


def get_tasks(level):
    """Compatibility interface: task text only."""
    return [text for _, text in TASK_ITEMS[level]]


def get_task_items(level):
    """Return stable ID and text pairs."""
    return list(TASK_ITEMS[level])


def get_setup_level(category):
    return CATEGORY_LEVEL_MAPPING.get(category)
