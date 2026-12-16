"""Explicit, label-validated mappings for Order Specification V.2025.02.

Values use merged-cell anchors, not adjacent-cell guesses. Mapping fields are
(category, field, value cell, label cell, expected normalized label, section guard).
All content is candidate information requiring designer verification.
"""
VERSION = 'V.2025.02'
ENGINEERING = 'Engineering Info'
PLANT = 'Plant Spec'
ONTIME = 'On Time Form'
SALES = 'Additional Sales Support Notes'
PROJECT = 'Project Information'
# Section labels checked as prefixes in addition to individual labels.
SECTIONS = {
    'A': ('B17','A - CRITICAL ENGINEERING INFORMATION'),
    'B': ('B35','B - KD FOUNDATION & LOWER LEVEL WALL MATERIAL'),
    'C': ('B51','C - FLOOR SYSTEM / BASEMENT BEAMS'),
    'D': ('B80','D - EXTERIOR WALLS'),
    'E': ('B109','E - INTERIOR WALLS'),
    'F': ('B122','F - STAIRS'),
    'G': ('B140','G - ROOF SYSTEM'),
    'H': ('B158','H - EXTERIOR DOORS'),
    'I': ('B182','I - WINDOWS / PATIO DOORS'),
    'J': ('B204','J - ROOFING & SOFFIT/FASCIA'),
    'K': ('B225','K - SIDING MATERIALS'),
    'L': ('B250','L - ARCHITECTURAL TREATMENT'),
    'M': ('B280','M - INTERIOR TRIM AND DOORS'),
    'N': ('B308','N - OPEN STAIRWORK'),
    'O': ('B324','O - CABINETS / COUNTERTOPS'),
}
# Existing internal HSG project-number key is reused for compatibility.
PROJECT_MAP = (
    ('HSG project number','M7','L7','Sales Order #'),
    ('Homeowner name','H6','G6','Home Owner'),
    ('Builder number','C6','B6','Builder #'),
    ('Builder','C7','B7','Builder'),
    ('Builder phone','C12','B12','Bus. Phone'),
    ('Builder mobile phone','C13','B13','Cell #'),
    ('Builder email','C14','B14','Email'),
    ('Builder address','C8','B8','Address'),
    ('Builder city','C9','B9','City'),
    ('Builder state','C10','B10','State'),
    ('Builder ZIP code','C11','B11','Zip Code'),
    ('Homeowner current address','H7','G7','Current Address, City, State, Zip'),
    ('Homeowner phone','H8','G8','Current Phone Number'),
    ('Homeowner email','H9','G9','Email Address'),
    ('Project address','H10','G10','Job Address'),
    ('City','H11','G11','Job City'),
    ('State','H12','G12','Job State'),
    ('ZIP code','H13','G13','Job Zip Code'),
    ('County','H14','G14','Job County'),
    ('Area manager','M9','L9','Area Manager'),
    ('Sales support','M10','L10','Sales Support Rep.'),
    ('Quote date','M8','L8','Quote Date'),
    ('Plan revision date','M12','L12','Plan Revision Date'),
)
PLANT_PROJECT_MAP = (
    ('Set date (Plant Spec)','F74','E74','Set Date'),
    ('Set city / state','E76','C76','Set City / State'),
    ('Set crew','I76','H76','Crew'),
    ('Crane company','M76','L76','Crane'),
    ('Loads','L74','K74','Loads'),
)
ONTIME_PROJECT_MAP = (
    ('Requested set date','E31','B31','Requested Set Date'),
    ('Set crew','E33','B33','Crew (Company or Builder)'),
    ('Crane company','E35','B35','Crane (Company or Builder)'),
)
# Structural quantities keep legitimate zeroes, 'No', 'None', and N/A.
DESIGN_MAP = (
    ('Foundation','Foundation type','B23','C23','Type','A'),
    ('Foundation','Foundation height','B24','C24','Height','A'),
    ('Foundation','Foundation thickness','B25','C25','Thickness','A'),
    ('Foundation','Basement floor thickness','B26','C26','Basement floor thickness above footing','A'),
    ('Foundation','Basement floor-to-ceiling height','B27','C27','Basement floor to ceiling height','A'),
    ('Foundation','Exterior service door drop','I26','G26','Exterior Service Door/s','A'),
    ('Foundation','Overhead garage door drop','I27','G27','Overhead Garage Door/s','A'),
    ('Foundation','Building alignment','B29','E29','Building alignment','A'),
    ('Foundation','Lower-level KD materials','B37','C37','Lower Level KD Materials (clarify in Additional Notes what Materials are Provided)','B'),
    ('Foundation','Interior non-bearing wall heights','B38','C38','Interior Non-Bearing Wall Heights','B'),
    ('Foundation','Furring walls included','B39','C39','Furring Walls Included (per plan)','B'),
    ('Foundation','House foundation treated sill plates','B42','C42','On House Foundation','B'),
    ('Foundation','Garage foundation treated sill plates','B43','C43','On Garage Foundation','B'),
    ('Foundation','Steel beam treated sill plates','B44','C44','On Steel Beam','B'),
    ('Floor Framing','Basement beam supplier','B54','B53','Basement Beams','C'),
    ('Floor Framing','Basement beam type','D54','D53','Type','C'),
    ('Floor Framing','Basement post supplier','G54','G53','Steel Basement Posts','C'),
    ('Floor Framing','Basement post bearing','I54','I53','Basement Post Bearing','C'),
    ('Floor Framing','Tile flooring','B63','B62','Tile Flooring','C'),
    ('Floor Framing','Sunken floor','E63','E62','Sunken Floor','C'),
    ('Floor Framing','Sunken floor depth','G63','G62','Sunken Floor Depth','C'),
    ('Wall Framing','Wall height','C83','B83','Height','D'),
    ('Wall Framing','Base wall location','C84','B84','Location','D'),
    ('Wall Framing','Secondary wall height','F83','E83','Height','D'),
    ('Wall Framing','Secondary wall location','F84','E84','Location','D'),
    ('Wall Framing','Other wall heights','H83','G83','Height','D'),
    ('Wall Framing','Other wall locations','H84','G84','Location','D'),
    ('Openings / Stairs','Overhead garage door frame rough opening','J83','J82','OHD Frame R.O.','D'),
    ('Wall Framing','House exterior framing','C87','B87','House','D'),
    ('Wall Framing','Garage exterior framing','C88','B88','Garage','D'),
    ('Wall Framing','Other exterior framing','C89','B89','Other','D'),
    ('Wall Framing','Engineered lumber wall threshold','K87','J87','Walls Taller Than','D'),
    ('Openings / Stairs','First-level header height','C92','B92','1st Level','D'),
    ('Openings / Stairs','Second-level header height','C93','B93','2nd Level','D'),
    ('Openings / Stairs','Exterior door raise','G92','F92','Exterior','D'),
    ('Openings / Stairs','Interior door raise','G93','F93','Interior','D'),
    ('Wall Framing','Wall sheathing','K92','J92','House','D'),
    ('Wall Framing','Garage wall sheathing','K93','J93','Garage','D'),
    ('Wall Framing','House-to-garage wall sheathing','K94','J94','House to Garage','D'),
    ('Wall Framing','Interior framing specification','D109','B109','E - INTERIOR WALLS','E'),
    ('Wall Framing','Interior bottom plate','E113','D113','Interior Bottom Plate Options','E'),
    ('Wall Framing','Interior wall finish','E114','D114','Interior Wall Finish by Builder','E'),
    ('Wall Framing','Versa Stud location 1','E115','D115','Use Versa Studs at','E'),
    ('Wall Framing','Versa Stud location 2','F115','D115','Use Versa Studs at','E'),
    ('Openings / Stairs','Interior bi-fold jambs','I112','H112','Bi-Fold','E'),
    ('Openings / Stairs','Interior bi-pass jambs','I113','H113','Bi-Pass','E'),
    ('Openings / Stairs','Doorless opening finish','I114','H114','Doorless','E'),
    ('Openings / Stairs','Window return finish','I115','H115','Windows','E'),
    ('Openings / Stairs','Pocket door frame','I117','H117','Pocket Door Frames','E'),
    ('Stairs','Finished flooring riser adjustment','E133','D133','Adjust Riser Height for Finished Flooring','F'),
    ('Roof Framing','Roof pitches','D142','C142','Roof Pitch(es)','G'),
    ('Roof Framing','Rake overhangs','H142','F142','Rake Overhangs','G'),
    ('Roof Framing','Eave overhangs','L142','K142','Eave Overhangs','G'),
    ('Roof Framing','Heel type','B145','B144','Heel Type','G'),
    ('Roof Framing','Heel location','D145','D144','Location','G'),
    ('Roof Framing','Attic truss locations','F145','F144','Attic Trusses At','G'),
    ('Roof Framing','Storage truss locations','H145','H144','Storage Trusses At','G'),
    ('Roof Framing','Vaulted ceiling locations','J145','J144','Vaulted Ceilings At','G'),
    ('Roof Framing','Tray ceiling locations','L145','L144','Tray Ceilings At','G'),
    ('Roof Framing','Roof sheathing','D149','B149','Roof Sheathing','G'),
    ('Roof Framing','Subfascia','G149','F149','Sub Fascia','G'),
    ('Openings / Stairs','Exterior door supplier','D160','B160','Exterior Doors by','H'),
    ('Openings / Stairs','Exterior door slab shipment','H160','E160','Ship Finish Door Slabs with','H'),
    ('Openings / Stairs','Garage door jamb material','K174','J174','Material Type','H'),
    ('Openings / Stairs','Window supplier','D184','B184','Windows by','I'),
    ('Openings / Stairs','Window manufacturer','D186','B186','Manufacturer','I'),
    ('Openings / Stairs','Window style','H186','F186','Window Style','I'),
    ('Openings / Stairs','Window series','D187','B187','Series','I'),
    ('Openings / Stairs','Window glass option','D188','B188','Glass Option','I'),
    ('Openings / Stairs','Skylight supplier','D190','B190','Velux Skylights by','I'),
)
# Repeating tables: headers are fixed, row locations/contents are not.
FLOOR_TABLE = (('B','Floor system supplier','B56','Floor System'),
               ('D','Floor system','D56','Joist Material/Slab'),
               ('F','Joist spacing','F56','Spacing'),
               ('G','Floor location','G56','Location'),
               ('H','Floor blocking','H56','Blocking'),
               ('I','Floor sheathing','I56','Floor Sheathing'))
STAIR_TABLE = (('B','Stair supplier','B126','Stairs By'),
               ('C','Stair location','C126','Location'),
               ('D','Stair assembly','D126','Assembled or KD'),
               ('E','Stair assembly type','E126','Assembled Type'),
               ('G','Stair nosing','G126','Stair Nosing'),
               ('J','Open end tread','J126','Open End Tread'),
               ('K','Additional stair options','K126','Additional Stair Options'),
               ('M','Stair crew install','M126','Crew Install'))
DOOR_TABLE = (('C','Exterior door location','C162','Location'),
              ('D','Exterior door manufacturer','D162','Manufacturer'),
              ('E','Exterior door selection','E162','Door Selection'))
# Main note, full section notes copy, hidden supplemental sales support notes.
# Explicit grouping preserves each distinct note and all source anchors.
NOTES = (
    ('A','Foundation notes',32,350,351,3,4),
    ('B','Lower-level notes',46,353,354,8,9),
    ('C','Floor notes',70,356,357,13,14),
    ('D','Wall notes',104,359,360,18,19),
    ('E','Interior wall notes',119,362,363,23,24),
    ('F','Stair notes',137,365,366,28,29),
    ('G','Roof notes',151,368,369,33,34),
    ('H','Exterior door notes',179,371,372,38,39),
    ('I','Window notes',196,374,375,45,46),
    ('J','Roofing notes',222,377,378,50,51),
    ('K','Siding notes',247,380,381,55,56),
    ('L','Architectural notes',273,383,384,60,61),
    ('M','Interior door notes',305,386,387,65,66),
    ('N','Open stairwork notes',321,389,390,70,71),
    ('O','Cabinet / countertop notes',340,392,393,75,76),
)
NOTE_LEVELS = {
    'Foundation notes':'General Setup','Lower-level notes':'General Setup',
    'Floor notes':'F1','Stair notes':'F1','Open stairwork notes':'F1',
    'Cabinet / countertop notes':'F1','Wall notes':'S1','Interior wall notes':'S1',
    'Exterior door notes':'S1','Window notes':'S1','Siding notes':'S1',
    'Interior door notes':'S1','Architectural notes':'S1',
    'Roof notes':'R1','Roofing notes':'R1',
}
# Secondary plant criteria are kept under source-specific field names to avoid
# treating production assumptions as substitutes for engineering requirements.
PLANT_DESIGN_MAP = (
    ('Floor Framing','Plant floor material','D18','D17','Material'),
    ('Floor Framing','Plant floor blocking','H18','H17','Blocking'),
    ('Floor Framing','Plant floor blocking (row 19)','H19','H17','Blocking'),
    ('Floor Framing','Plant floor sheathing','J18','J17','Floor Sheathing'),
    ('Roof Framing','Plant roof truss height','N58','L58','Roof Truss Height'),
    ('Roof Framing','Plant longest roof truss','N60','L60','Longest Roof Truss'),
    ('Roof Framing','Plant subfascia','J60','H60','Sub Fascia Size'),
    ('Floor Framing','Plant floor trusses','F66','D66','Floor Trusses'),
)
