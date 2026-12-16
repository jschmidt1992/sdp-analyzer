"""Effective checkbox status rules and workstream controls (macro-free)."""

RESPONSIBILITY_CELL = '$B$4'
TASK_MODE_CELL = '$E$4'
RESPONSIBILITIES = ('Assigned', 'Not assigned')
TASK_MODES = ('Individual Tasks', 'Complete All', 'N/A All')


def task_state(row):
    """Responsibility takes precedence; bulk modes preserve raw checkbox values."""
    return (f'=IF({RESPONSIBILITY_CELL}="Not assigned","Not assigned",'
            f'IF({TASK_MODE_CELL}="Complete All","Complete",'
            f'IF({TASK_MODE_CELL}="N/A All","N/A",'
            f'IF(AND(C{row}=TRUE,D{row}=TRUE),"CONFLICT",'
            f'IF(D{row}=TRUE,"N/A",IF(C{row}=TRUE,"Complete","Outstanding"))))))')


def level_formulas(first, last):
    """Count effective task states in F, not raw checkbox values in C/D."""
    ids = f'A{first}:A{last}'
    status = f'F{first}:F{last}'
    return {
        'complete': f'=COUNTIF({status},"Complete")',
        'applicable': f'=COUNTA({ids})-COUNTIF({status},"N/A")-COUNTIF({status},"Not assigned")',
        'progress': '=IF(H2=0,"N/A",G2/H2)',
        'total': f'=COUNTA({ids})',
        'na': f'=COUNTIF({status},"N/A")',
        'conflict': f'=COUNTIF({status},"CONFLICT")',
    }


def level_ref(level, cell):
    return "='" + level.replace("'", "''") + "'!" + cell


def overall_progress(first, last):
    return f'=IF(SUM(C{first}:C{last})=0,"N/A",SUM(B{first}:B{last})/SUM(C{first}:C{last}))'
