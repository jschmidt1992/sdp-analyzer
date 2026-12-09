"""Checkbox status rules shared by workstream sheets and the master dashboard."""


def level_formulas(first, last):
    """Excel row numbers (1-based). A=ID, C=Complete, D=N/A.

    Both checked is a conflict: not complete, not excluded.
    """
    ids = f'A{first}:A{last}'
    done = f'C{first}:C{last}'
    na = f'D{first}:D{last}'
    return {
        'complete': f'=COUNTIFS({done},TRUE,{na},FALSE)',
        'applicable': f'=COUNTA({ids})-COUNTIFS({done},FALSE,{na},TRUE)',
        'progress': '=IF(H2=0,0,G2/H2)',
        'total': f'=COUNTA({ids})',
        'na': f'=COUNTIFS({done},FALSE,{na},TRUE)',
        'conflict': f'=COUNTIFS({done},TRUE,{na},TRUE)',
    }


def task_state(row):
    return (f'=IF(AND(C{row}=TRUE,D{row}=TRUE),"CONFLICT",'
            f'IF(D{row}=TRUE,"N/A",IF(C{row}=TRUE,"Complete","Outstanding")))')


def level_ref(level, cell):
    return "='" + level.replace("'", "''") + "'!" + cell


def overall_progress(first, last):
    return f'=IF(SUM(C{first}:C{last})=0,0,SUM(B{first}:B{last})/SUM(C{first}:C{last}))'
