"""Project name suggestions and safe Windows export filenames."""

import re
from pathlib import Path


def suggest_project_name(sources, rows=(), setup=()):
    """Suggest a number only if there is one unambiguous leading number."""
    names = [Path(source['path']).name for source in sources]
    names.extend(row.get('Filename', '') for row in rows)
    numbers = {match.group(1) for name in names
               if (match := re.match(r'^(\d{4,})(?=$|[\s_.-])', name))}
    from project_information import summarize_project_information
    entry = summarize_project_information(setup)['HSG project number']
    hsg_number = entry['value']
    if entry['status'].startswith('Conflict'):
        return ''
    if hsg_number and re.fullmatch(r'\d{4,}', hsg_number):
        if numbers and numbers != {hsg_number}:
            return ''
        return hsg_number
    if len(numbers) == 1:
        return next(iter(numbers))
    if len(numbers) > 1:
        return ''  # Ask the user to choose rather than guessing.
    if len(sources) == 1:
        source = sources[0]
        path = Path(source['path'])
        return path.name if source['kind'] == 'folder' else path.stem
    return ''


def safe_filename_component(name):
    """Only sanitize the suggested filename, not the workbook's project label."""
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name.strip()).strip(' .')
    text = text[:100].rstrip(' .') or 'Project'
    if re.match(r'^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)', text, re.I):
        text = '_' + text
    return text


def is_generated_workbook(path):
    """Recognize analyzer-generated workbook filenames during folder imports."""
    return bool(re.search(r"_StructuralDesignWorkbook_v\d+\.xlsx$", Path(path).name, re.I))
