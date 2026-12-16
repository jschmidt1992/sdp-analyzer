"""Professional XLSX generation with native in-cell checkboxes.

OpenPyXL remains the input/extraction library. XlsxWriter is the output library.
Existing public export signatures are retained for the GUI and other callers.
"""
import os
import tempfile
from pathlib import Path
import xlsxwriter
from xlsxwriter.worksheet import Worksheet

from checklist import get_project_levels
from primary_document import findings_sheet_name
from project_information import summarize_project_information
from workbook_styles import Styles
from workbook_dashboard import populate_dashboard
from workbook_checklist import create_level_sheet
from workbook_reports import (create_project_summary, create_information_review,
                              create_inventory, create_hsg_findings, create_legacy_reports)


def _generate(output, project_name, populate):
    if not hasattr(Worksheet, 'insert_checkbox'):
        raise RuntimeError('Native Excel checkboxes require XlsxWriter 3.2.9 or later. Install requirements.txt.')
    target = Path(output)
    # Build in the destination directory and only replace the target on success.
    # A failed export must not destroy an existing working workbook.
    fd, temporary = tempfile.mkstemp(prefix='.sdp_', suffix='.xlsx', dir=target.parent)
    os.close(fd)
    try:
        with xlsxwriter.Workbook(temporary, {'strings_to_formulas': False,
                                             'strings_to_urls': False,
                                             'strings_to_numbers': False}) as wb:
            wb.set_calc_mode('auto')
            wb.set_properties({'title': f'Structural Design | {project_name}',
                               'subject': 'Design and verification checklist',
                               'author': 'Structural Design Project Analyzer',
                               'comments': 'Extracted information requires designer verification.'})
            populate(wb, Styles(wb))
        os.replace(temporary, target)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def create_design_workbook(rows, output, project_name, findings=None, issues=None, setup=None):
    """Generate the professional checklist workbook with clickable Boolean cells."""
    rows, findings, issues, setup = list(rows), list(findings or []), list(issues or []), list(setup or [])
    def populate(wb, styles):
        info = summarize_project_information(setup)
        dashboard = wb.add_worksheet('Master Checklist')
        create_project_summary(wb, styles, rows, project_name, setup)
        streams = [create_level_sheet(wb, styles, level, project_name, setup, info)
                   for level in get_project_levels(rows)]
        create_information_review(wb, styles, setup, issues, project_name)
        create_inventory(wb, styles, rows, project_name)
        if findings:
            create_hsg_findings(wb, styles, findings, project_name, name=findings_sheet_name(rows))
        populate_dashboard(dashboard, styles, project_name, streams, rows, bool(findings), info)
    _generate(output, project_name, populate)


def export_workbook(rows, output, project_name, findings=None, issues=None, setup=None):
    """Retain the original inventory-only export entry point."""
    rows, findings, issues, setup = list(rows), list(findings or []), list(issues or []), list(setup or [])
    _generate(output, project_name, lambda wb, styles: create_legacy_reports(
        wb, styles, rows, project_name, findings, issues, setup))
