
"""Reserved for future PDF document extraction.

Planned functionality:

    - C Plan information extraction
    - DRJ engineering document extraction
    - DRJ placement drawing extraction
    - PDF text extraction
    - Drawing sheet identification
    - Page-level source tracking
    - Structural design criteria extraction
    - Cross-document information verification

This module is not yet integrated into the analysis workflow.
"""


PDF_EXTRACTION_ENABLED = False


def extract_pdf(path, inventory_rows):
    """
    Reserved interface for PDF extraction.

    Expected future return format:

        findings, issues, setup

    PDF extraction must not imply engineering approval.
    All extracted information will require designer verification.
    """

    raise NotImplementedError(
        "PDF extraction is not implemented in this version."
    )
