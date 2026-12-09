
# Structural Design Project Analyzer

Version 0.7.0

## Overview

The Structural Design Project Analyzer assists structural
designers with project document organization, information
extraction, checklist generation, and design progress tracking.

The application analyzes project ZIP archives and generates
Excel workbooks containing project information and
structural design checklists.

## Features

- Project ZIP archive scanning
- Document classification
- Structural level identification
- Duplicate document detection
- SHA256 content verification
- HSG workbook extraction
- Critical Information field mapping
- Production worksheet fallback extraction
- Source document and cell tracking
- CHECK LIST-2026 task generation
- Structural workstream progress tracking
- Master Checklist dashboard
- Excel workbook export
- Formula injection protection
- Automatic Excel recalculation

## Application Architecture

| Module | Responsibility |
|---|---|
| main.py | Application entry point |
| gui.py | Windows graphical interface |
| config.py | Application settings |
| zip_processor.py | ZIP scanning and duplicate detection |
| document_classifier.py | Document identification |
| hsg_extractor.py | HSG information extraction |
| field_mappings.py | HSG field definitions |
| workbook_generator.py | Excel workbook generation |
| checklist.py | Structural design checklist definitions |
| pdf_extractor.py | Future PDF extraction |
| StructuralDesignAnalyzer.py | Compatibility launcher |

## Installation

Install Python and the required dependencies:

    python -m pip install -r requirements.txt

## Running the Application

    python main.py

The legacy application entry point is also supported:

    python StructuralDesignAnalyzer.py

## Workflow

1. Select a project ZIP archive.
2. Analyze the project.
3. Review the document inventory.
4. Export the structural design Excel workbook.
5. Verify extracted project information.
6. Complete applicable structural design checklist tasks.
7. Monitor progress using the Master Checklist.

## Development Roadmap

- Modular application architecture
- Improved HSG field mapping
- C Plan PDF extraction
- DRJ document extraction
- DRJ placement drawing extraction
- Cross-document information verification
- Structural design criteria review
- Improved checklist automation
- Automated regression testing

## Limitations

The application is a structural design workflow assistance
tool. It does not provide engineering approval.

All extracted information, structural design criteria,
document revisions, and checklist tasks require verification
by qualified personnel.

Original source documents are not modified.
Excel macros are not executed.

## Version History

### 0.7.0

- Separated application into independent modules.
- Centralized application configuration.
- Centralized HSG field mappings.
- Centralized structural design checklist definitions.
- Separated workbook generation responsibilities.
- Retained Excel formula integrity protection.
- Added a placeholder for future PDF extraction.
- Retained the original application launcher.
