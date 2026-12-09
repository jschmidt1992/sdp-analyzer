
"""Read-only HSG workbook information extraction."""

import io
import zipfile

from openpyxl import load_workbook

from config import (
    MAX_HSG_FILE_SIZE,
    MAX_HSG_ROWS,
    MAX_HSG_COLUMNS,
    MAX_HSG_FINDINGS,
)

from field_mappings import (
    CRITICAL_FIELDS,
    HSG_SHEET_WORDS,
    HSG_KEYWORDS,
    WALL_SHEATHING_FALLBACK,
    norm_label,
)


def critical_candidates(sheet, filename, source):
    """Extract mapped fields from the Critical Information sheet."""

    output = []

    for (
        category,
        field,
        label_cell,
        expected,
        candidates,
    ) in CRITICAL_FIELDS:

        actual = norm_label(sheet[label_cell].value)

        if norm_label(expected) not in actual:

            output.append([
                category,
                field,
                "",
                sheet.title,
                label_cell,
                "",
                "Label mismatch - review",
                filename,
                source,
            ])

            continue

        values = [
            (cell, str(sheet[cell].value).strip())
            for cell in candidates
            if sheet[cell].value not in (None, "")
        ]

        if not values:

            output.append([
                category,
                field,
                "",
                sheet.title,
                label_cell,
                ", ".join(candidates),
                "Missing / blank",
                filename,
                source,
            ])

            continue

        address, value = values[0]

        status = (
            "Conflict - review"
            if len(set(v for _, v in values)) > 1
            else "Candidate - designer verify"
        )

        output.append([
            category,
            field,
            value[:800],
            sheet.title,
            label_cell,
            address,
            status,
            filename,
            source,
        ])

    # Consolidate identical notes while retaining source cells.

    seen = {}
    deduped = []

    for row in output:

        if (
            row[0] == "Special Notes"
            and row[2]
            and row[6] == "Candidate - designer verify"
        ):

            key = norm_label(row[2])

            if key in seen:

                existing = deduped[seen[key]]

                existing[4] += "; " + row[4]
                existing[5] += "; " + row[5]

                existing[6] = (
                    "Consolidated duplicate - designer verify"
                )

                continue

            seen[key] = len(deduped)

        deduped.append(row)

    return deduped


def apply_wall_sheathing_fallback(book, setup, source):
    """Use the Production sheet when the primary field is blank."""

    mapping = WALL_SHEATHING_FALLBACK

    sheathing = next(
        (
            row
            for row in setup
            if row[1] == mapping["field"]
            and row[8] == source
        ),
        None,
    )

    if not sheathing:
        return

    if sheathing[6] != "Missing / blank":
        return

    if mapping["worksheet"] not in book.sheetnames:
        return

    production = book[mapping["worksheet"]]

    label = production[mapping["label_cell"]].value
    value = production[mapping["value_cell"]].value

    if (
        mapping["expected_label"] in norm_label(label)
        and value not in (None, "")
    ):

        sheathing[2] = str(value)
        sheathing[3] = mapping["worksheet"]
        sheathing[4] = mapping["label_cell"]
        sheathing[5] = mapping["value_cell"]

        sheathing[6] = (
            "Secondary Production source - designer verify"
        )


def extract_hsg(path, inventory_rows):
    """
    Read HSG XLSX/XLSM files contained in a project ZIP.

    Original documents are not modified.
    Macros are not executed.

    Returns:
        findings, issues, setup
    """

    findings = []
    issues = []
    setup = []

    candidates = [
        row
        for row in inventory_rows
        if row["Category"] == "HSG"
        and row["Extension"] in (".xlsm", ".xlsx")
    ]

    if not candidates:

        issues.append(
            "No HSG Excel workbook found in scanned folders; "
            "HSG PDFs are not parsed."
        )

        return findings, issues, setup

    with zipfile.ZipFile(path) as archive:

        for entry in candidates:

            source = entry["Path Within ZIP"]

            try:

                info = archive.getinfo(source)

                if info.file_size > MAX_HSG_FILE_SIZE:

                    issues.append(
                        source
                        + ": exceeds 80 MB uncompressed safety limit."
                    )

                    continue

                content = archive.read(info)

                book = load_workbook(
                    io.BytesIO(content),
                    read_only=True,
                    data_only=True,
                    keep_links=False,
                )

                try:

                    for sheet in book:

                        # Primary mapped Critical Information fields.

                        if "critical" in sheet.title.casefold():

                            setup.extend(
                                critical_candidates(
                                    sheet,
                                    entry["Filename"],
                                    source,
                                )
                            )

                            apply_wall_sheathing_fallback(
                                book,
                                setup,
                                source,
                            )

                            continue

                        # Secondary keyword-based extraction.

                        if not any(
                            word in sheet.title.casefold()
                            for word in HSG_SHEET_WORDS
                        ):
                            continue

                        if (
                            sheet.max_row
                            and sheet.max_row > MAX_HSG_ROWS
                        ):

                            issues.append(
                                source
                                + " / "
                                + sheet.title
                                + ": sheet too large; skipped."
                            )

                            continue

                        for row in sheet.iter_rows(
                            min_row=1,
                            max_row=min(
                                sheet.max_row or 1,
                                MAX_HSG_ROWS,
                            ),
                            max_col=min(
                                sheet.max_column or 1,
                                MAX_HSG_COLUMNS,
                            ),
                        ):

                            for pos, cell in enumerate(row[:-1]):

                                label = cell.value

                                if not isinstance(label, str):
                                    continue

                                label = label.strip()

                                if not (3 <= len(label) <= 100):
                                    continue

                                if not any(
                                    word in label.casefold()
                                    for word in HSG_KEYWORDS
                                ):
                                    continue

                                neighbor = row[pos + 1]
                                value = neighbor.value

                                if value is None or value == "":
                                    continue

                                if (
                                    isinstance(value, str)
                                    and value.lstrip().startswith("=")
                                ):
                                    value = "'" + value

                                if (
                                    isinstance(value, str)
                                    and len(value) > 600
                                ):
                                    value = (
                                        value[:600] + " [truncated]"
                                    )

                                findings.append([
                                    entry["Filename"],
                                    sheet.title,
                                    cell.coordinate,
                                    label,
                                    neighbor.coordinate,
                                    str(value),
                                    "Candidate - designer verification required",
                                    source,
                                ])

                                if len(findings) >= MAX_HSG_FINDINGS:

                                    issues.append(
                                        f"Reached {MAX_HSG_FINDINGS} "
                                        "extracted entries; "
                                        "remaining cells skipped."
                                    )

                                    return findings, issues, setup

                finally:

                    book.close()

            except Exception as exc:

                issues.append(
                    source
                    + ": could not read HSG ("
                    + str(exc)[:180]
                    + ")"
                )

    if not findings:

        issues.append(
            "No adjacent labeled values found; "
            "layout may use merged or distant fields."
        )

    return findings, issues, setup
