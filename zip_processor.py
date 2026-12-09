
"""Project ZIP archive processing and inventory generation."""

import hashlib
import re
import zipfile

from collections import defaultdict
from pathlib import Path, PurePosixPath

from config import VOID_PARTS
from document_classifier import classify, is_calcs_folder


def allowed_path(parts):
    """
    Determine whether a file is inside an allowed project folder.

    Parts are relative to the project root, including the filename.
    """

    folders = parts[:-1]

    if any(
        part.casefold() in VOID_PARTS
        for part in folders
    ):
        return False

    if len(folders) <= 1:
        return True

    # Allow an additional calculation folder under Shop Drawings.

    return (
        len(folders) == 2
        and re.sub(
            r"[^a-z0-9]",
            "",
            folders[0].casefold(),
        ) == "shopdrawings"
        and is_calcs_folder(folders[1])
    )


def analyze_zip(path):
    """Scan a ZIP archive without extracting files to disk."""

    rows = []
    hashes = defaultdict(list)

    with zipfile.ZipFile(path) as archive:

        if archive.testzip() is not None:
            raise ValueError(
                "ZIP contains a damaged member. "
                "No inventory was generated."
            )

        files = [
            item
            for item in archive.infolist()
            if not item.is_dir()
        ]

        paths = [
            PurePosixPath(
                item.filename.replace("\\", "/")
            ).parts
            for item in files
        ]

        # Detect a common project wrapper directory.

        wrapper = bool(
            paths and all(
                len(parts) >= 2
                and parts[0] == paths[0][0]
                for parts in paths
            )
        )

        for item, raw_parts in zip(files, paths):

            parts = raw_parts[1:] if wrapper else raw_parts

            if not parts or not allowed_path(parts):
                continue

            internal = item.filename.replace("\\", "/")
            filename = parts[-1]

            folder = (
                "/".join(parts[:-1])
                or "Project Root"
            )

            category, level, stage = classify(
                filename,
                folder,
            )

            void = bool(
                set(x.lower() for x in parts[:-1])
                & VOID_PARTS
            )

            # Calculate a content hash without extracting the file.

            h = hashlib.sha256()

            with archive.open(item) as src:

                for block in iter(
                    lambda: src.read(1024 * 1024),
                    b"",
                ):
                    h.update(block)

            digest = h.hexdigest()

            index = len(rows)

            hashes[digest].append(index)

            rows.append({
                "Category": category,
                "Level": level or "General",
                "Stage": stage,
                "Filename": filename,
                "Folder": folder,
                "Extension": Path(filename).suffix.lower(),
                "Size (KB)": round(item.file_size / 1024, 1),
                "Document Status": (
                    "Review: void/superseded folder"
                    if void else
                    "Candidate: verify revision"
                ),
                "Duplicate Status": "",
                "SHA256": digest,
                "Path Within ZIP": internal,
            })

    # Identify files containing identical content.

    for indices in hashes.values():

        if len(indices) > 1:

            for index in indices:

                rows[index]["Duplicate Status"] = (
                    f"Identical content ({len(indices)} copies)"
                )

        else:

            rows[indices[0]]["Duplicate Status"] = (
                "Unique content"
            )

    # Identify same-name files with different content.

    by_name = defaultdict(set)

    for row in rows:

        by_name[
            row["Filename"].lower()
        ].add(row["SHA256"])

    for row in rows:

        if len(
            by_name[row["Filename"].lower()]
        ) > 1:

            row["Duplicate Status"] += (
                "; same name, different content"
            )

    return rows
