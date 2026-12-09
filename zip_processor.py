
"""Project ZIP archive processing and inventory generation."""

import hashlib
import re
import zipfile

from collections import defaultdict
from pathlib import Path, PurePosixPath

from config import (
    VOID_PARTS,
    HASH_BLOCK_SIZE,
)

from document_classifier import (
    classify,
    is_calcs_folder,
)


def allowed_path(parts):
    """Determine whether a file is inside an allowed project folder."""

    folders = parts[:-1]

    if any(
        part.casefold() in VOID_PARTS
        for part in folders
    ):
        return False

    if len(folders) <= 1:
        return True

    return (
        len(folders) == 2
        and re.sub(
            r"[^a-z0-9]",
            "",
            folders[0].casefold(),
        ) == "shopdrawings"
        and is_calcs_folder(folders[1])
    )


def analyze_zip(
    path,
    progress_callback=None,
    check_cancelled=None,
):
    """Scan and hash included ZIP members in one pass."""

    rows = []
    hashes = defaultdict(list)

    def check():

        if check_cancelled is not None:
            check_cancelled()

    def report(fraction, detail):

        if progress_callback is not None:

            progress_callback(
                max(0.0, min(1.0, fraction)),
                detail,
            )

    check()

    with zipfile.ZipFile(path) as archive:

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

        wrapper = bool(
            paths and all(
                len(parts) >= 2
                and parts[0] == paths[0][0]
                for parts in paths
            )
        )

        included = []

        for item, raw_parts in zip(files, paths):

            check()

            parts = raw_parts[1:] if wrapper else raw_parts

            if parts and allowed_path(parts):

                included.append((item, parts))

        total_files = len(included)

        total_bytes = sum(
            max(1, item.file_size)
            for item, _ in included
        )

        processed_bytes = 0

        report(
            0,
            f"{total_files} included files; "
            f"{len(files) - total_files} excluded.",
        )

        for file_number, (item, parts) in enumerate(
            included,
            1,
        ):

            check()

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
                set(
                    part.casefold()
                    for part in parts[:-1]
                ) & VOID_PARTS
            )

            detail = (
                f"File {file_number}/{total_files}: "
                f"{filename}"
            )

            report(
                processed_bytes / max(1, total_bytes),
                detail,
            )

            digest_builder = hashlib.sha256()

            file_bytes = 0

            try:

                with archive.open(item) as src:

                    while True:

                        check()

                        block = src.read(HASH_BLOCK_SIZE)

                        if not block:
                            break

                        digest_builder.update(block)

                        block_size = len(block)

                        file_bytes += block_size
                        processed_bytes += block_size

                        report(
                            processed_bytes
                            / max(1, total_bytes),
                            detail,
                        )

            except zipfile.BadZipFile as exc:

                raise ValueError(
                    f"Damaged ZIP member: {filename}. "
                    f"{exc}"
                ) from exc

            if file_bytes == 0:
                processed_bytes += 1

            digest = digest_builder.hexdigest()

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

                # Preserve the original ZIP member name so that
                # the HSG extractor can retrieve the same member.
                "Path Within ZIP": item.filename,
            })

    # Identify files with identical contents.

    for indices in hashes.values():

        check()

        if len(indices) > 1:

            status = (
                f"Identical content ({len(indices)} copies)"
            )

        else:

            status = "Unique content"

        for index in indices:

            rows[index]["Duplicate Status"] = status

    # Identify same-name documents with different contents.

    by_name = defaultdict(set)

    for row in rows:

        check()

        by_name[
            row["Filename"].lower()
        ].add(row["SHA256"])

    for row in rows:

        check()

        if len(
            by_name[row["Filename"].lower()]
        ) > 1:

            row["Duplicate Status"] += (
                "; same name, different content"
            )

    report(
        1.0,
        f"Completed inventory of {len(rows)} documents.",
    )

    return rows
