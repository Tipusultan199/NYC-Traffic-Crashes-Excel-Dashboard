"""Patch and validate dashboard slicer layout in an Excel Open XML package.

Excel 16.0.20625 can hang when a hidden COM automation instance sets a
Slicer's NumberOfColumns or RowHeight.  The build therefore creates slicers at
their final outer size and this script writes the equivalent Open XML view
attributes after Excel has closed the workbook.

Usage:
    python -I patch_slicers.py path/to/workbook.xlsm
    python -I patch_slicers.py --check path/to/workbook.xlsm
"""

from __future__ import annotations

import argparse
import os
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path


SLICER_LAYOUT = {
    "slcBorough": 2,
    "slcSeverity": 1,
    "slcDayType": 1,
    "slcVehicle": 3,
}
ROW_HEIGHT_EMU = 15 * 12_700
SLICER_STYLE = "SlicerStyleLight1"


class SlicerPatchError(RuntimeError):
    """Raised when the workbook does not contain the expected slicer parts."""


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def is_slicer_part(name: str) -> bool:
    path = name.replace("\\", "/").lower()
    return path.startswith("xl/slicers/") and path.endswith(".xml")


def update_part(data: bytes, *, mutate: bool) -> tuple[bytes, list[str]]:
    root = ET.fromstring(data)
    found: list[str] = []
    for element in root.iter():
        if local_name(element.tag) != "slicer":
            continue
        name = element.get("name")
        if name not in SLICER_LAYOUT:
            continue
        found.append(name)
        if not mutate:
            expected = {
                "columnCount": str(SLICER_LAYOUT[name]),
                "rowHeight": str(ROW_HEIGHT_EMU),
                "style": SLICER_STYLE,
            }
            actual = {key: element.get(key) for key in expected}
            if actual != expected:
                raise SlicerPatchError(
                    f"{name} layout is {actual}; expected {expected}"
                )
    if not mutate or not found:
        return data, found

    # Preserve Excel's original namespace declarations byte-for-byte.  In
    # particular, mc:Ignorable can name a prefix that ElementTree otherwise
    # considers unused and drops during serialization.
    text = data.decode("utf-8-sig")
    had_bom = data.startswith(b"\xef\xbb\xbf")
    slicer_tag = re.compile(r"<(?:[A-Za-z_][\w.-]*:)?slicer(?=\s)[^>]*>")

    def set_attribute(tag: str, key: str, value: str) -> str:
        attribute = re.compile(
            rf"(\s{re.escape(key)}\s*=\s*)([\"'])(.*?)\2", re.DOTALL
        )
        if attribute.search(tag):
            return attribute.sub(rf"\g<1>\g<2>{value}\g<2>", tag, count=1)
        insert_at = tag.rfind("/>")
        if insert_at < 0:
            insert_at = tag.rfind(">")
        return tag[:insert_at] + f' {key}="{value}"' + tag[insert_at:]

    def patch_tag(match: re.Match[str]) -> str:
        tag = match.group(0)
        name_match = re.search(r"\sname\s*=\s*([\"'])(.*?)\1", tag, re.DOTALL)
        if not name_match or name_match.group(2) not in SLICER_LAYOUT:
            return tag
        name = name_match.group(2)
        tag = set_attribute(tag, "columnCount", str(SLICER_LAYOUT[name]))
        tag = set_attribute(tag, "rowHeight", str(ROW_HEIGHT_EMU))
        return set_attribute(tag, "style", SLICER_STYLE)

    patched = slicer_tag.sub(patch_tag, text).encode("utf-8")
    if had_bom:
        patched = b"\xef\xbb\xbf" + patched
    return patched, found


def validate_found(found: list[str]) -> None:
    counts = Counter(found)
    missing = sorted(set(SLICER_LAYOUT) - set(counts))
    duplicates = sorted(name for name, count in counts.items() if count != 1)
    if missing or duplicates:
        details = []
        if missing:
            details.append("missing " + ", ".join(missing))
        if duplicates:
            details.append("duplicated " + ", ".join(duplicates))
        raise SlicerPatchError("Unexpected slicer parts: " + "; ".join(details))


def validate_workbook(workbook: Path) -> None:
    found: list[str] = []
    with zipfile.ZipFile(workbook, "r") as source:
        bad_member = source.testzip()
        if bad_member:
            raise SlicerPatchError(f"ZIP CRC check failed for {bad_member}")
        for info in source.infolist():
            if is_slicer_part(info.filename):
                _, names = update_part(source.read(info), mutate=False)
                found.extend(names)
    validate_found(found)


def patch_workbook(workbook: Path) -> None:
    found: list[str] = []
    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            prefix=workbook.stem + "_",
            suffix=workbook.suffix,
            dir=workbook.parent,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)

        with zipfile.ZipFile(workbook, "r") as source, zipfile.ZipFile(
            temp_path, "w", allowZip64=True
        ) as target:
            for info in source.infolist():
                data = source.read(info)
                if is_slicer_part(info.filename):
                    data, names = update_part(data, mutate=True)
                    found.extend(names)
                target.writestr(info, data)

        validate_found(found)
        validate_workbook(temp_path)
        os.replace(temp_path, workbook)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--check",
        action="store_true",
        help="validate the expected slicer layout without changing the workbook",
    )
    parser.add_argument("workbook", type=Path)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    workbook = args.workbook.resolve()
    if not workbook.is_file():
        raise SystemExit(f"Workbook not found: {workbook}")
    if not zipfile.is_zipfile(workbook):
        raise SystemExit(f"Not an Open XML workbook: {workbook}")

    try:
        if args.check:
            validate_workbook(workbook)
            action = "Validated"
        else:
            patch_workbook(workbook)
            action = "Patched and validated"
    except (OSError, ET.ParseError, zipfile.BadZipFile, SlicerPatchError) as exc:
        raise SystemExit(f"Slicer patch failed: {exc}") from exc

    summary = ", ".join(
        f"{name}={columns} column{'s' if columns != 1 else ''}"
        for name, columns in SLICER_LAYOUT.items()
    )
    print(f"{action} {workbook.name}: {summary}; row height=15 pt")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
