"""Remove personal and machine-specific metadata that Excel adds when it saves the workbook.

Excel writes the signed-in account name into docProps/core.xml (lastModifiedBy) and the local folder
of the file into xl/workbook.xml (x15ac:absPath). Neither belongs in a published file. This script
rewrites only those two XML parts inside the .xlsx package, so formulas and cached values are kept.

Usage: python scripts/clean_metadata.py [path/to/workbook.xlsx]
"""
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

import common as C

ABS_PATH = re.compile(r"<mc:AlternateContent[^>]*>\s*<mc:Choice Requires=\"x15\">\s*<x15ac:absPath[^>]*/>\s*"
                      r"</mc:Choice>\s*</mc:AlternateContent>")
PEOPLE = re.compile(r"<(dc:creator|cp:lastModifiedBy)>[^<]*</\1>")


def scrub_core(xml: str) -> str:
    return PEOPLE.sub(lambda m: f"<{m.group(1)}></{m.group(1)}>", xml)


def scrub_workbook(xml: str) -> str:
    return ABS_PATH.sub("", xml)


def clean(path: Path) -> None:
    tmp = Path(tempfile.mkdtemp()) / path.name
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "docProps/core.xml":
                data = scrub_core(data.decode("utf-8")).encode("utf-8")
            elif item.filename == "xl/workbook.xml":
                data = scrub_workbook(data.decode("utf-8")).encode("utf-8")
            dst.writestr(item, data)
    shutil.move(tmp, path)
    shutil.rmtree(tmp.parent, ignore_errors=True)


def main() -> None:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else C.WORKBOOK
    clean(path)
    with zipfile.ZipFile(path) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        book = z.read("xl/workbook.xml").decode("utf-8")
    assert "<cp:lastModifiedBy></cp:lastModifiedBy>" in core or "lastModifiedBy" not in core
    assert "absPath" not in book
    print(f"clean_metadata: removed author names and local paths from {path.name}")


if __name__ == "__main__":
    main()
