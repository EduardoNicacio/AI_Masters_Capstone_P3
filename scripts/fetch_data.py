"""Download the UCI Adult dataset and combine its two files into adult.csv.

The official archive at https://archive.ics.uci.edu/dataset/2/adult
(Becker & Kohavi, 1996; CC BY 4.0) is a ZIP file that holds two data files:
``adult.data`` (the usual training file) and ``adult.test`` (the usual test
file). This script downloads that ZIP into ``data/raw/`` (git-ignored),
extracts both files, and writes a single ``adult.csv`` in the repository root.

The only changes made to the data are formatting changes:

* a header row with the 15 column names from the dataset documentation;
* the non-data first line of ``adult.test`` ("|1x3 Cross validator") is skipped;
* surrounding whitespace around every field is stripped;
* the trailing period on the ``adult.test`` labels (">50K." / "<=50K.") is removed.

Missing values (``?``) and duplicate rows are left untouched on purpose; the
notebook decides how to treat them.

Run from the repository root with:
    .venv\\Scripts\\python.exe scripts\\fetch_data.py
"""

from __future__ import annotations

import csv
import sys
import urllib.request
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = REPO_ROOT / "data" / "raw"
ARCHIVE_URL = "https://archive.ics.uci.edu/static/public/2/adult.zip"
ARCHIVE_PATH = RAW_DIR / "adult.zip"
OUTPUT_PATH = REPO_ROOT / "adult.csv"

# Column names follow the variable table on the UCI dataset page.
COLUMNS = [
    "age",
    "workclass",
    "fnlwgt",
    "education",
    "education-num",
    "marital-status",
    "occupation",
    "relationship",
    "race",
    "sex",
    "capital-gain",
    "capital-loss",
    "hours-per-week",
    "native-country",
    "income",
]

NON_DATA_TEST_LINE = "|1x3 Cross validator"


def download_archive(archive_path: Path, url: str = ARCHIVE_URL) -> None:
    """Download the official UCI ZIP archive unless it is already on disk."""
    archive_path.parent.mkdir(parents=True, exist_ok=True)
    if archive_path.exists() and archive_path.stat().st_size > 0:
        print(f"Using cached archive: {archive_path}")
        return
    print(f"Downloading {url} -> {archive_path}")
    urllib.request.urlretrieve(url, archive_path)


def extract_member(archive: zipfile.ZipFile, name: str, destination: Path) -> Path:
    """Extract one member of the ZIP archive and return its path."""
    target = destination / name
    with archive.open(name) as source, open(target, "wb") as sink:
        sink.write(source.read())
    return target


def parse_rows(path: Path, *, skip_first_line: bool, strip_label_period: bool) -> list[list[str]]:
    """Read one UCI text file into rows of 15 stripped fields."""
    rows: list[list[str]] = []
    with open(path, encoding="utf-8") as handle:
        lines = handle.read().splitlines()
    if skip_first_line:
        # adult.test starts with a non-data line that names the cross-validation fold.
        if lines[0].strip() != NON_DATA_TEST_LINE:
            raise ValueError(f"Unexpected first line in {path.name}: {lines[0]!r}")
        lines = lines[1:]
    for line_number, line in enumerate(lines, start=1):
        if not line.strip():
            continue
        fields = [field.strip() for field in line.split(",")]
        if len(fields) != len(COLUMNS):
            raise ValueError(f"{path.name} line {line_number}: expected {len(COLUMNS)} fields, got {len(fields)}")
        if strip_label_period and fields[-1].endswith("."):
            fields[-1] = fields[-1][:-1]
        rows.append(fields)
    return rows


def main() -> int:
    """Build adult.csv from the two files inside the official UCI archive."""
    download_archive(ARCHIVE_PATH)
    with zipfile.ZipFile(ARCHIVE_PATH) as archive:
        names = set(archive.namelist())
        for required in ("adult.data", "adult.test"):
            if required not in names:
                raise FileNotFoundError(f"{required} not found in {ARCHIVE_PATH}")
        data_path = extract_member(archive, "adult.data", RAW_DIR)
        test_path = extract_member(archive, "adult.test", RAW_DIR)

    train_rows = parse_rows(data_path, skip_first_line=False, strip_label_period=False)
    test_rows = parse_rows(test_path, skip_first_line=True, strip_label_period=True)
    rows = train_rows + test_rows

    with open(OUTPUT_PATH, "w", encoding="utf-8", newline="") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(COLUMNS)
        writer.writerows(rows)

    print(f"adult.data rows: {len(train_rows)}")
    print(f"adult.test rows: {len(test_rows)}")
    print(f"Wrote {OUTPUT_PATH} with {len(rows)} data rows and {len(COLUMNS)} columns")
    return 0


if __name__ == "__main__":
    sys.exit(main())
