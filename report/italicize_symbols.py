"""Italicize statistical symbols (n, SD) in the report (APA 7).

Run after build_report.py:
    .venv\\Scripts\\python.exe report\\build_report.py
    .venv\\Scripts\\python.exe report\\italicize_symbols.py
"""

import copy
import re
import sys

from docx import Document
from docx.text.run import Run

# Statistical symbols that APA sets in italics: SD, and n only when it is used
# as a sample-size symbol followed by an equals sign (e.g., "n = 3,326").
SYMBOL = re.compile(r"(\bSD\b|\bn(?=\s*=))")


def italicize(run):
    """Split a run so that each statistical symbol sits in its own italic run."""
    text = run.text
    parts = SYMBOL.split(text)
    if len(parts) == 1:
        return 0
    last = run._r
    for index, part in enumerate(parts):
        if not part:
            continue
        element = copy.deepcopy(run._r)
        piece = Run(element, run._parent)
        piece.text = part
        if index % 2:
            piece.italic = True
        last.addnext(element)
        last = element
    run._r.getparent().remove(run._r)
    return len(parts) // 2


def italicize_paragraphs(paragraphs):
    total = 0
    for paragraph in paragraphs:
        for run in list(paragraph.runs):
            if run.text:
                total += italicize(run)
    return total


def main(path):
    """Apply italics to the body (before References) and to every table cell."""
    document = Document(path)
    body = []
    for paragraph in document.paragraphs:
        if paragraph.text.strip() == "References":
            break
        body.append(paragraph)
    total = italicize_paragraphs(body)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                total += italicize_paragraphs(cell.paragraphs)
    document.save(path)
    print(f"Italicized {total} symbols in {path}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "report/module_summary.docx")
