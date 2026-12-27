"""Italicize N, p and V in the report body (APA 7). Run after build_report.py."""

import copy
import re
import sys

from docx import Document
from docx.text.run import Run

SYMBOL = re.compile(r"(\bN(?= =)|\bp(?= [<=]| value)|\bV(?= =)|(?<=Cramér's )V\b|(?<=Cramér’s )V\b)")


def italicize(run):
    """Split a run so that each statistical symbol sits in its own italic run."""
    text = run.text.replace("p-value", "p value")
    parts = SYMBOL.split(text)
    if len(parts) == 1:
        if text != run.text:
            run.text = text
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


def main(path):
    """Apply italics to every paragraph before the References heading."""
    document = Document(path)
    total = 0
    for paragraph in document.paragraphs:
        if paragraph.text.strip() == "References":
            break
        for run in list(paragraph.runs):
            if run.text:
                total += italicize(run)
    document.save(path)
    print(f"Italicized {total} symbols in {path}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "report/module_summary.docx")