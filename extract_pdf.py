"""Fallback text extractor for a local OneNote cached PDF; requires the pypdf package."""
from __future__ import annotations

import sys
from pathlib import Path

from pypdf import PdfReader


def main() -> int:
    if len(sys.argv) != 3:
        raise SystemExit("usage: extract_pdf.py FILE.pdf OUTPUT.txt")
    reader = PdfReader(sys.argv[1])
    text = "\n\n".join((page.extract_text() or "") for page in reader.pages)
    Path(sys.argv[2]).write_text(text, encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
