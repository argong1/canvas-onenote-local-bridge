"""Extract text from a local OneNote cached PDF using the bundled pypdf package."""
from __future__ import annotations

import sys
from pypdf import PdfReader


def main() -> int:
    if len(sys.argv) != 2:
        raise SystemExit("usage: extract_pdf.py FILE.pdf")
    reader = PdfReader(sys.argv[1])
    print("\n\n".join((page.extract_text() or "") for page in reader.pages))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

