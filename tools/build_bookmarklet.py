"""Build the one-line vUWS export bookmarklet from its readable source.

    py tools/build_bookmarklet.py

Reads tools/vuws_activity_export.js and writes
tools/vuws_activity_export.bookmarklet.txt: a single `javascript:` line to
paste into the bookmark's URL field.

The source sticks to block comments and explicit semicolons, so it's safe
to strip comments and indentation and drop line breaks. No minifier needed.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from urllib.parse import quote

HERE = Path(__file__).resolve().parent
SRC = HERE / "vuws_activity_export.js"
OUT = HERE / "vuws_activity_export.bookmarklet.txt"


def build(source: str) -> str:
    code = re.sub(r"/\*.*?\*/", "", source, flags=re.S)
    lines = [ln.strip() for ln in code.splitlines()]
    code = "\n".join(ln for ln in lines if ln)
    # Keep characters a browser leaves alone in a URL readable; encode the rest
    # (including newlines, %, quotes, spaces, # and non-ASCII).
    return "javascript:" + quote(code, safe="()=>{}[];,.!?:*+-_/'|&~^$")


def main() -> int:
    source = SRC.read_text(encoding="utf-8")
    if re.search(r"(?<![:\"'\\])//", re.sub(r"/\*.*?\*/", "", source, flags=re.S)):
        print("Line comment (//) found in the source - use /* ... */ instead.", file=sys.stderr)
        return 1
    OUT.write_text(build(source) + "\n", encoding="utf-8")
    print(f"Wrote {OUT.relative_to(HERE.parent)} ({OUT.stat().st_size:,} bytes)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
