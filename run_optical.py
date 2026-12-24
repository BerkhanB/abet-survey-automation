"""Process scanned optical_v1 ABET and graduate survey TIFFs in parallel (Python)."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from abet_process_optical_scans import process_optical_term  # noqa: E402

TERM_RE = re.compile(r"^\d{4}_(Spring|Summer|Fall|Winter)$")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("term", help="Semester folder name, for example 2026_Fall")
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Write alignment overlays and per-bubble fill fraction CSV diagnostics",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=None,
        help="Number of parallel worker processes (default: CPU count, capped at scan count)",
    )
    parser.add_argument(
        "--template-dir",
        type=Path,
        default=ROOT / "templates" / "optical_v1",
        help="Directory containing *_Survey.json optical template coordinate files",
    )
    parser.add_argument(
        "--term-dir",
        type=Path,
        default=None,
        help="Optional override for the term directory (default: terms/<term>)",
    )
    args = parser.parse_args()

    if not TERM_RE.fullmatch(args.term):
        parser.error("Use a term such as 2026_Fall.")
    if args.workers is not None and args.workers < 1:
        parser.error("--workers must be at least 1.")

    term_dir = args.term_dir if args.term_dir is not None else (ROOT / "terms" / args.term)
    process_optical_term(
        term=args.term,
        term_dir=term_dir,
        template_dir=args.template_dir,
        debug_mode=args.debug,
        workers=args.workers,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

