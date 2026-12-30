#!/usr/bin/env python3
"""Three-state safe entrypoint delegating directly to adapt_deck_cli Turn-1 deterministic pipeline."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.dont_write_bytecode = True
_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from adapt_deck_cli import execute_run_all  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser(description="Safe 3-state wrapper for academic slide adaptation")
    ap.add_argument("--case", type=Path, default=None)
    ap.add_argument("--input", type=Path, default=None)
    ap.add_argument("--output", type=Path, default=Path("/app/output/result.json"))
    ap.add_argument("--work", type=Path, default=None)
    args = ap.parse_args()

    out_dir = args.output.parent if args.output.suffix.lower() == ".json" else args.output
    work_dir = args.work if args.work is not None else (out_dir.parent / "work")
    execute_run_all(args.case, args.input, work_dir, out_dir, autofix=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
