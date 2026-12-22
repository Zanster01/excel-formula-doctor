"""CLI: python -m excel_formula_doctor "=VLOOKUP(A2,Sheet1!A:D,5)" """
from __future__ import annotations

import argparse
import json
import sys

from .doctor import diagnose, format_diagnosis


def main(argv=None) -> int:
    p = argparse.ArgumentParser(
        prog="excel-formula-doctor",
        description="Broken Excel formula paste karo — galti Hinglish mein "
                    "samjho, sudhara formula pao. 100% offline, stdlib only.")
    p.add_argument("formula", nargs="?", help='e.g. "=SUM(A1:A10"  (use - to read stdin)')
    p.add_argument("--cell", help="cell this formula lives in, for circular check, e.g. B2")
    p.add_argument("--file", help="file with one formula per line (# = comment)")
    p.add_argument("--json", action="store_true", help="machine-readable output")
    args = p.parse_args(argv)

    formulas: list[str] = []
    if args.file:
        with open(args.file, encoding="utf-8") as fh:
            formulas = [ln.strip() for ln in fh
                        if ln.strip() and not ln.strip().startswith("#")]
    elif args.formula == "-" or args.formula is None:
        if sys.stdin.isatty() and args.formula is None:
            p.print_help()
            return 2
        formulas = [ln.strip() for ln in sys.stdin if ln.strip()]
    else:
        formulas = [args.formula]

    results = [diagnose(f, cell=args.cell) for f in formulas]
    if args.json:
        print(json.dumps([r.to_dict() for r in results], indent=2, ensure_ascii=False))
    else:
        print("\n\n".join(format_diagnosis(r) for r in results))
    # Exit 1 if any formula has a hard error, so scripts/CI can gate on it.
    return 0 if all(r.ok for r in results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
