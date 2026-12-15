"""Run the same import and cleanup rules from a terminal or scheduled task."""

import argparse
from collections import Counter
from pathlib import Path

from cleaner import classify, export_book, export_csv, load_batch


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("sources", nargs="+", type=Path)
    p.add_argument("--key", help="Column name for missing and conflicting ID checks")
    p.add_argument("--keep-spaces", action="store_true")
    p.add_argument("--keep-duplicates", action="store_true")
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        required=True,
        help="New .xlsx report or ready-only .csv",
    )
    args = p.parse_args()
    kind = args.output.suffix.lower()
    if kind not in (".xlsx", ".csv"):
        p.error("Use a .csv or .xlsx output path")
    try:
        batch = load_batch(args.sources)
        decisions = classify(
            batch, args.key, not args.keep_spaces, not args.keep_duplicates
        )
        action = export_csv if kind == ".csv" else export_book
        action(args.output, batch.columns, decisions)
        print(dict(Counter(r.status for r in decisions)))
    except (ValueError, OSError) as exc:
        p.error(str(exc))


if __name__ == "__main__":
    main()
