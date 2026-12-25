#!/usr/bin/env python3
"""Legal library refresh helper.

This script documents and partially automates the refresh of the consolidated
law texts used by the workbook. It does NOT download from the internet; instead
it normalises a locally saved HTML/JSON snapshot into the JSON form consumed by
the build and audit tools.

Expected input: a JSON file mapping article number -> full Arabic text, e.g.
    {"1": "في تطبيق أحكام...", "2": "..."}

Steps performed:
  1. Load the snapshot.
  2. Normalise whitespace (collapse newlines/multiple spaces).
  3. Write a cleaned JSON file next to the input.

Usage:
    python tools/refresh_legal.py --input /tmp/law-148-2019.json --output /tmp/law-148-2019.cleaned.json

To add a new law, save its consolidated text as JSON and add its rows to a
legal_extra*.py module, then bump the version and add a changelog row.
"""
import argparse
import json
import re
import sys


def norm(s):
    return re.sub(r"\s+", " ", s).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    data = json.load(open(args.input, encoding="utf-8"))
    if not isinstance(data, dict):
        print("Input must be a JSON object mapping article number -> text", file=sys.stderr)
        sys.exit(1)

    cleaned = {k: norm(v) for k, v in data.items()}
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(cleaned, f, ensure_ascii=False, indent=2)
    print(f"Wrote {len(cleaned)} articles to {args.output}")


if __name__ == "__main__":
    main()
