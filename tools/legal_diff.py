#!/usr/bin/env python3
"""Legal diff tool.

Compares article text between two JSON source files (e.g. two snapshots of a
consolidated law) and lists added, removed and changed articles.

Usage:
    python tools/legal_diff.py --old /tmp/law-148-2019.json --new /tmp/law-148-2019.json
    python tools/legal_diff.py --old old.json --new new.json --law 148/2019
"""
import argparse
import json
import difflib
import re


def norm(s):
    return re.sub(r"\s+", " ", s).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--old", required=True)
    ap.add_argument("--new", required=True)
    ap.add_argument("--law", default="")
    ap.add_argument("--show", action="store_true", help="print unified diff for changed articles")
    args = ap.parse_args()

    old = json.load(open(args.old, encoding="utf-8"))
    new = json.load(open(args.new, encoding="utf-8"))

    old_keys = set(old.keys())
    new_keys = set(new.keys())

    added = sorted(new_keys - old_keys, key=lambda x: (len(x), x))
    removed = sorted(old_keys - new_keys, key=lambda x: (len(x), x))
    common = sorted(old_keys & new_keys, key=lambda x: (len(x), x))

    changed = []
    for k in common:
        if norm(old[k]) != norm(new[k]):
            changed.append(k)

    print(f"Law: {args.law or '(unspecified)'}")
    print(f"Articles: old={len(old_keys)} new={len(new_keys)}")
    print(f"Added:   {len(added)}  {added}")
    print(f"Removed: {len(removed)}  {removed}")
    print(f"Changed: {len(changed)}  {changed}")

    if args.show:
        for k in changed:
            print(f"\n===== Article {k} =====")
            diff = difflib.unified_diff(
                norm(old[k]).split(),
                norm(new[k]).split(),
                lineterm="",
                n=3,
            )
            print("\n".join(diff))


if __name__ == "__main__":
    main()
