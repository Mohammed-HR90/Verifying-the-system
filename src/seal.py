"""Append-only tamper-evidence chain for the delivered workbook (G-14).

A plain .xlsx cannot make its own audit trail immutable: anyone with the file can
edit a cell, and without VBA there is no place to hide a key or a signature. What
*can* be done without a macro, a server or a signing certificate is to seal every
build outside the workbook in a hash chain:

    record_hash = SHA-256(seq | sealed_utc | file | bytes | file_sha256 | prev)

where `prev` is the previous record's hash (or "GENESIS" for the first). Editing an
earlier line breaks every later link, so a tampered history is detectable even
though the file itself is not write-once. The chain is verified before each append
and refuses to grow on a broken history.

This is tamper *evidence*, not immutability. A WORM store or a timestamping
authority would still be needed for the stronger claim, and that is recorded as
still open rather than described as done.
"""
import hashlib
import json
import os
import sys
from datetime import datetime, timezone

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out")
CHAIN = os.path.join(OUT, "seal_chain.jsonl")
WORKBOOK = os.path.join(OUT, "EG_HRIS_v2026.1.xlsx")


def digest(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def record_hash(rec):
    """The link: a hash over the record's own fields and the previous link."""
    body = "|".join(str(rec[k]) for k in
                    ("seq", "sealed_utc", "file", "bytes", "file_sha256", "prev"))
    return hashlib.sha256(body.encode("utf-8")).hexdigest()


def read_chain():
    if not os.path.exists(CHAIN):
        return []
    records = []
    with open(CHAIN, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if line:
                records.append(json.loads(line))
    return records


def verify(records):
    """Return a list of problems with the chain itself; empty means it is intact.

    A workbook that differs from the last sealed one is not a chain failure: it is
    the next build, and it gets its own record. Only the links and each record's own
    hash decide whether history was rewritten.
    """
    problems = []
    prev = "GENESIS"
    for index, rec in enumerate(records, start=1):
        if rec.get("seq") != index:
            problems.append(f"record {index}: seq is {rec.get('seq')}")
        if rec.get("prev") != prev:
            problems.append(f"record {index}: prev link does not match the previous record")
        if rec.get("record_hash") != record_hash(rec):
            problems.append(f"record {index}: record hash does not match its fields")
        prev = rec.get("record_hash")
    return problems


def main():
    if not os.path.exists(WORKBOOK):
        print(f"seal: {os.path.basename(WORKBOOK)} is missing; build first")
        return 1
    records = read_chain()
    current = digest(WORKBOOK)
    problems = verify(records)
    if problems:
        print("seal: chain verification FAILED, refusing to append:")
        for p in problems:
            print("  -", p)
        return 1

    if "--check" in sys.argv:
        # Read-only audit: has the history been rewritten, and is the file on disk
        # still the one the last record sealed?
        same = bool(records) and records[-1]["file_sha256"] == current
        print(f"seal --check: chain of {len(records)} links intact; "
              f"workbook {'matches' if same else 'differs from'} the last sealed file")
        return 0 if same else 1

    # A rebuild of an unchanged file is not a new event; a changed file is.
    if records and records[-1]["file_sha256"] == current:
        print(f"seal: chain intact, {len(records)} records, workbook unchanged "
              f"({current[:16]}…) — nothing appended")
        return 0

    rec = {
        "seq": len(records) + 1,
        "sealed_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "file": os.path.basename(WORKBOOK),
        "bytes": os.path.getsize(WORKBOOK),
        "file_sha256": current,
        "prev": records[-1]["record_hash"] if records else "GENESIS",
    }
    rec["record_hash"] = record_hash(rec)
    with open(CHAIN, "a", encoding="utf-8") as fh:
        fh.write(json.dumps(rec, ensure_ascii=False, sort_keys=True) + "\n")
    kind = "new build" if records else "first seal"
    print(f"seal: appended record {rec['seq']} ({kind}) — {current[:16]}… "
          f"({rec['bytes']:,} bytes), chain of {rec['seq']} links verified")
    return 0


if __name__ == "__main__":
    sys.exit(main())
