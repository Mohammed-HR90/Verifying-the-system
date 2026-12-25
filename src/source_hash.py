"""Frozen source-text hashes for the legal library.

Each legal row is hashed from the fields that make up its official citation:
the row id, instrument name (Arabic), article, Arabic source text and source
URL. The manifest lives in ``src/data/legal_source_hashes.json``.
``audit_atomic.py`` re-derives every row hash from the built workbook and fails
when a row drifts from its stored hash, so an edit to the Arabic text cannot
slip in unnoticed. After a reviewed text edit, refresh the manifest with
``python3 src/source_hash.py --update``.
"""
import hashlib
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MANIFEST = os.path.join(ROOT, "src", "data", "legal_source_hashes.json")


def digest(lid, instrument_ar, article, text_ar, source_url):
    payload = "\x1e".join(
        str(x if x is not None else "")
        for x in (lid, instrument_ar, article, text_ar, source_url))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def digest_row(row):
    # row = (id, instrument_ar, instrument_en, article, topic_ar, topic_en,
    #        summary_ar, summary_en, module, obligation, applies, from, status,
    #        verification, url)
    return digest(row[0], row[1], row[3], row[6], row[14])


def row_hashes(rows):
    return {str(r[0]): digest_row(r) for r in rows}


def load(path=MANIFEST):
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def write(rows, path=MANIFEST):
    data = row_hashes(rows)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(dict(sorted(data.items())), fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return data


def main():
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import spec2
    current = row_hashes(spec2.LEGAL)
    if "--update" in sys.argv[1:]:
        write(spec2.LEGAL)
        print(f"wrote {len(current)} source hashes to "
              f"{os.path.relpath(MANIFEST, ROOT)}")
        return 0
    stored = load()
    drift = {
        "missing": sorted(set(current) - set(stored)),
        "extra": sorted(set(stored) - set(current)),
        "changed": sorted(k for k in current if k in stored and current[k] != stored[k]),
    }
    for label, keys in drift.items():
        if keys:
            print(f"{label}: {len(keys)} ({', '.join(keys[:5])})")
    ok = not any(drift.values())
    print("source hashes match the legal library" if ok else "source hash drift found")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
