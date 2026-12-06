"""RFC 3161 trusted timestamp for the delivered workbook (G-14).

The hash chain in seal.py proves that history was not rewritten, but it cannot
prove *when* a build existed: a hash chain can be rebuilt from scratch by anyone
who controls the file. A timestamp authority signs the imprint of the file with
its own clock, and the signature is verifiable later, offline, against the TSA
certificate. That turns "sealed by us at a time we recorded" into "existed no
later than a time a third party signed".

What this does, and does not, close:

  * closes: independent, cryptographically verifiable proof of existence time;
  * does not close: write-once storage. The workbook can still be edited; the
    proof is that the sealed copy existed, not that no other copy does.

The timestamp, its query and the TSA certificates are kept in out/ so a later run
can verify the record without any network access:

    openssl ts -verify -in out/tsr.tsr -data out/EG_HRIS_v2026.1.xlsx \
        -CAfile out/tsa_cacert.pem -untrusted out/tsa.crt
"""
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out")
WORKBOOK = os.path.join(OUT, "EG_HRIS_v2026.1.xlsx")
TSQ = os.path.join(OUT, "timestamp.tsq")
TSR = os.path.join(OUT, "tsr.tsr")
CACERT = os.path.join(OUT, "tsa_cacert.pem")
TSACERT = os.path.join(OUT, "tsa.crt")
RECORD = os.path.join(OUT, "timestamp.json")
RECEIPT = os.path.join(OUT, "timestamp_receipt.txt")

TSA_URL = "https://freetsa.org/tsr"
TSA_CACERT_URL = "https://freetsa.org/files/cacert.pem"
TSA_CERT_URL = "https://freetsa.org/files/tsa.crt"


def digest(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def _run(args, **kw):
    return subprocess.run(args, capture_output=True, text=True, **kw)


def verify_local():
    """Verify the stored timestamp against the workbook as it is now. No network."""
    if not all(os.path.exists(p) for p in (TSR, CACERT, TSACERT, WORKBOOK)):
        return False, "timestamp record or workbook missing"
    res = _run(["openssl", "ts", "-verify", "-in", TSR, "-data", WORKBOOK,
                "-CAfile", CACERT, "-untrusted", TSACERT])
    ok = res.returncode == 0 and "Verification: OK" in (res.stdout + res.stderr)
    detail = (res.stdout + res.stderr).strip().splitlines()[-1] if (res.stdout + res.stderr).strip() else "no output"
    return ok, detail


def request_timestamp():
    """Ask the TSA to sign the workbook's imprint; returns (ok, detail)."""
    res = _run(["openssl", "ts", "-query", "-data", WORKBOOK, "-sha256", "-cert", "-out", TSQ])
    if res.returncode != 0:
        return False, f"query failed: {res.stderr.strip()[:200]}"
    curl = shutil.which("curl")
    if not curl:
        return False, "curl is not installed"
    with open(TSR, "wb") as out:
        res = subprocess.run([curl, "-sS", "--max-time", "60", "-H", "Content-Type: application/timestamp-query",
                              "--data-binary", f"@{TSQ}", TSA_URL], stdout=out, stderr=subprocess.PIPE)
    if res.returncode != 0 or os.path.getsize(TSR) < 100:
        return False, f"TSA request failed: {res.stderr.decode('utf-8', 'ignore').strip()[:200]}"
    for path, url in ((CACERT, TSA_CACERT_URL), (TSACERT, TSA_CERT_URL)):
        if not os.path.exists(path):
            subprocess.run([curl, "-sS", "--max-time", "60", url, "-o", path], capture_output=True)
    return True, os.path.basename(TSR)


def info():
    """Read the signed generalised time out of the response, for the record."""
    res = _run(["openssl", "ts", "-reply", "-in", TSR, "-text"])
    for line in (res.stdout + res.stderr).splitlines():
        if line.strip().lower().startswith("time stamp:"):
            return line.split(":", 1)[1].strip()
    return ""


def main():
    if not os.path.exists(WORKBOOK):
        print("timestamp: workbook missing; build first")
        return 1
    current = digest(WORKBOOK)
    record = {}
    if os.path.exists(RECORD):
        try:
            record = json.load(open(RECORD, encoding="utf-8"))
        except Exception:
            record = {}

    fresh = record.get("file_sha256") != current
    obtained = False
    if fresh:
        ok, detail = request_timestamp()
        obtained = ok
        if not ok:
            print(f"timestamp: could not obtain a timestamp for this build ({detail})")
    ok, detail = verify_local()
    status = "VERIFIED" if ok else "FAILED"
    record = {
        "file": os.path.basename(WORKBOOK),
        "file_sha256": current,
        "tsa": "freetsa.org (RFC 3161)",
        "timestamp_utc": info() if ok else "",
        "obtained_this_run": obtained,
        "verified": ok,
        "verification": detail,
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "offline_command": ("openssl ts -verify -in out/tsr.tsr -data out/EG_HRIS_v2026.1.xlsx "
                            "-CAfile out/tsa_cacert.pem -untrusted out/tsa.crt"),
    }
    with open(RECORD, "w", encoding="utf-8") as fh:
        json.dump(record, fh, ensure_ascii=False, indent=2)
    with open(RECEIPT, "w", encoding="utf-8") as fh:
        res = _run(["openssl", "ts", "-reply", "-in", TSR, "-text"]) if os.path.exists(TSR) else None
        fh.write(f"{record['file']}  sha256={current}\n{record['tsa']}  {record['timestamp_utc']}\n"
                 f"verified={ok}  {detail}\n\n{(res.stdout if res else '')}")
    print(f"timestamp: {status} — {record['timestamp_utc'] or 'no signed time'} "
          f"({detail}); record in out/timestamp.json")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
