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

TOKEN = os.path.join(OUT, "tsa_token.der")

# Public RFC 3161 authorities, each with the root that signs its tokens. More
# than one because a single authority is a single point of failure: freetsa.org
# answered every query with an HTTP 500 on 2026-12-10 while DigiCert granted the
# same query, so a timestamp must not depend on one server being up. The reply is
# verified against the pinned root before it is accepted, so a fallback cannot
# weaken the proof.
TSA_CANDIDATES = [
    {"name": "DigiCert (RFC 3161)",
     # Port 443 to this host was unreachable while 80 answered; the proof is the
     # signed token verified against the pinned root, not the transport.
     "url": "http://timestamp.digicert.com",
     "ca_url": "https://cacerts.digicert.com/DigiCertTrustedRootG4.crt",
     "ca_der": True},
    {"name": "freetsa.org (RFC 3161)",
     "url": "https://freetsa.org/tsr",
     "ca_url": "https://freetsa.org/files/cacert.pem",
     "ca_der": False},
]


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


def _fetch_ca(curl, tsa):
    """Download the authority's root and store it as PEM; False on failure."""
    raw = CACERT + ".download"
    res = subprocess.run([curl, "-sS", "--max-time", "60", tsa["ca_url"], "-o", raw],
                         capture_output=True)
    if res.returncode != 0 or not os.path.exists(raw) or os.path.getsize(raw) < 100:
        return False
    if tsa["ca_der"]:
        conv = _run(["openssl", "x509", "-inform", "DER", "-in", raw, "-out", CACERT])
        os.remove(raw)
        return conv.returncode == 0
    shutil.move(raw, CACERT)
    return True


def request_timestamp():
    """Ask a TSA to sign the workbook's imprint; returns (authority, detail).

    The first authority that returns a granted token which verifies against its
    own pinned root wins. A reply that is an error page, a token that does not
    verify, or a root that cannot be fetched is a reason to try the next one,
    never a reason to accept a weaker proof.
    """
    res = _run(["openssl", "ts", "-query", "-data", WORKBOOK, "-sha256", "-cert", "-out", TSQ])
    if res.returncode != 0:
        return None, f"query failed: {res.stderr.strip()[:200]}"
    curl = shutil.which("curl")
    if not curl:
        return None, "curl is not installed"
    problems = []
    for tsa in TSA_CANDIDATES:
        for stale in (TSR, CACERT, TSACERT, TOKEN):
            if os.path.exists(stale):
                os.remove(stale)
        with open(TSR, "wb") as out:
            res = subprocess.run([curl, "-sS", "--max-time", "60", "-H", "Content-Type: application/timestamp-query",
                                  "--data-binary", f"@{TSQ}", tsa["url"]], stdout=out, stderr=subprocess.PIPE)
        if res.returncode != 0 or os.path.getsize(TSR) < 100:
            problems.append(f"{tsa['name']}: request failed")
            continue
        # An HTTP error page is not a token; extract the one the reply carries.
        if _run(["openssl", "ts", "-reply", "-in", TSR, "-token_out", "-out", TOKEN]).returncode != 0:
            problems.append(f"{tsa['name']}: reply carries no token")
            continue
        if _run(["openssl", "pkcs7", "-inform", "DER", "-in", TOKEN,
                 "-print_certs", "-out", TSACERT]).returncode != 0:
            problems.append(f"{tsa['name']}: token certificates unreadable")
            continue
        if not _fetch_ca(curl, tsa):
            problems.append(f"{tsa['name']}: root certificate not fetched")
            continue
        ok, detail = verify_local()
        if ok:
            return tsa["name"], detail
        problems.append(f"{tsa['name']}:" + detail)
    return None, "; ".join(problems)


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
    tsa_name = record.get("tsa", "")
    if fresh:
        authority, detail = request_timestamp()
        obtained = authority is not None
        if authority:
            tsa_name = authority
        else:
            print(f"timestamp: could not obtain a timestamp for this build ({detail})")
    ok, detail = verify_local()
    status = "VERIFIED" if ok else "FAILED"
    record = {
        "file": os.path.basename(WORKBOOK),
        "file_sha256": current,
        "tsa": tsa_name or "none",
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
