"""AES-256 encrypted portable archive of a finished company file (G-21).

The workbook is handed to another company as one portable file, and the policy
requires that copy to be encrypted in transit and restorable. A plain .xlsx has no
encryption that a macro-free Excel 365 workbook can carry with a real KDF, so the
delivered artifact is:

    tar.gz(workbook, seal chain, timestamp record, build stats) -> AES-256-CBC,
    PBKDF2-HMAC-SHA512, 600 000 iterations, random salt -> .enc

and this script proves the round trip every run: decrypt, hash, extract, and
compare the extracted workbook's SHA-256 with the workbook on disk. A copy that
cannot be restored is not a backup.

Password handling: the passphrase is read from EG_HRIS_PROTECT_PASSWORD and is
never written to disk, never logged and never embedded here. With no password set
the script still runs a full round trip with a random one-time passphrase so the
mechanism itself is proven, and the report says plainly that no company archive
was produced (mode "self-test"). It does not invent a password for the customer.
"""
import hashlib
import json
import os
import secrets
import shutil
import subprocess
import sys
import tarfile
import tempfile
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out")
WORKBOOK = os.path.join(OUT, "EG_HRIS_v2026.1.xlsx")
ARCHIVE = os.path.join(OUT, "EG_HRIS_v2026.1_secure.enc")
REPORT = os.path.join(OUT, "archive_report.json")
MEMBERS = [WORKBOOK,
           os.path.join(OUT, "seal_chain.jsonl"),
           os.path.join(OUT, "timestamp.json"),
           os.path.join(OUT, "build_stats.json")]


def digest(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def encrypt(src, dst, password):
    res = subprocess.run(["openssl", "enc", "-aes-256-cbc", "-pbkdf2", "-iter", "600000",
                          "-md", "sha512", "-salt", "-in", src, "-out", dst,
                          "-pass", "stdin"], input=password, capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"encrypt failed: {res.stderr.strip()[:200]}")


def decrypt(src, dst, password):
    res = subprocess.run(["openssl", "enc", "-d", "-aes-256-cbc", "-pbkdf2", "-iter", "600000",
                          "-md", "sha512", "-in", src, "-out", dst,
                          "-pass", "stdin"], input=password, capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"a wrong passphrase or a damaged archive: {res.stderr.strip()[:200]}")


def main():
    if not os.path.exists(WORKBOOK):
        print("archive: workbook missing; build first")
        return 1
    members = [p for p in MEMBERS if os.path.exists(p)]
    password = os.environ.get("EG_HRIS_PROTECT_PASSWORD")
    mode = "encrypted" if password else "self-test"
    if not password:
        password = secrets.token_urlsafe(24)

    with tempfile.TemporaryDirectory() as tmp:
        tarball = os.path.join(tmp, "payload.tar.gz")
        with tarfile.open(tarball, "w:gz") as tf:
            for p in members:
                tf.add(p, arcname=os.path.basename(p))
        plain_sha = digest(tarball)
        target = ARCHIVE if mode == "encrypted" else os.path.join(tmp, "self_test.enc")
        encrypt(tarball, target, password)
        cipher_sha = digest(target)

        # round trip: decrypt, then prove the payload and the workbook inside it
        back = os.path.join(tmp, "back.tar.gz")
        decrypt(target, back, password)
        restored_sha = digest(back)
        with tarfile.open(back, "r:gz") as tf:
            tf.extractall(os.path.join(tmp, "restore"))
        restored_wb = os.path.join(tmp, "restore", os.path.basename(WORKBOOK))
        restored_wb_sha = digest(restored_wb) if os.path.exists(restored_wb) else ""

        # a wrong passphrase must fail, otherwise the encryption proves nothing
        wrong = os.path.join(tmp, "wrong.bin")
        wrong_rejected = False
        try:
            decrypt(target, wrong, password + "-wrong")
        except RuntimeError:
            wrong_rejected = True
        else:
            wrong_rejected = not os.path.exists(wrong) or os.path.getsize(wrong) != os.path.getsize(tarball)

        ok = (plain_sha == restored_sha and restored_wb_sha == digest(WORKBOOK)
              and wrong_rejected and os.path.getsize(target) > 1024)

    report = {
        "mode": mode,
        "status": "VERIFIED" if ok else "FAILED",
        "algorithm": "AES-256-CBC, PBKDF2-HMAC-SHA512, 600000 iterations, random salt",
        "members": [os.path.basename(p) for p in members],
        "plaintext_sha256": plain_sha,
        "ciphertext_sha256": cipher_sha,
        "restored_workbook_sha256": restored_wb_sha,
        "workbook_sha256": digest(WORKBOOK),
        "wrong_passphrase_rejected": wrong_rejected,
        "bytes": os.path.getsize(target) if mode == "encrypted" else 0,
        "archive": os.path.basename(ARCHIVE) if mode == "encrypted" else "",
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "note": ("Set EG_HRIS_PROTECT_PASSWORD to produce the company archive; this run proved the "
                 "round trip with a one-time passphrase that was never stored." if mode == "self-test" else
                 "The company archive is encrypted with EG_HRIS_PROTECT_PASSWORD and restores byte for byte."),
    }
    with open(REPORT, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)
    print(f"archive: {report['status']} ({mode}) — {len(members)} members, "
          f"round trip {'matched' if plain_sha == restored_sha else 'MISMATCH'}, "
          f"wrong passphrase {'rejected' if wrong_rejected else 'ACCEPTED'}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
