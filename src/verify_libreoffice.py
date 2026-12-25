"""Open the workbook in a real LibreOffice, recalculate it, and audit the result.

One command, repeatable after any environment restore (no manual setup, no sudo):

    .venv/bin/python src/verify_libreoffice.py

What it does, in order:

1. **Provision** (only when the cache is empty): download the official portable
   LibreOffice build from the Document Foundation, unpack its .deb payload into
   a cache directory, read the `Depends:` field of those .deb files, fetch the
   libraries this machine is missing from the Ubuntu archive with `apt-get
   --print-uris` + `curl` (nothing is installed system-wide), and unpack them
   into the same cache.
2. **Recalculate**: run `soffice --headless` with a dedicated profile whose
   OOXML/ODF recalc mode is "always", so every formula is evaluated by
   LibreOffice itself rather than read from the file's cached values.
3. **Audit** the recalculated file: error cells, QA results, test results,
   the certificate statement, and a handful of reference values.
4. Write `out/libreoffice_report.json` and exit non-zero if anything fails.

The cache lives outside the project (default `/tmp/eg-hris-lo`, override with
`EG_HRIS_LO_CACHE`) so the workbook stays small and the 4 GiB checkpoint does
not carry a 600 MB office suite. Everything in it can be rebuilt from this file.
"""
import argparse
import gzip
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "out"
SRC = OUT_DIR / "EG_HRIS_v2026.1.xlsx"
LO_XLSX = OUT_DIR / "EG_HRIS_v2026.1_LibreOffice_verified.xlsx"
REPORT = OUT_DIR / "libreoffice_report.json"

CACHE = Path(os.environ.get("EG_HRIS_LO_CACHE", "/tmp/eg-hris-lo"))
RT = CACHE / "root"                       # unpacked LibreOffice payload
SYS = CACHE / "syslibs"                   # unpacked Ubuntu libraries
DEBS = CACHE / "debs"
UNPACK = CACHE / "unpack"

LO_VERSION = "26.8.3"
LO_TARBALL = f"LibreOffice_{LO_VERSION}_Linux_x86-64_deb.tar.gz"
LO_URL = (f"https://download.documentfoundation.org/libreoffice/stable/{LO_VERSION}"
          f"/deb/x86_64/{LO_TARBALL}")

UBUNTU = os.environ.get("EG_HRIS_UBUNTU_MIRROR", "http://mirrors.edge.kernel.org/ubuntu")
SUITE = os.environ.get("EG_HRIS_UBUNTU_SUITE", "noble")

# Never shadow the loader, libc or the C++ runtime: those must come from the host.
SKIP_PACKAGES = re.compile(
    r"^(libc6|libc-bin|libcrypt1|libgcc-s1|libstdc\+\+6|libselinux1|libpcre2-8-0"
    r"|base-files|base-passwd|dpkg|debconf|libc-dev-bin|linux-libc-dev)$")

ERR_RE = re.compile(r"^(#[A-Z/0-9]+[!?]?|Err:\d+)")


def say(msg):
    print(msg, flush=True)


def sh(cmd, timeout=600, env=None, allow_fail=False):
    p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
    if p.returncode and not allow_fail:
        raise SystemExit(f"command failed ({p.returncode}): {' '.join(map(str, cmd))}\n"
                         f"{p.stdout[-2000:]}\n{p.stderr[-2000:]}")
    return p


def curl(url, dest, attempts=3):
    if dest.exists() and dest.stat().st_size > 0:
        return dest
    tmp = dest.with_suffix(dest.suffix + ".part")
    for i in range(attempts):
        p = sh(["curl", "-fL", "--retry", "2", "--connect-timeout", "20",
                "-o", str(tmp), url], timeout=900, allow_fail=True)
        if p.returncode == 0 and tmp.exists() and tmp.stat().st_size > 0:
            tmp.replace(dest)
            return dest
        say(f"  retry {i + 1}/{attempts} for {url}: {p.stderr.strip()[:200]}")
        time.sleep(2)
    raise SystemExit(f"download failed: {url}")


# --------------------------------------------------------------- provisioning
def soffice_path():
    hits = sorted(RT.glob("opt/libreoffice*/program/soffice"))
    return hits[0] if hits else None


def library_path(soffice):
    parts = [str(soffice.parent), str(RT / "usr/lib/x86_64-linux-gnu"), str(RT / "usr/lib"),
             str(SYS / "usr/lib/x86_64-linux-gnu"), str(SYS / "usr/lib"),
             str(SYS / "lib/x86_64-linux-gnu"), str(SYS / "lib")]
    return ":".join(p for p in parts if Path(p).exists())


# Only what `soffice --headless` loads matters; the optional Qt/KF5/GStreamer
# plugins in the same directory must not fail the provisioning.
CORE_BINARIES = ("soffice", "oosplash", "soffice.bin", "libmergedlo.so",
                 "libvclplug_svp.so", "libuno_sal.so", "libuno_salhelpergcc3.so")
LOADER_ERROR = re.compile(r"error while loading shared libraries: (\S+?):")
LOADER_LIBS = re.compile(r"^(ld-linux.*|libc\.so\.\d|libm\.so\.\d|libdl\.so\.\d|libpthread\.so\.\d"
                         r"|librt\.so\.\d|libgcc_s\.so\.\d|libstdc\+\+\.so\.\d)$")


def lo_env(soffice):
    """A fully isolated environment: private HOME, private tmp, our libraries only."""
    home = CACHE / "home"
    (home / ".config/libreoffice/4/user").mkdir(parents=True, exist_ok=True)
    (CACHE / "tmp").mkdir(parents=True, exist_ok=True)
    env = dict(os.environ)
    env.update({"HOME": str(home), "LD_LIBRARY_PATH": library_path(soffice),
                "SAL_USE_VCLPLUGIN": "svp", "SAL_DISABLE_OPENCL": "1",
                "TMPDIR": str(CACHE / "tmp")})
    return env


def smoke(soffice):
    """Actually start the binary: ldd cannot see what the launcher needs."""
    p = subprocess.run([str(soffice), "--version"], capture_output=True, text=True,
                       env=lo_env(soffice), timeout=300)
    return p


def missing_sonames(soffice):
    """The shared libraries `soffice` needs that neither the host nor the cache has."""
    env = lo_env(soffice)
    targets = [str(soffice.parent / n) for n in CORE_BINARIES if (soffice.parent / n).exists()]
    found = set()
    if targets:
        p = subprocess.run(["ldd", *targets], capture_output=True, text=True, env=env)
        for line in (p.stdout + p.stderr).splitlines():
            if "not found" not in line:
                continue
            name = line.split("=>")[0].strip()
            if name and not LOADER_LIBS.match(name):
                found.add(name)
    return found


def contents_index():
    """Ubuntu's file->package index, used to name the package that ships a soname."""
    path = CACHE / f"Contents-{SUITE}-amd64.gz"
    url = f"{UBUNTU}/dists/{SUITE}/Contents-amd64.gz"
    if not path.exists():
        say(f"      index: {url}")
        curl(url, path)
    return path


_PACKAGE_CACHE = {}


def packages_for(sonames):
    """Map soname -> binary package by streaming the Contents index.

    Each line is `<path><TAB>...<section>/<binary-package>`, so the package is
    the last path element of the right-hand field. Entries from `main` (one
    slash) are preferred over component-qualified ones such as
    `universe/x11/nxagent`. Results are cached: the index is 51 MB and the
    provisioning loop runs it more than once.
    """
    todo = set(sonames) - set(_PACKAGE_CACHE)
    if todo:
        best = {}
        with gzip.open(contents_index(), "rt", encoding="utf-8", errors="ignore") as fh:
            for line in fh:
                if "\t" not in line:
                    continue
                path, _, field = line.rstrip("\n").partition("\t")
                base = path.rsplit("/", 1)[-1]
                if base not in todo:
                    continue
                field = field.strip()
                pkg = field.rsplit("/", 1)[-1].split(",")[0].split(":")[0].strip()
                if pkg and (base not in best or field.count("/") < best[base][0]):
                    best[base] = (field.count("/"), pkg)
        _PACKAGE_CACHE.update({k: v[1] for k, v in best.items()})
    return {s: _PACKAGE_CACHE[s] for s in sonames if s in _PACKAGE_CACHE}


def apt_opts():
    apt = CACHE / "apt"
    for sub in ("state/lists/partial", "cache/archives/partial", "empty"):
        (apt / sub).mkdir(parents=True, exist_ok=True)
    (CACHE / "sources.list").write_text(
        f"deb [trusted=yes] {UBUNTU} {SUITE} main universe\n"
        f"deb [trusted=yes] {UBUNTU} {SUITE}-updates main universe\n", encoding="utf-8")
    return ["-o", f"Dir::Etc::sourcelist={CACHE / 'sources.list'}",
            "-o", f"Dir::Etc::sourceparts={apt / 'empty'}",
            "-o", f"Dir::State={apt / 'state'}",
            "-o", f"Dir::Cache={apt / 'cache'}",
            "-o", f"Dir::Cache::archives={apt / 'cache/archives'}",
            "-o", "Acquire::Languages=none", "-o", "Debug::NoLocking=true",
            "-o", "APT::Get::Assume-Yes=true"]


def fetch_packages(names):
    """Download the named packages plus their dependency closure; unpack into SYS."""
    opts = apt_opts()
    if not list((CACHE / "apt/state/lists").glob("*_Packages*")):
        say("      refreshing the Ubuntu package index")
        sh(["apt-get", *opts, "update"], timeout=900)
    p = sh(["apt-get", *opts, "--print-uris", "install", "--no-install-recommends", *names],
           timeout=600, allow_fail=True)
    urls = list(dict.fromkeys(re.findall(r"'(https?://[^']+\.deb)'", p.stdout)))
    keep = [u for u in urls
            if not SKIP_PACKAGES.match(u.rsplit("/", 1)[-1].split("_")[0].split(":")[0])]
    if not keep:
        raise SystemExit(f"apt resolved no download for {sorted(names)}:\n{p.stderr[-800:]}")
    say(f"      fetching {len(keep)} packages")
    DEBS.mkdir(parents=True, exist_ok=True)
    for url in keep:
        deb = DEBS / url.rsplit("/", 1)[-1]
        curl(url, deb)
        sh(["dpkg-deb", "-x", str(deb), str(SYS)], timeout=180)


def unresolved(soffice):
    """Sonames ldd cannot place, plus anything the launcher complains about."""
    missing = missing_sonames(soffice)
    p = smoke(soffice)
    if p.returncode != 0:
        m = LOADER_ERROR.search(p.stderr + p.stdout)
        if m:
            missing.add(m.group(1))
    return missing, p


def unpack_bundle():
    """Download the official portable build and unpack it (no system install)."""
    tarball = CACHE / LO_TARBALL
    curl(LO_URL, tarball)
    if UNPACK.exists():
        shutil.rmtree(UNPACK)
    sh(["tar", "-xzf", str(tarball), "-C", str(CACHE), "--one-top-level=unpack"], timeout=900)
    debs = sorted(UNPACK.glob("*/DEBS/*.deb"))
    if not debs:
        raise SystemExit("the bundle contained no .deb packages")
    RT.mkdir(parents=True, exist_ok=True)
    for deb in debs:
        sh(["dpkg-deb", "-x", str(deb), str(RT)], timeout=300)
    soffice = soffice_path()
    if not soffice:
        raise SystemExit("the payload unpacked but soffice was not found")
    say(f"      {len(debs)} packages unpacked -> {soffice}")
    return soffice


def provision(force=False):
    """Return a `soffice` that actually starts, provisioning whatever is missing."""
    CACHE.mkdir(parents=True, exist_ok=True)
    soffice = None if force else soffice_path()
    if soffice:
        missing, p = unresolved(soffice)
        if not missing and p.returncode == 0:
            say(f"[1/3] runtime ready: {p.stdout.strip()}")
            return soffice
        say(f"[1/3] runtime found but incomplete: {CACHE}")
    else:
        say(f"[1/3] provisioning LibreOffice {LO_VERSION} into {CACHE}")
        soffice = unpack_bundle()

    last = ""
    for _ in range(6):
        missing, p = unresolved(soffice)
        if not missing and p.returncode == 0:
            say(f"      smoke test: {p.stdout.strip()}")
            return soffice
        if not missing:
            raise SystemExit(f"LibreOffice will not start:\n{p.stderr[-1500:]}")
        last = ", ".join(sorted(missing))
        say(f"      {len(missing)} libraries missing: {last}")
        mapping = packages_for(missing)
        if not mapping:
            raise SystemExit("no Ubuntu package ships: " + last)
        fetch_packages(sorted(set(mapping.values())))
    raise SystemExit("still unresolved after 6 rounds: " + last)


# --------------------------------------------------------------------- recalc
PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry"
           xmlns:xs="http://www.w3.org/2001/XMLSchema"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


_PIN = {}


def pin_release_pdf(pdf):
    """Keep one PDF per sealed workbook and pin its hash beside the seal.

    A rebuild regenerates out/EG_HRIS_v2026.1.pdf, so that path is not stable
    release evidence. This copies the PDF once to out/release/ with the version
    and workbook hash in its name, writes a JSON manifest with the PDF and
    workbook SHA-256 and the matching seal record, and never overwrites an
    existing pinned PDF. The current export path is still regenerated.
    """
    import spec
    wsha = hashlib.sha256(SRC.read_bytes()).hexdigest()
    psha = hashlib.sha256(pdf.read_bytes()).hexdigest()
    rel = OUT_DIR / "release"
    rel.mkdir(parents=True, exist_ok=True)
    stem = f"{pdf.stem}_{spec.WB_VERSION}_{wsha[:12]}"
    pinned = rel / (stem + ".pdf")
    mpath = rel / (stem + ".json")
    pinned_utc = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    if pinned.exists():
        pinned_sha = hashlib.sha256(pinned.read_bytes()).hexdigest()
        try:
            old = json.loads(mpath.read_text(encoding="utf-8"))
            if old.get("pdf_sha256") == pinned_sha and old.get("pinned_utc"):
                pinned_utc = old["pinned_utc"]
        except Exception:
            pass
    else:
        shutil.copy2(pdf, pinned)
        pinned_sha = psha
    seal = None
    chain = OUT_DIR / "seal_chain.jsonl"
    if chain.exists():
        for line in chain.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
            except Exception:
                continue
            if rec.get("file_sha256") == wsha:
                seal = {k: rec.get(k) for k in
                        ("seq", "sealed_utc", "file_sha256", "record_hash")}
    manifest = {
        "version": spec.WB_VERSION,
        "workbook": SRC.name,
        "workbook_sha256": wsha,
        "pdf": str(pinned.relative_to(ROOT)),
        "pdf_sha256": pinned_sha,
        "pdf_bytes": pinned.stat().st_size,
        "seal": seal,
        "pinned_utc": pinned_utc,
    }
    text = json.dumps(manifest, ensure_ascii=False, indent=2) + "\n"
    mpath.write_text(text, encoding="utf-8")
    (rel / "latest.json").write_text(text, encoding="utf-8")
    say(f"[2b/3] release PDF pinned: {pinned.name} sha256={pinned_sha[:16]}…")
    return {"release_pdf": str(pinned.relative_to(ROOT)),
            "release_manifest": str(mpath.relative_to(ROOT)),
            "release_pdf_sha256": pinned_sha}


def recalc(soffice, with_pdf=True):
    """Convert with LibreOffice, forcing a full recalculation on load."""
    env = lo_env(soffice)
    (Path(env["HOME"]) / ".config/libreoffice/4/user/registrymodifications.xcu").write_text(
        PROFILE, encoding="utf-8")

    conv = CACHE / "conv"
    if conv.exists():
        shutil.rmtree(conv)
    conv.mkdir(parents=True, exist_ok=True)

    base = ["--headless", "--norestore", "--nologo", "--nodefault", "--nolockcheck",
            "--nofirststartwizard"]
    t0 = time.time()
    sh([str(soffice), *base, "--convert-to", "xlsx", "--outdir", str(conv), str(SRC)],
       timeout=1800, env=env)
    lo_xlsx = conv / SRC.name
    if not lo_xlsx.exists():
        raise SystemExit("LibreOffice produced no xlsx output")
    out_pdf = None
    if with_pdf:
        sh([str(soffice), *base, "--convert-to", "pdf", "--outdir", str(conv), str(SRC)],
           timeout=1800, env=env)
        pdf = conv / (SRC.stem + ".pdf")
        if pdf.exists():
            out_pdf = OUT_DIR / (SRC.stem + ".pdf")
            shutil.copy2(pdf, out_pdf)
            _PIN.clear()
            _PIN.update(pin_release_pdf(out_pdf))
    shutil.copy2(lo_xlsx, LO_XLSX)
    say(f"[2/3] recalculated in {time.time() - t0:.0f}s -> {LO_XLSX.name}")
    return out_pdf


# ---------------------------------------------------------------------- audit
def table_results(book, sheet, table, column="F"):
    """(key, result) pairs for every filled row of a structured table."""
    ws = book[sheet]
    last = int(ws.tables[table].ref.split(":")[1][1:])
    return [(ws[f"A{r}"].value, ws[f"{column}{r}"].value)
            for r in range(5, last + 1) if ws[f"{column}{r}"].value is not None]


def audit(soffice, pdf_path, seconds):
    import openpyxl

    wb = openpyxl.load_workbook(LO_XLSX, data_only=True)

    errors = []
    formulas = 0
    raw = openpyxl.load_workbook(LO_XLSX, data_only=False)
    for ws in raw.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and ERR_RE.match(c.value):
                    errors.append([ws.title, c.coordinate, c.value])

    qa = table_results(wb, "28_QA_AUDIT", "tblQA")
    tests = table_results(wb, "29_TEST_CERT", "tblTests")

    def named(name):
        dn = wb.defined_names.get(name)
        if dn is None or not dn.attr_text:
            return None
        m = re.match(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)", dn.attr_text)
        return (m.group(1), f"{m.group(2)}{m.group(3)}") if m else None

    def cell(ref):
        if not ref:
            return None
        return wb[ref[0]][ref[1]].value

    def row_of(sheet, key):
        """Locate a row by its key instead of trusting a fixed coordinate."""
        ws = wb[sheet]
        for r in range(5, ws.max_row + 1):
            if ws[f"A{r}"].value == key:
                return r
        return None

    def at(sheet, column, key):
        r = row_of(sheet, key)
        return wb[sheet][f"{column}{r}"].value if r else None

    cert = next((v for v in (wb["29_TEST_CERT"].cell(row=r, column=1).value
                             for r in range(1, wb["29_TEST_CERT"].max_row + 1))
                 if isinstance(v, str) and "CERTIFIED" in v), None)
    certified = bool(cert) and not cert.startswith("NOT ")

    qa_pass = sum(1 for _, r in qa if r == "PASS")
    test_pass = sum(1 for _, r in tests if r == "PASS")
    qa_fail = [i for i, r in qa if r != "PASS"]
    test_fail = [i for i, r in tests if r != "PASS"]

    raw_version = sh([str(soffice), "--version"], allow_fail=True,
                     env=lo_env(soffice)).stdout.strip()
    version = " ".join(raw_version.split()[:2]) or "LibreOffice"

    report = {
        "engine": f"{version} headless, OOXMLRecalcMode=always",
        "sheets": len(wb.worksheets),
        "defined_names": len(wb.defined_names),
        "formulas": formulas,
        "error_cells": len(errors),
        "errors": errors[:20],
        "qa_passed": qa_pass,
        "qa_total": len(qa),
        "qa_failed": qa_fail,
        "tests_passed": test_pass,
        "tests_total": len(tests),
        "tests_failed": test_fail,
        "qa_pass_rate": (qa_pass / len(qa)) if qa else None,
        "data_quality_score": cell(named("DQ_Score")),
        "pass_rate_named_cell": cell(named("QA_PassRate")),
        "certificate": cert,
        "certified": certified,
        "sample": {
            "gross_EMP-001": at("15_PAYROLL", "N", "EMP-001"),
            "net_EMP-001": at("15_PAYROLL", "AC", "EMP-001"),
            "nosi_EMP-001": at("15_PAYROLL", "P", "EMP-001"),
            "performance_EMP-001": at("22_PERFORMANCE", "G", "EMP-001"),
            "leave_EMP-001": at("14_LEAVE", "K", "EMP-001"),
            "eosb_SEP-007": at("25_OFFBOARDING", "I", "SEP-007"),
        },
        "pdf": str(pdf_path.relative_to(ROOT)) if pdf_path else None,
        "pdf_bytes": pdf_path.stat().st_size if pdf_path else None,
        "pdf_sha256": hashlib.sha256(pdf_path.read_bytes()).hexdigest() if pdf_path else None,
        "release_pdf": _PIN.get("release_pdf"),
        "release_pdf_sha256": _PIN.get("release_pdf_sha256"),
        "release_manifest": _PIN.get("release_manifest"),
        "lo_workbook": str(LO_XLSX.relative_to(ROOT)),
        "lo_workbook_bytes": LO_XLSX.stat().st_size,
        "recalc_seconds": round(seconds, 1),
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "workbook_sha256": hashlib.sha256(SRC.read_bytes()).hexdigest(),
    }
    ok = (not errors and qa and qa_pass == len(qa) and tests and test_pass == len(tests)
          and certified)
    report["result"] = "PASS" if ok else "FAIL"
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    say("[3/3] audit")
    for key in ("engine", "sheets", "defined_names", "formulas", "error_cells",
                "qa_passed", "qa_total", "tests_passed", "tests_total",
                "qa_pass_rate", "data_quality_score", "pass_rate_named_cell",
                "certified", "recalc_seconds", "result"):
        say(f"      {key}: {report[key]}")
    if qa_fail:
        say(f"      QA failing: {qa_fail}")
    if test_fail:
        say(f"      tests failing: {test_fail}")
    if errors:
        say(f"      error cells: {errors[:10]}")
    say(f"      report: {REPORT.relative_to(ROOT)}")
    return 0 if ok else 1


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--provision-only", action="store_true",
                    help="download and unpack the runtime, then stop")
    ap.add_argument("--force-provision", action="store_true", help="re-provision even if cached")
    ap.add_argument("--no-pdf", action="store_true", help="skip the PDF export")
    args = ap.parse_args()

    if not SRC.exists():
        raise SystemExit(f"missing {SRC} — run src/build.py first")

    soffice = provision(force=args.force_provision)
    if args.provision_only:
        say("provisioning complete")
        return 0
    t0 = time.time()
    pdf = recalc(soffice, with_pdf=not args.no_pdf)
    return audit(soffice, pdf, time.time() - t0)


if __name__ == "__main__":
    sys.exit(main())
