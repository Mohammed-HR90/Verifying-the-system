"""Run the whole pipeline with one command and one exit code.

    .venv/bin/python src/check_all.py

Stages, in order: build, the independent atomic audit, the presentation audit,
the meta-audit (keys, identity, labels, literals), the mutation test that
proves that audit can fail, formula-engine verification, temporal scenarios,
feature-flag/display gates, the negative test for the V21 guard, the two-engine
cell-by-cell agreement, and the real LibreOffice recalculation. Each child writes its own output as it runs, so the
log shows progress instead of staying silent for minutes.

`build` is a prerequisite: if it fails the rest is skipped, because every later
stage would be measuring a workbook that was never produced. The other stages
run independently and all get a turn, so one run reports every failure instead
of stopping at the first.

Exit status is 0 only when every stage passed. The per-stage result is written
to out/all_checks_report.json.
"""
import json
import os
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out")

STAGES = [
    ("build", "src/build.py", "build the workbook and its structural audit"),
    ("seal", "src/seal.py", "verify the tamper-evidence chain and seal this build"),
    ("timestamp", "src/timestamp.py", "RFC 3161 trusted timestamp, verified against the TSA certificate"),
    ("seal_check", ["src/seal.py", "--check"], "seal chain matches the current workbook"),
    ("audit", "src/audit_atomic.py", "independent atomic audit of the produced file"),
    ("static", "src/verify_xlsx_static.py", "static package check for Excel repair causes"),
    ("static_test", "src/verify_xlsx_static_test.py", "prove the static checker catches 5 planted repair causes"),
    ("visual", "src/audit_visual.py", "presentation audit: empty structures, palette, row heights, bi-lingual parity"),
    ("meta", "src/audit_meta.py", "cross-sheet keys, payroll identity, label parity, duplication, literal surface"),
    ("empty", "src/audit_empty.py", "empty tables, header-only columns, dead names, blank dropdowns, placeholders"),
    ("empty_meta", "src/verify_empty_auditor.py", "prove the empty-structure audit catches 5 planted defects and never cries wolf"),
    ("mutation", "src/verify_auditor.py", "prove the audit can fail on 14 injected defects"),
    ("verify", "src/verify.py", "full recalculation with an independent engine"),
    ("scenarios", "src/verify_scenarios.py", "effective-dated evaluation and newest version"),
    ("gates", "src/verify_gates.py", "module switches and display modes"),
    ("negative", "src/verify_negative.py", "negative test proving V21 can fail"),
    ("sensitivity", "src/verify_sensitivity.py", "inject defects and boundary cases and prove all 27 compliance controls and V47 catch them"),
    ("engines", "src/verify_engines.py", "LibreOffice and formulas agree cell by cell"),
    ("libreoffice", "src/verify_libreoffice.py", "open, recalculate and export in LibreOffice"),
    ("gnumeric", "src/verify_gnumeric.py", "Gnumeric 1.12.56 recalculation agrees with the reference engine cell by cell"),
    ("archive", "src/archive.py", "AES-256 portable archive with a proved round trip"),
]


def run_stage(name, script):
    """Run one stage, report its verdict, and return its record."""
    started = time.time()
    parts = script if isinstance(script, list) else [script]
    cmd = [sys.executable] + [os.path.join(ROOT, p) if p.endswith(".py") else p
                              for p in parts]
    code = subprocess.run(cmd, cwd=ROOT).returncode
    elapsed = time.time() - started
    verdict = "PASS" if code == 0 else f"FAIL (exit {code})"
    print(f"--- {name}: {verdict} in {elapsed:.1f}s", flush=True)
    return {"stage": name, "script": script, "exit": code,
            "seconds": round(elapsed, 1), "pass": code == 0}


def main():
    os.makedirs(OUT, exist_ok=True)
    started = time.time()
    results = []

    for index, (name, script, label) in enumerate(STAGES, start=1):
        print(f"\n=== [{index}/{len(STAGES)}] {name}: {label}", flush=True)
        results.append(run_stage(name, script))
        if name == "build" and not results[-1]["pass"]:
            print("\nbuild failed: the dependent stages are skipped.", flush=True)
            break

    skipped = STAGES[len(results):]
    ok = not skipped and all(r["pass"] for r in results)
    report = {
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "seconds": round(time.time() - started, 1),
        "stages": results,
        "passed": sum(1 for r in results if r["pass"]),
        "total": len(STAGES),
        "result": "PASS" if ok else "FAIL",
    }
    path = os.path.join(OUT, "all_checks_report.json")
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)

    print("\n============== pipeline summary ==============")
    for r in results:
        print(f"{'PASS' if r['pass'] else 'FAIL'}  {r['stage']:<12} {r['seconds']:>7.1f}s  exit={r['exit']}")
    for name, _, _ in skipped:
        print(f"SKIP  {name:<12} (build failed)")
    print(f"{'PASS' if ok else 'FAIL'}  overall: {report['passed']}/{report['total']} stages"
          f" in {report['seconds']}s")
    print(f"      report: {os.path.relpath(path, ROOT)}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
